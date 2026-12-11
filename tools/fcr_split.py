#!/usr/bin/env python3
"""
FCR Splitter engine (used by tools/fcr_split_ui.py)
===================================================
Split a combined Forwarder's Cargo Receipt (FCR) PDF into one FCR PDF per
invoice, keeping the ORIGINAL layout (same pages, fonts, watermark) and
replacing the totals / carton lines with the figures from the ETD Excel.

What it does
------------
1. Reads ONE OR MORE ETD Excel files (every sheet; columns Ctns / PCS / KGS / CBM
   and the invoice no. in the "ship to code" column) -> expected figures per
   invoice. Several rows of the same invoice are added up; a row with a blank
   "ship to code" but the same S/O no. as the row above belongs to that invoice.
   Identical invoices repeated in several sheets/files are counted once.
2. Reads ONE OR MORE combined FCR PDFs (byte-identical uploads are skipped): description block per invoice (INV.NO.Cxxxxxx)
   and every carton line (cartons, kgs, cbm).
3. Gives each invoice its carton lines (in PDF order, until the ETD carton
   count is reached) and CHECKS cartons / kgs / cbm against the ETD.
4. Writes <invoice>_FCR_<receipt>.pdf  (page 1 + 1 attachment page).
   The Maersk stamp on page 1 is kept exactly as in the original
   (set REMOVE_STAMP = True to strip it instead).
"""
import csv
import hashlib
import os
import re

from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ContentStream, DecodedStreamObject, NameObject

# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
BLK = re.compile(
    r'/P <</MCID (\d+)>> BDC BT\r\n(?:/F\d+ [\d.]+ Tf\r\n)?1 0 0 1 ([\d.]+) ([\d.]+) Tm\r\n'
    r'(?:0 g\r\n0 G\r\n)?(?: -0\.048 Tc)?\[\((.*?)\)\] TJ\r\nET\r\n EMC ')
ROW = re.compile(r'(\d+)\s+CARTONS\s*(.*?)\s*(\d+\.\d{3})\s+(\d+\.\d{3})\s*$')
INV_RE = re.compile(r'^[A-Z]\d{5,}$')

# Keep the Maersk stamp on page 1 exactly as in the original (set True to strip it instead)
REMOVE_STAMP = False

_ONES = ['ZERO', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE', 'TEN',
         'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN',
         'EIGHTEEN', 'NINETEEN']
_TENS = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']


def words(n):
    if n < 20:
        return _ONES[n]
    if n < 100:
        return _TENS[n // 10] + ('' if n % 10 == 0 else '-' + _ONES[n % 10])
    if n < 1000:
        r = n % 100
        return _ONES[n // 100] + ' HUNDRED' + ('' if r == 0 else ' ' + words(r))
    return str(n)


unesc = lambda s: s.replace('\\(', '(').replace('\\)', ')').replace('\\\\', '\\')
esc = lambda s: s.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')


def put(line, col, s):
    line = line.ljust(col + len(s))
    return line[:col] + s + line[col + len(s):]


def rjust_at(line, end_col, s):
    return put(line, end_col - len(s) + 1, s)


def carton_line(ct, kg, cb, label='', extra=''):
    l = rjust_at(label, 21, str(ct))
    l = put(l, 24, 'CARTONS')
    if extra:
        l = put(l, 40, extra)
    l = rjust_at(l, 80, f'{kg:.3f}')
    return rjust_at(l, 89, f'{cb:.3f}')


def blk(n, y, text):
    return f'/P <</MCID {n}>> BDC BT\r\n1 0 0 1 51.12 {y:.2f} Tm\r\n[({esc(text)})] TJ\r\nET\r\n EMC '


def _norm(v):
    """Normalise a PO / article / order number so ETD cells and PDF text compare equal."""
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).strip().upper()
    return t.lstrip('0') if t.isdigit() else t


# --------------------------------------------------------------------------
# 1. ETD Excel (one or many files, every sheet)
# --------------------------------------------------------------------------
def _etd_tables(ws):
    """All loading-plan tables found on one sheet -> list of {invoice: figures}."""
    rows = list(ws.iter_rows(values_only=True))
    tables, hi = [], 0
    while hi < len(rows):
        hdr = {str(v).strip().lower(): i for i, v in enumerate(rows[hi]) if v is not None}
        hi += 1
        if not {'ctns', 'pcs', 'kgs', 'cbm'} <= set(hdr):
            continue
        out, prev_inv, prev_so = {}, None, None
        while hi < len(rows):
            r = rows[hi]
            hi += 1
            if not any(v not in (None, '') for v in r):
                if out:
                    break
                continue
            g = lambda k: r[hdr[k]] if k in hdr else None
            inv = None
            if 'ship to code' in hdr and r[hdr['ship to code']]:
                inv = str(r[hdr['ship to code']]).strip().upper()
            if not inv or not INV_RE.match(inv):
                inv = next((str(v).strip().upper() for v in r if v and INV_RE.match(str(v).strip().upper())), None)
            so = g('s/o no.')
            if not inv and prev_inv and so not in (None, '') and so == prev_so:
                inv = prev_inv                      # continuation row (blank ship-to, same S/O)
            if not inv:
                continue
            try:
                ctns, pcs, kgs, cbm = int(g('ctns')), int(g('pcs')), float(g('kgs')), float(g('cbm'))
            except (TypeError, ValueError):
                continue
            if inv in out:
                e = out[inv]
                e['ctns'] += ctns
                e['pcs'] += pcs
                e['kgs'] = round(e['kgs'] + kgs, 3)
                e['cbm'] = round(e['cbm'] + cbm, 3)
            else:
                e = out[inv] = dict(ctns=ctns, pcs=pcs, kgs=kgs, cbm=cbm, so=so, po=g('po#'),
                                    pos=set(), arts=set(), orders=set())
            for key, col in (('pos', 'po#'), ('arts', 'sku'), ('orders', 'order')):
                if _norm(g(col)):
                    e[key].add(_norm(g(col)))
            prev_inv, prev_so = inv, so
        if out:
            tables.append(out)
    return tables


def _same_figures(a, b):
    return (a['ctns'] == b['ctns'] and a['pcs'] == b['pcs']
            and abs(a['kgs'] - b['kgs']) < 5e-4 and abs(a['cbm'] - b['cbm']) < 5e-4)


def _merge_etd(dest, tab, src, log):
    for inv, e in tab.items():
        if inv not in dest:
            dest[inv] = e
        elif _same_figures(dest[inv], e):
            log(f'-- ETD {src}: {inv} already loaded with identical figures - counted once')
        else:
            log(f'!! ETD {src}: {inv} has DIFFERENT figures than an earlier ETD '
                f'({e["ctns"]} ctns {e["kgs"]:.3f} kg vs {dest[inv]["ctns"]} ctns {dest[inv]["kgs"]:.3f} kg) '
                f'- keeping the first one')


def read_etd(path, log=print, name=None):
    """Return {invoice_no: dict(ctns, pcs, kgs, cbm, so, po)} merged over all sheets of one workbook."""
    name = name or os.path.basename(path)
    wb = load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        for tab in _etd_tables(ws):
            _merge_etd(out, tab, f'{name} [{ws.title}]', log)
    if not out:
        raise ValueError('ETD: could not find a table with Ctns / PCS / KGS / CBM columns.')
    return out


# --------------------------------------------------------------------------
# 2. combined FCR PDF
# --------------------------------------------------------------------------
def read_fcr(path):
    rd = PdfReader(path)
    if len(rd.pages) < 2:
        raise ValueError('FCR PDF needs a page 1 plus at least one attachment page.')
    rows, ev, total_line, receipt = [], [], None, None
    for pi in range(1, len(rd.pages)):
        s = rd.pages[pi].get_contents().get_data().decode('latin1')
        blocks = [(int(m[1]), unesc(m[4])) for m in BLK.finditer(s)]
        if not blocks:
            if '[(' not in s:                         # blank page (no text at all) - Excel sometimes leaves one
                continue
            raise ValueError(f'Page {pi + 1}: text layout not recognised (is this the Excel-made FCR?).')
        in_data = False
        for _, t in blocks:
            mr = re.search(r'Receipt No\.:\s+(\S+)', t)
            if mr and not receipt:
                receipt = mr[1]
            if t.startswith('Marks & Nos') and pi > 1:
                in_data = True
                continue
            if t.startswith('AS PER') and pi == 1:
                in_data = True
            if not in_data:
                continue
            if '---***' in t:
                continue
            if 'Total' in t:
                mt = re.search(r'(\d+)\s+CARTONS\s+(\d+\.\d{3})\s+(\d+\.\d{3})', t)
                if mt:
                    total_line = (int(mt[1]), float(mt[2]), float(mt[3]))
                continue
            m = ROW.search(t)
            if m:
                rows.append((int(m[1]), float(m[3]), float(m[4])))
                ev.append(('row', len(rows) - 1, m[2].strip()))
            elif t.strip() and ev:
                ev.append(('line', t[40:].rstrip()))

    # The description summary (one group per invoice, each closed by its PO line) can be so long that it
    # runs past the first carton rows, so text printed beside a carton row belongs to it as well.
    groups, cur, last_po = [], [], -1
    for k, e in enumerate(ev):
        d = e[1] if e[0] == 'line' else e[2]
        if e[0] == 'row' and (not d or 'CTNS OF' in d):
            continue
        cur.append(d)
        if re.match(r'\d{10}\s', d):
            groups.append(cur)
            cur, last_po = [], k
    inv_groups = []
    for g in groups:
        m = re.search(r'INV\.\s*NO\.\s*([A-Z]\d+)', ''.join(g))
        mi = re.match(r'(\d{10})\s+(\S+)\s+(\d+)', g[-1].strip())
        ids = dict(po=_norm(mi[1]) if mi else '', art=_norm(mi[2]) if mi else '',
                   order=_norm(mi[3]) if mi else '')
        inv_groups.append((m[1] if m else None, g, ids))   # inv is None when the text has no INV.NO.

    # Where each invoice's carton block starts in the carton-line list: after the summary, the first
    # carton line of every block carries the block's description text (the first block starts at line 0).
    ent = []
    for e in ev[last_po + 1:]:
        if e[0] == 'row':
            ent.append([e[1], [e[2]]] if e[2] else None)
            if e[2]:
                continue
        elif ent and ent[-1]:
            ent[-1][1].append(e[1])
    ent = [x for x in ent if x]
    ent = [(ridx, ''.join(txt)) for ridx, txt in ent]
    starts = None
    # 1st try: every carton line carrying description text starts its own block;
    # 2nd try: identical text repeated on consecutive lines = one block (the number of blocks must equal
    # the number of invoice groups either way, otherwise the ETD carton counts decide)
    for merge in (False, True):
        cand, prev_txt = [0], None
        for ridx, full in ent:
            if merge and full == prev_txt:
                continue
            cand.append(ridx)
            prev_txt = full
        if len(cand) == len(inv_groups):
            starts = cand
            break
    return dict(reader=rd, rows=rows, groups=inv_groups, total=total_line, receipt=receipt or 'FCR',
                starts=starts)


# --------------------------------------------------------------------------
# stamp removal (parses the content stream, no byte-layout assumptions)
# --------------------------------------------------------------------------
def _mul(m, n):
    """Matrix product m x n (PDF order: m is applied first, then n)."""
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return (a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D,
            e * A + f * C + E, e * B + f * D + F)


def remove_stamp(page, writer, max_y=400, min_w=60, max_w=300, log=print):
    """Delete stamp-sized images in the lower part of the page.
    Every image found is logged with its position/width so the limits can be tuned."""
    res = page['/Resources']
    xobjs = res.get('/XObject')
    xobjs = xobjs.get_object() if xobjs is not None else {}
    cs = ContentStream(page.get_contents(), writer)
    ctm, stack, keep, removed = (1, 0, 0, 1, 0, 0), [], [], []
    for operands, op in cs.operations:
        if op == b'q':
            stack.append(ctm)
        elif op == b'Q':
            ctm = stack.pop() if stack else (1, 0, 0, 1, 0, 0)
        elif op == b'cm':
            ctm = _mul(tuple(float(x) for x in operands), ctm)
        elif op == b'Do':
            name = operands[0]
            xo = xobjs.get(name)
            if xo is not None and xo.get_object().get('/Subtype') == '/Image':
                w_, h_, y_ = abs(ctm[0]), abs(ctm[3]), ctm[5]
                log(f'   page 1 image {name}: x={ctm[4]:.0f} y={y_:.0f} w={w_:.0f} h={h_:.0f}')
                if y_ < max_y and min_w <= w_ <= max_w:
                    removed.append(name)
                    continue                      # drop this Do
        keep.append((operands, op))
    cs.operations = keep
    page.replace_contents(cs)
    for nm in set(removed):
        if nm in xobjs:
            del xobjs[nm]
    return removed


# --------------------------------------------------------------------------
# 3. build one PDF
# --------------------------------------------------------------------------
def build_pdf(src, inv, desc_lines, cartons, pcs, out_path, receipt):
    ct = sum(c[0] for c in cartons)
    kg = round(sum(c[1] for c in cartons), 3)
    cb = round(sum(c[2] for c in cartons), 3)

    w = PdfWriter()
    w.append(PdfReader(src), pages=[0, 1])

    # ---- page 1: totals + remove stamp ----
    p1 = w.pages[0]
    s = p1.get_contents().get_data().decode('latin1')

    def fix_total(m):
        txt = m[1]
        mt = re.search(r'(\*\* Total:\s+)(\d+)( CARTONS\s+)(\d+\.\d{3})(\s+)(\d+\.\d{3})', txt)
        if not mt:
            return m[0]
        new = (mt[1] + f'{ct:>{len(mt[2])}}' + mt[3] + f'{kg:>{len(mt[4])}.3f}' + mt[5] + f'{cb:>{len(mt[6])}.3f}')
        return '[(' + txt.replace(mt[0], new) + ')] TJ'
    s, n1 = re.subn(r'\[\(([^)]*\*\* Total:[^)]*)\)\] TJ', fix_total, s)
    s, n2 = re.subn(r'(TOTAL:\s+)[A-Z\- ]+( CARTONS ONLY)', lambda m: m[1] + words(ct) + m[2], s)
    if not (n1 and n2):
        raise ValueError('Page 1: total lines not found.')
    st = DecodedStreamObject()
    st.set_data(s.encode('latin1'))
    p1[NameObject('/Contents')] = w._add_object(st)

    # the Maersk stamp is kept as it is in the original; strip it only if REMOVE_STAMP is True
    if REMOVE_STAMP:
        gone = remove_stamp(p1, w)
        if not gone:
            raise ValueError('Page 1: stamp image not found - nothing removed '
                             '(see the "page 1 image" lines to adjust max_y / min_w / max_w).')

    # ---- page 2: attachment ----
    p2 = w.pages[1]
    s2 = p2.get_contents().get_data().decode('latin1')
    ms = list(BLK.finditer(s2))
    first = next(i for i, m in enumerate(ms) if unesc(m[4]).startswith('AS PER'))
    head_end, tail_start = ms[first - 1].end(), ms[-1].end()
    start_mcid = int(ms[first][1])
    lab = ['AS PER', 'PACKING', 'LIST']
    lines = [carton_line(*cartons[0], lab[0], f'{ct} CTNS OF {pcs} PCS')]
    for k, t in enumerate(desc_lines, 1):
        lines.append(put(lab[k] if k < 3 else '', 40, t))
    new, n, y = [], start_mcid, 608.98
    for t in lines:
        new.append(blk(n, y, t)); n += 1; y -= 11.16
    y -= 11.16
    for c in cartons[1:]:
        new.append(blk(n, y, carton_line(*c))); n += 1; y -= 22.32
    tl = put('', 5, '** Total:')
    tl = put(tl, 24, f'{ct:>2} CARTONS')
    tl = rjust_at(tl, 80, f'{kg:.3f}')
    tl = rjust_at(tl, 89, f'{cb:.3f}')
    new.append(blk(n, y, tl)); n += 1; y -= 22.32
    new.append(blk(n, y, '                                ---***    END  OF  FCR    ***---'))
    if y < 104:
        raise ValueError(f'{inv}: attachment too long for one page.')
    st2 = DecodedStreamObject()
    st2.set_data((s2[:head_end] + ''.join(new) + s2[tail_start:]).encode('latin1'))
    p2[NameObject('/Contents')] = w._add_object(st2)

    w.add_metadata({'/Title': f'FCR {receipt} - Invoice {inv}'})
    with open(out_path, 'wb') as f:
        w.write(f)
    return ct, kg, cb


# --------------------------------------------------------------------------
# 4. run everything (many PDFs x many ETDs)
# --------------------------------------------------------------------------
def _file_md5(path):
    with open(path, 'rb') as f:
        return hashlib.md5(f.read()).hexdigest()


def _unique(path, used):
    base, ext = os.path.splitext(path)
    cand, n = path, 2
    while cand.lower() in used:
        cand = f'{base}_{n}{ext}'
        n += 1
    used.add(cand.lower())
    return cand


def _resolve_invoice(ids, etd):
    """No INV.NO. in the PDF text -> find the invoice by PO#, then article, then customer order."""
    cands = list(etd)
    for key, field in (('po', 'pos'), ('art', 'arts'), ('order', 'orders')):
        if key != 'po' and ids.get('po'):
            break               # a PO that is in no ETD is a different invoice - an article/order hit would be a false match
        if ids.get(key):
            hit = [i for i in cands if ids[key] in etd[i][field]]
            if len(hit) == 1:
                return hit[0], key
            if hit:
                cands = hit
    return None, None


def run_many(pdf_paths, etd_paths, out_dir, force=False, log=print, pdf_names=None, etd_names=None):
    """Split every combined FCR PDF, checking against ALL ETD files together.
    One bad file never stops the others. Returns a list of
    (pdf_name, invoice, status, cartons, kgs, cbm, out_path)."""
    os.makedirs(out_dir, exist_ok=True)
    pdf_names = pdf_names or [os.path.basename(p) for p in pdf_paths]
    etd_names = etd_names or [os.path.basename(p) for p in etd_paths]

    # ---- ETD: merge all files / sheets ----
    etd = {}
    for p, n in zip(etd_paths, etd_names):
        try:
            tab = read_etd(p, log, n)
        except Exception as ex:
            log(f'!! ETD {n}: {ex} - file ignored')
            continue
        log(f'ETD {n}: {", ".join(tab)}')
        _merge_etd(etd, tab, n, log)
    if not etd:
        raise ValueError('No usable ETD: none of the Excel files has a Ctns / PCS / KGS / CBM table with invoice numbers.')
    log(f'ETD invoices (all files): {", ".join(etd)}')

    # ---- every PDF ----
    results, found, used, seen = [], set(), set(), {}
    for pdf_path, pname in zip(pdf_paths, pdf_names):
        h = _file_md5(pdf_path)
        if h in seen:
            log(f'-- {pname}: identical to {seen[h]} - skipped')
            results.append((pname, '', 'DUPLICATE FILE', '', '', '', ''))
            continue
        seen[h] = pname
        try:
            fcr = read_fcr(pdf_path)
        except Exception as ex:
            log(f'!! {pname}: cannot read - {ex}')
            results.append((pname, '', 'READ ERROR', '', '', '', ''))
            continue
        log(f'{pname}: invoices {", ".join(i or "(no INV.NO.)" for i, _, _ in fcr["groups"])}  (receipt {fcr["receipt"]})')

        pos, rows, stop = 0, fcr['rows'], False
        starts = fcr['starts']
        if starts:
            log(f'-- {pname}: carton lines split by the PDF itself ({len(starts)} blocks) - an invoice missing '
                f'from the ETD no longer blocks the others')
        ends = (starts[1:] + [len(rows)]) if starts else None
        for gi, (inv, desc, ids) in enumerate(fcr['groups']):
            label = inv or f'(PO {ids["po"] or "?"})'
            if stop:
                log(f'!! {pname} / {label}: skipped (an earlier invoice in this PDF could not be matched)')
                results.append((pname, label, 'SKIPPED', '', '', '', ''))
                continue
            if inv is None:                       # INV.NO. missing in the PDF text -> match via PO / article / order
                inv, how = _resolve_invoice(ids, etd)
                if inv:
                    log(f'-- {pname} / {label}: no INV.NO. in the PDF - matched {inv} by {how.upper()} in the ETD')
                else:
                    log(f'!! {pname} / {label}: no INV.NO. in the PDF and PO {ids["po"]} / art {ids["art"]} / '
                        f'order {ids["order"]} not found in any ETD - skipped')
                    results.append((pname, label, 'INVOICE NOT FOUND', '', '', '', ''))
                    stop = not starts
                    continue
            e = etd.get(inv)
            if e is None:
                log(f'!! {pname} / {inv}: not in any ETD - skipped')
                results.append((pname, inv, 'NOT IN ETD', '', '', '', ''))
                stop = not starts   # without the PDF's own blocks, carton lines can't be allocated without the ETD count
                continue
            found.add(inv)
            if starts:
                cartons = rows[starts[gi]:ends[gi]]
            else:
                got, cartons = 0, []
                while got < e['ctns'] and pos < len(rows):
                    cartons.append(rows[pos]); got += rows[pos][0]; pos += 1
            ct = sum(c[0] for c in cartons)
            kg = round(sum(c[1] for c in cartons), 3)
            cb = round(sum(c[2] for c in cartons), 3)
            ok = ct == e['ctns'] and abs(kg - e['kgs']) < 5e-4 and abs(cb - e['cbm']) < 5e-4
            status = 'OK' if ok else 'MISMATCH'
            made = '(not written)'
            if ok or force:
                out = _unique(os.path.join(out_dir, f'{inv}_FCR_{fcr["receipt"]}.pdf'), used)
                try:
                    build_pdf(pdf_path, inv, desc, cartons, e['pcs'], out, fcr['receipt'])
                    made = out
                except Exception as ex:
                    status, made = 'ERROR', '(not written)'
                    log(f'!! {pname} / {inv}: {ex}')
            log(f'{pname} / {inv}: FCR {ct} ctns {kg:.3f} kg {cb:.3f} cbm | ETD {e["ctns"]} ctns '
                f'{e["kgs"]:.3f} kg {e["cbm"]:.3f} cbm -> {status}  {made}')
            results.append((pname, inv, status, ct, kg, cb, made))
        if not starts and pos != len(rows) and not stop:
            log(f'!! {pname}: {len(rows) - pos} carton line(s) in the FCR were not used - check the file')

    for inv in etd:
        if inv not in found:
            log(f'!! {inv}: in ETD but not found in any FCR PDF')
            results.append(('', inv, 'NOT IN FCR', '', '', '', ''))

    report = os.path.join(out_dir, 'split_report.csv')
    with open(report, 'w', newline='', encoding='utf-8') as f:
        wr = csv.writer(f)
        wr.writerow(['pdf', 'invoice', 'status', 'cartons', 'kgs', 'cbm', 'file'])
        wr.writerows(results)
    log(f'Done. Report: {report}')
    return results


def run(pdf_path, etd_path, out_dir, force=False, log=print):
    """Single PDF + single ETD (kept for backward compatibility)."""
    res = run_many([pdf_path], [etd_path], out_dir, force=force, log=log)
    return [r[1:] for r in res]
