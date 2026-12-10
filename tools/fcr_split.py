#!/usr/bin/env python3
"""
FCR Splitter engine (used by tools/fcr_split_ui.py)
===================================================
Split a combined Forwarder's Cargo Receipt (FCR) PDF into one FCR PDF per
invoice, keeping the ORIGINAL layout (same pages, fonts, watermark) and
replacing the totals / carton lines with the figures from the ETD Excel.

What it does
------------
1. Reads the ETD Excel (columns Ctns / PCS / KGS / CBM and the invoice no. in
   the "ship to code" column) -> expected figures per invoice.
2. Reads the combined FCR PDF: description block per invoice (INV.NO.Cxxxxxx)
   and every carton line (cartons, kgs, cbm).
3. Gives each invoice its carton lines (in PDF order, until the ETD carton
   count is reached) and CHECKS cartons / kgs / cbm against the ETD.
4. Writes <invoice>_FCR_<receipt>.pdf  (page 1 + 1 attachment page).
   The Maersk stamp on page 1 is kept exactly as in the original
   (set REMOVE_STAMP = True to strip it instead).
"""
import csv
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


# --------------------------------------------------------------------------
# 1. ETD Excel
# --------------------------------------------------------------------------
def read_etd(path):
    """Return {invoice_no: dict(ctns, pcs, kgs, cbm, so, po)}"""
    wb = load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for hi, row in enumerate(rows):
            hdr = {str(v).strip().lower(): i for i, v in enumerate(row) if v is not None}
            if {'ctns', 'pcs', 'kgs', 'cbm'} <= set(hdr):
                out = {}
                for r in rows[hi + 1:]:
                    if not any(v not in (None, '') for v in r):
                        if out:
                            break
                        continue
                    inv = None
                    if 'ship to code' in hdr and r[hdr['ship to code']]:
                        inv = str(r[hdr['ship to code']]).strip().upper()
                    if not inv or not INV_RE.match(inv):
                        inv = next((str(v).strip().upper() for v in r if v and INV_RE.match(str(v).strip().upper())), None)
                    if not inv:
                        continue
                    g = lambda k: r[hdr[k]] if k in hdr else None
                    out[inv] = dict(ctns=int(g('ctns')), pcs=int(g('pcs')), kgs=float(g('kgs')),
                                    cbm=float(g('cbm')), so=g('s/o no.'), po=g('po#'))
                if out:
                    return out
    raise ValueError('ETD: could not find a table with Ctns / PCS / KGS / CBM columns.')


# --------------------------------------------------------------------------
# 2. combined FCR PDF
# --------------------------------------------------------------------------
def read_fcr(path):
    rd = PdfReader(path)
    if len(rd.pages) < 2:
        raise ValueError('FCR PDF needs a page 1 plus at least one attachment page.')
    rows, desc, total_line, receipt = [], [], None, None
    state = None  # None -> before data, 'desc' -> collecting description, 'rows' -> carton rows
    for pi in range(1, len(rd.pages)):
        s = rd.pages[pi].get_contents().get_data().decode('latin1')
        blocks = [(int(m[1]), unesc(m[4])) for m in BLK.finditer(s)]
        if not blocks:
            raise ValueError(f'Page {pi + 1}: text layout not recognised (is this the Excel-made FCR?).')
        in_data = pi > 1 and False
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
                if state is None:
                    state = 'desc'            # the "AS PER PACKING LIST" row starts the description summary
                else:
                    state = 'rows'
            elif t.strip() and state == 'desc':
                desc.append(t[40:].rstrip())
    # description groups end at the PO line
    groups, cur = [], []
    for d in desc:
        cur.append(d)
        if re.match(r'\d{10}\s', d):
            groups.append(cur)
            cur = []
    inv_groups = []
    for g in groups:
        m = re.search(r'INV\.NO\.([A-Z]\d+)', ''.join(g))
        if not m:
            raise ValueError('Could not find INV.NO. in description block:\n' + '\n'.join(g))
        inv_groups.append((m[1], g))
    return dict(reader=rd, rows=rows, groups=inv_groups, total=total_line, receipt=receipt or 'FCR')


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
# 4. run everything
# --------------------------------------------------------------------------
def run(pdf_path, etd_path, out_dir, force=False, log=print):
    os.makedirs(out_dir, exist_ok=True)
    etd = read_etd(etd_path)
    fcr = read_fcr(pdf_path)
    log(f'ETD invoices : {", ".join(etd)}')
    log(f'FCR invoices : {", ".join(i for i, _ in fcr["groups"])}  (receipt {fcr["receipt"]})')

    results, pos = [], 0
    rows = fcr['rows']
    for inv, desc in fcr['groups']:
        e = etd.get(inv)
        if e is None:
            log(f'!! {inv}: not in ETD - skipped')
            results.append((inv, 'NOT IN ETD', '', '', '', ''))
            # still consume its cartons is impossible without ETD count -> stop allocation safely
            break
        got, cartons = 0, []
        while got < e['ctns'] and pos < len(rows):
            cartons.append(rows[pos]); got += rows[pos][0]; pos += 1
        ct = sum(c[0] for c in cartons)
        kg = round(sum(c[1] for c in cartons), 3)
        cb = round(sum(c[2] for c in cartons), 3)
        ok = ct == e['ctns'] and abs(kg - e['kgs']) < 5e-4 and abs(cb - e['cbm']) < 5e-4
        status = 'OK' if ok else 'MISMATCH'
        out = os.path.join(out_dir, f'{inv}_FCR_{fcr["receipt"]}.pdf')
        if ok or force:
            build_pdf(pdf_path, inv, desc, cartons, e['pcs'], out, fcr['receipt'])
            made = out
        else:
            made = '(not written)'
        log(f'{inv}: FCR {ct} ctns {kg:.3f} kg {cb:.3f} cbm | ETD {e["ctns"]} ctns {e["kgs"]:.3f} kg '
            f'{e["cbm"]:.3f} cbm -> {status}  {made}')
        results.append((inv, status, ct, kg, cb, made))
    missing = [i for i in etd if i not in [g[0] for g in fcr['groups']]]
    for i in missing:
        log(f'!! {i}: in ETD but not found in the FCR PDF')
        results.append((i, 'NOT IN FCR', '', '', '', ''))
    if pos != len(rows):
        log(f'!! {len(rows) - pos} carton line(s) in the FCR were not used - check the file')
    with open(os.path.join(out_dir, 'split_report.csv'), 'w', newline='', encoding='utf-8') as f:
        wr = csv.writer(f)
        wr.writerow(['invoice', 'status', 'cartons', 'kgs', 'cbm', 'file'])
        wr.writerows(results)
    log(f'Done. Report: {os.path.join(out_dir, "split_report.csv")}')
    return results
