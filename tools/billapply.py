"""Bill Apply DAMCO - core logic (no Streamlit here).

Inputs
  * ETD loading-plan workbook  (one sheet = one container: vessels, container/seal, PO lines with
    ctns / pcs / kgs / cbm and the invoice number in the 'ship to code' column)
  * Commercial-invoice workbooks (C266495-USA-SEA.xlsx ...; read from the
    'TRX_EXIMInvoiceFormRpt.Design' sheet: date, consignee, category blocks, PO lines)
  * Template Bill_Apply_DAMCO_ETD.xlsx (one waybill per sheet, named by invoice no)

Output: one workbook, one sheet per invoice, cloned from the template sheet and filled in.
The template's text-box labels / divider lines are drawings that openpyxl drops, so they are
re-attached to every output sheet by post-processing the saved zip.
"""
from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

TEMPLATE_PATH = Path(__file__).parent / "templates" / "Bill_Apply_DAMCO_ETD.xlsx"
LOGO_PATH = Path(__file__).parent / "templates" / "maersk_logo.png"
DESIGN_SHEET = "TRX_EXIMInvoiceFormRpt.Design"
INV_RE = re.compile(r"^C\d{5,7}(-\d{1,2})?$")
SUB_RE = re.compile(r"INV\.?\s*NO\.?\s*:?\s*(C\d{5,7}-\d{1,2})\b")
PO_RE = re.compile(r"^\d{8,12}$")
FOOTER_ROW = 48          # first row of the template footer; the description area ends above it


# --------------------------------------------------------------------------- helpers
def design_sheet(names: list[str]) -> str | None:
    """Name of the invoice form tab. Excel copies get renamed, e.g. 'TRX_EXIMInvoiceFormRpt.Desi (2)'."""
    if DESIGN_SHEET in names:
        return DESIGN_SHEET
    return next((n for n in names if n.startswith("TRX_EXIMInvoiceFormRpt")), None)


def _s(v) -> str:
    """Cell value -> clean single-line-ish string."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _num(v) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _fmt_cbm(x: float) -> str:
    return f"{round(x, 3):.3f}".rstrip("0").rstrip(".") if x else "0"


def _country_short(txt: str) -> str:
    t = txt.strip().upper()
    return {"UNITED STATES OF AMERICA": "USA", "UNITED STATES": "USA", "UNITED ARAB EMIRATES": "UAE"}.get(t, t)


# --------------------------------------------------------------------------- data classes
@dataclass
class EtdLine:
    po: str
    sku: str
    ctns: float
    pcs: float
    kgs: float
    cbm: float
    so: str = ""
    invoice: str = ""          # invoice no written in the ETD row (may be blank)
    sheet: str = ""


@dataclass
class EtdContainer:
    sheet: str
    container: str = ""
    size: str = ""
    carrier_seal: str = ""
    damco_seal: str = ""
    feeder: str = ""
    feeder_voy: str = ""
    feeder_pol: str = ""
    feeder_etd: date | None = None
    feeder_pod: str = ""
    mother: str = ""
    mother_voy: str = ""
    mother_pol: str = ""
    mother_etd: date | None = None
    mother_pod: str = ""
    lines: list[EtdLine] = field(default_factory=list)


@dataclass
class InvLine:
    po: str
    cust_po: str
    art: str
    size: str
    pcs: float
    price: float


@dataclass
class InvBlock:
    desc: str                 # "MEN'S PULLOVER  (HTS.CODE : 6110303053)"  (CAT.nnn removed)
    material: str
    style: str
    lines: list[InvLine] = field(default_factory=list)


@dataclass
class Invoice:
    no: str
    date_txt: str             # "DATE : OCTOBER 31 , 2026"
    inv_txt: str              # "INV.NO.  C266495"
    consignee_name: str
    consignee_addr: list[str]
    dest_country: str
    cartons: float
    gw: float
    customer_no: str
    blocks: list[InvBlock]
    source: str = ""
    sub_of: dict[str, str] = field(default_factory=dict)    # PO -> "C266433-1" (from the INV/PL tabs)


# --------------------------------------------------------------------------- readers
def read_etd(src) -> list[EtdContainer]:
    """Read every sheet of an ETD loading-plan workbook (path / file-like)."""
    wb = openpyxl.load_workbook(src, data_only=True)
    out: list[EtdContainer] = []
    for ws in wb.worksheets:
        hdr_row = None
        for r in range(1, ws.max_row + 1):
            if _s(ws.cell(r, 1).value).upper() == "CONTAINER":
                hdr_row = r
                break
        if hdr_row is None:
            continue
        c = EtdContainer(sheet=ws.title)
        v = hdr_row + 1
        c.container = _s(ws.cell(v, 1).value).replace(" ", "")
        c.size = _s(ws.cell(v, 2).value)
        c.carrier_seal = _s(ws.cell(v, 3).value)
        c.damco_seal = _s(ws.cell(v, 4).value)

        def d(x):
            if isinstance(x, datetime):
                return x.date()
            return x if isinstance(x, date) else None

        for r in range(hdr_row + 1, ws.max_row + 1):
            lab = _s(ws.cell(r, 1).value).lower()
            if lab.startswith("feeder"):
                c.feeder, c.feeder_voy = _s(ws.cell(r, 2).value), _s(ws.cell(r, 3).value)
                c.feeder_pol, c.feeder_etd = _s(ws.cell(r, 4).value), d(ws.cell(r, 5).value)
                c.feeder_pod = _s(ws.cell(r, 6).value)
            elif lab.startswith("mother"):
                c.mother, c.mother_voy = _s(ws.cell(r, 2).value), _s(ws.cell(r, 3).value)
                c.mother_pol, c.mother_etd = _s(ws.cell(r, 4).value), d(ws.cell(r, 5).value)
                c.mother_pod = _s(ws.cell(r, 6).value)
        # PO table
        t = None
        for r in range(hdr_row + 1, ws.max_row + 1):
            if _s(ws.cell(r, 1).value).upper() == "CNEE":
                t = r
                break
        if t is None:
            continue
        so_col = 3                                                     # default; look for the "S/O NO." header
        for cc in range(1, min(ws.max_column, 20) + 1):
            if _s(ws.cell(t, cc).value).upper().replace(" ", "").startswith("S/O"):
                so_col = cc
                break
        merged: dict[tuple[int, int], object] = {}
        for rng in ws.merged_cells.ranges:
            top = ws.cell(rng.min_row, rng.min_col).value
            for mr in range(rng.min_row, rng.max_row + 1):
                for mc in range(rng.min_col, rng.max_col + 1):
                    merged[(mr, mc)] = top

        def val(row, col):
            return _s(merged.get((row, col), ws.cell(row, col).value))

        for r in range(t + 1, ws.max_row + 1):
            po = _s(ws.cell(r, 5).value)
            if not PO_RE.match(po):
                continue
            inv = ""
            for cc in range(12, min(ws.max_column, 20) + 1):          # any cell that looks like C266495
                if INV_RE.match(val(r, cc).upper()):
                    inv = val(r, cc).upper()
            c.lines.append(EtdLine(
                po=po, sku=_s(ws.cell(r, 6).value), so=val(r, so_col),
                ctns=_num(ws.cell(r, 10).value), pcs=_num(ws.cell(r, 11).value),
                kgs=_num(ws.cell(r, 12).value), cbm=_num(ws.cell(r, 13).value),
                invoice=inv, sheet=ws.title))
        if c.lines:
            out.append(c)
    return out


def _sub_invoices(wb) -> dict[str, str]:
    """PO -> sub-invoice no., for every tab headed "INV.NO. Cxxxxxx-N"."""
    out: dict[str, str] = {}
    for ws in wb.worksheets:
        if ws.title == design_sheet(wb.sheetnames):
            continue
        sub = ""
        for row in ws.iter_rows():
            for cell in row:
                txt = _s(cell.value)
                m = SUB_RE.search(txt.upper())
                if m:
                    sub = m.group(1)
                elif sub and PO_RE.match(txt) and txt.startswith("0"):
                    out.setdefault(txt, sub)
    return out


def read_invoice(src, name: str = "") -> Invoice:
    wb = openpyxl.load_workbook(src, data_only=True)
    ws = wb[design_sheet(wb.sheetnames) or wb.sheetnames[0]]
    g = lambda a: _s(ws[a].value)  # noqa: E731

    inv_txt, date_txt = g("C8"), g("C9")
    m = re.search(r"(C\d{5,7})", inv_txt.upper())
    inv_no = m.group(1) if m else Path(name).stem.split("-")[0].upper()

    cons_name = g("E13")
    addr_lines = [x.strip() for x in g("E14").replace("\r", "").split("\n") if x.strip()]

    dest = ""
    mm = re.search(r"TO\s*:\s*(.+)$", g("C19"), re.I)
    if mm:
        dest = _country_short(mm.group(1))

    cartons = gw = 0.0
    cust = ""
    blocks: list[InvBlock] = []
    cur: InvBlock | None = None
    state = ""
    for r in range(24, ws.max_row + 1):
        c = _s(ws.cell(r, 3).value)
        up = c.upper()
        if up.startswith("TOTAL :") and "CARTON" in up:
            mc = re.search(r"([\d,]+)\s*CARTON", up)
            cartons = float(mc.group(1).replace(",", "")) if mc else 0
        if up.startswith("CUSTOMER NO"):
            cust = c
        elif up.startswith("CAT.") or "HTS.CODE" in up:
            # block header: "CAT.nnn MEN'S PULLOVER (HTS.CODE : ...)" (old layout) or just
            # "MEN'S T-SHIRT (HTS.CODE : ...)" (newer layout without the CAT. prefix)
            cur = InvBlock(desc=re.sub(r"^CAT\.\s*\d+\s*", "", c, flags=re.I).strip(), material="", style="")
            blocks.append(cur)
            state = "mat"
        elif cur is not None and state == "mat" and c:
            cur.material, state = c, "style"
        elif cur is not None and state == "style" and up.startswith("STYLE"):
            cur.style, state = c, "hdr"
        elif cur is not None and up.startswith("PO.NO"):
            state = "lines"
        elif cur is not None and state == "lines" and PO_RE.match(c):
            cur.lines.append(InvLine(
                po=c, cust_po=_s(ws.cell(r, 4).value), art=_s(ws.cell(r, 11).value),
                size=_s(ws.cell(r, 15).value), pcs=_num(ws.cell(r, 19).value),
                price=_num(ws.cell(r, 21).value)))
        # weights (text in column N)
        n = _s(ws.cell(r, 14).value).upper()
        mg = re.search(r"TOTAL G\.W\.:\s*([\d,\.]+)", n)
        if mg:
            gw = float(mg.group(1).replace(",", ""))
    return Invoice(no=inv_no, date_txt=date_txt, inv_txt=inv_txt, consignee_name=cons_name,
                   consignee_addr=addr_lines, dest_country=dest, cartons=cartons, gw=gw,
                   customer_no=cust, blocks=[b for b in blocks if b.lines], source=name, sub_of=_sub_invoices(wb))


# --------------------------------------------------------------------------- grouping
@dataclass
class Bill:
    invoice: Invoice
    container: EtdContainer
    lines: list[EtdLine]
    warnings: list[str] = field(default_factory=list)
    sub_no: str = ""             # "C266433-1" when the invoice file splits this part off

    @property
    def no(self) -> str:
        """Invoice no. of this bill (sheet name)."""
        return self.sub_no or self.invoice.no

    @property
    def so(self) -> str:
        """Distinct S/O numbers of this bill's ETD lines (normally one, e.g. PNH3769374)."""
        return " / ".join(dict.fromkeys(l.so for l in self.lines if l.so))

    @property
    def ctns(self): return sum(l.ctns for l in self.lines)
    @property
    def pcs(self): return sum(l.pcs for l in self.lines)
    @property
    def kgs(self): return sum(l.kgs for l in self.lines)
    @property
    def cbm(self): return sum(l.cbm for l in self.lines)


def build_bills(containers: list[EtdContainer], invoices: dict[str, Invoice]) -> tuple[list[Bill], list[str]]:
    """Group ETD lines per (container sheet, invoice, S/O). The invoice no. written in the ETD
    row is used; if the row has none, it is found by the PO number."""
    po_to_inv: dict[str, str] = {}
    for inv in invoices.values():
        for b in inv.blocks:
            for l in b.lines:
                po_to_inv.setdefault(l.po, inv.no)
    notes: list[str] = []
    bills: list[Bill] = []
    for cont in containers:
        groups: dict[tuple[str, str, str], list[EtdLine]] = {}    # (invoice, S/O, sub-invoice)
        for ln in cont.lines:
            etd_no, _, etd_sfx = ln.invoice.partition("-")
            ino = etd_no or po_to_inv.get(ln.po)
            if not ino:
                notes.append(f"Sheet '{cont.sheet}': PO {ln.po} has no invoice (not in any invoice file, no invoice no. in ETD).")
                continue
            if etd_no and po_to_inv.get(ln.po) and etd_no != po_to_inv[ln.po]:
                notes.append(f"Sheet '{cont.sheet}': PO {ln.po} is {ln.invoice} in the ETD but also listed in invoice file {po_to_inv[ln.po]} – used the ETD ({ln.invoice}).")
            sub = invoices[ino].sub_of.get(ln.po, "") if ino in invoices else ""
            if etd_sfx:
                sub = ln.invoice
            groups.setdefault((ino, ln.so, sub), []).append(ln)
        first = list(dict.fromkeys((k[0], k[1]) for k in groups))
        for key in sorted(groups, key=lambda k: (first.index((k[0], k[1])), k[2])):   # base, -1, -2
            ino, so, sub = key
            lines = groups[key]
            inv = invoices.get(ino)
            if inv is None:
                pos_txt = ", ".join(dict.fromkeys(l.po for l in lines))
                notes.append(f"Sheet '{cont.sheet}': invoice {ino} listed in ETD but its invoice file was not uploaded – skipped PO {pos_txt}.")
                continue
            bills.append(Bill(invoice=inv, container=cont, lines=lines, sub_no=sub))
    # compare with the invoice totals over ALL its bills (an invoice can have several S/O)
    for inv in invoices.values():
        own = [b for b in bills if b.invoice.no == inv.no]
        if not own:
            continue
        warn: list[str] = []
        ctns, kgs = sum(b.ctns for b in own), sum(b.kgs for b in own)
        pos = {l.po for b in own for l in b.lines}
        pcs = sum(b.pcs for b in own)
        inv_pcs = sum(l.pcs for bl in inv.blocks for l in bl.lines if l.po in pos)
        if inv.cartons and abs(inv.cartons - ctns) > 0.5:
            warn.append(f"Cartons: ETD {ctns:g} vs invoice {inv.cartons:g}")
        if abs(inv_pcs - pcs) > 0.5:
            warn.append(f"PCS: ETD {pcs:g} vs invoice {inv_pcs:g}")
        if inv.gw and abs(inv.gw - kgs) > 0.05:
            warn.append(f"G.W.: ETD {kgs:.2f} vs invoice {inv.gw:.2f}")
        for b in own:
            b.warnings.extend(warn)
    etd_pos = {l.po for c in containers for l in c.lines}
    for b_inv in invoices.values():
        inv_po = dict.fromkeys(l.po for bl in b_inv.blocks for l in bl.lines)
        missing = [po for po in inv_po if po not in etd_pos]
        if missing and len(missing) < len(inv_po):
            txt = ", ".join(
                f"{po} ({sum(l.pcs for bl in b_inv.blocks for l in bl.lines if l.po == po):g} PCS)" for po in missing)
            notes.append(f"Invoice {b_inv.no}: PO not found in the ETD file, so NOT on any sheet: {txt}")
    for ino in invoices:
        if ino not in {b.invoice.no for b in bills}:
            notes.append(f"Invoice {ino} was uploaded but is not in the ETD file – no sheet created.")
    return bills, notes


# --------------------------------------------------------------------------- workbook writer
@dataclass
class Options:
    seal_mode: str = "auto"          # auto | carrier | damco | both
    waybill_prefix: str = ""         # e.g. "KAM2026"
    waybill_start: str = ""          # e.g. "102489" -> incremented per sheet; blank = leave empty
    merge_same_po: bool = False      # one row per PO/art (sum pcs) instead of one row per invoice line
    consignee_override: str = ""     # multi-line text, replaces consignee from invoice
    notify: str = "SAME AS CONSIGNEE"


def _seal(c: EtdContainer, mode: str) -> str:
    car = c.carrier_seal if c.carrier_seal and c.carrier_seal.replace(" ", "") != c.container else ""
    if mode == "carrier":
        return c.carrier_seal
    if mode == "damco":
        return c.damco_seal
    if mode == "both":
        return " / ".join(x for x in (c.carrier_seal, c.damco_seal) if x)
    return car or c.damco_seal          # auto


def _consignee_lines(inv: Invoice, override: str) -> list[str]:
    """-> [name, addr1, addr2, contact]  (template rows A10..A13)."""
    if override.strip():
        raw = [x.strip() for x in override.splitlines() if x.strip()]
        name, rest = raw[0], raw[1:]
    else:
        name, rest = inv.consignee_name, inv.consignee_addr
    contact = [x for x in rest if re.match(r"(TEL|ATTN|FAX)", x, re.I)]
    addr = [x for x in rest if x not in contact]
    # template order is "TEL:.. ATTN:.."
    contact.sort(key=lambda x: 0 if x.upper().startswith("TEL") else 1)
    while len(addr) > 2:
        addr[1] = addr[1] + ", " + addr.pop(2)
    addr += [""] * (2 - len(addr))
    return [name, addr[0], addr[1], "  ".join(contact)]


def _merge_lines(lines: list[InvLine]) -> list[InvLine]:
    out: dict[tuple, InvLine] = {}
    for l in lines:
        k = (l.po, l.cust_po, l.art)
        if k in out:
            out[k].pcs += l.pcs
        else:
            out[k] = InvLine(l.po, l.cust_po, l.art, "", l.pcs, 0)
    return list(out.values())


def _copy_style(src, dst):
    dst._style = src._style  # noqa: SLF001


def _rows_needed(inv: Invoice, pos: set[str], merge: bool) -> int:
    """Last row used by the description blocks + invoice no. / date."""
    r, first = 30, True
    for blk in inv.blocks:
        lines = [l for l in blk.lines if l.po in pos]
        if not lines:
            continue
        n = len(_merge_lines(lines)) if merge else len(lines)
        r += (0 if first else 1) + 4 + n          # gap + desc/material/style/header + lines
        first = False
    return max(38, r + 1) + 1


def _push_footer(ws, extra: int):
    """Insert `extra` blank rows above the footer, keeping merges and row heights."""
    if extra <= 0:
        return
    merged = [m.bounds for m in ws.merged_cells.ranges if m.min_row >= FOOTER_ROW]
    for c1, r1, c2, r2 in merged:
        ws.unmerge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    last = ws.max_row
    heights = {r: ws.row_dimensions[r].height for r in range(FOOTER_ROW, last + 1)}
    hidden = {r for r in range(FOOTER_ROW, last + 1) if ws.row_dimensions[r].hidden}
    ws.move_range(f"A{FOOTER_ROW}:{get_column_letter(ws.max_column)}{last}", rows=extra)
    for r in range(FOOTER_ROW, FOOTER_ROW + extra):
        ws.row_dimensions[r].height = 12.6
    for r, h in heights.items():
        ws.row_dimensions[r + extra].height = h
        ws.row_dimensions[r + extra].hidden = r in hidden
    for c1, r1, c2, r2 in merged:
        ws.merge_cells(start_row=r1 + extra, start_column=c1, end_row=r2 + extra, end_column=c2)


def _fill_sheet(ws, tpl_ws, bill: Bill, opt: Options, waybill_no: str) -> int:
    """Fill one sheet; returns the number of rows the footer was pushed down."""
    inv, cont = bill.invoice, bill.container
    # ---- clear old dynamic cells -------------------------------------------------------
    for a in ("A13",):
        ws[a].hyperlink = None
    for coord in ["F3", "A10", "A11", "A12", "A13", "A15", "A21", "C21", "A23", "C23", "A25", "C25",
                  "C28", "D28", "H28", "I28", "D29", "B52", "B53", "A54", "B54"]:
        ws[coord].value = None
    for r in range(30, 48):
        for col in range(1, 10):
            if col == 1 and r <= 34:
                continue                      # A30..A34 are static shipping-mark labels
            if col <= 2 and r >= 38:          # container / seal columns handled below
                ws.cell(r, col).value = None
                continue
            ws.cell(r, col).value = None
    # ---- header ----------------------------------------------------------------------
    ws["F3"] = waybill_no or None
    cl = _consignee_lines(inv, opt.consignee_override)
    ws["A10"], ws["A11"], ws["A12"], ws["A13"] = cl[0], cl[1] or None, cl[2] or None, cl[3] or None
    ws["A13"]._style = ws["A12"]._style  # noqa: SLF001  (template A13 carried a blue tel: hyperlink style)
    ws["A15"] = opt.notify
    pol = cont.feeder_pol.strip().title()
    ws["A21"] = pol
    ws["C21"] = pol
    ws["A23"] = cont.feeder.strip()
    ws["C23"] = cont.feeder_voy
    ws["A25"] = cont.mother_pod.strip().upper() or cont.feeder_pod.strip().upper()
    ws["C25"] = inv.dest_country or ""
    # ---- totals ----------------------------------------------------------------------
    n_ctn = int(round(bill.ctns))
    ws["C28"] = f"{n_ctn} CARTONS = {int(round(bill.pcs))} PCS"
    ws["D28"] = f"TOTAL : {n_ctn} CARTONS. "
    ws["H28"] = f"{bill.kgs:.2f}"
    ws["I28"] = _fmt_cbm(bill.cbm)
    ws["D29"] = inv.customer_no
    # ---- description blocks ----------------------------------------------------------
    pos = {l.po for l in bill.lines}
    extra = max(0, _rows_needed(inv, pos, opt.merge_same_po) - (FOOTER_ROW - 2))
    _push_footer(ws, extra)
    for rr in range(30, FOOTER_ROW + extra):          # never hide item lines
        ws.row_dimensions[rr].hidden = False
    r = 30
    styles = {k: tpl_ws[k]._style for k in ("D30", "D33", "E33", "F33", "H33", "D34", "E34", "F34", "H34")}  # noqa: SLF001
    first = True
    for blk in inv.blocks:
        lines = [l for l in blk.lines if l.po in pos]
        if not lines:
            continue
        if opt.merge_same_po:
            lines = _merge_lines(lines)
        if not first:
            r += 1
        first = False
        for txt in (blk.desc, blk.material, blk.style):
            ws.cell(r, 4).value = txt
            ws.cell(r, 4)._style = styles["D30"]  # noqa: SLF001
            r += 1
        for col, txt, key in ((4, "PO.NO.", "D33"), (5, "CUSTOMER PO NO.", "E33"), (6, "ART.NO.", "F33"), (8, "PCS", "H33")):
            ws.cell(r, col).value = txt
            ws.cell(r, col)._style = styles[key]  # noqa: SLF001
        r += 1
        last_po = None
        for l in lines:
            if l.po != last_po:
                ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value = l.po, l.cust_po, l.art
            for col, key in ((4, "D34"), (5, "E34"), (6, "F34"), (8, "H34")):
                ws.cell(r, col)._style = styles[key]  # noqa: SLF001
            ws.cell(r, 8).value = int(l.pcs) if float(l.pcs).is_integer() else l.pcs
            last_po = l.po
            r += 1
    # ---- invoice no / date, container / seal -----------------------------------------
    r_inv = max(38, r + 1)
    ws.cell(r_inv, 4).value = inv.inv_txt.replace(inv.no, bill.no)
    ws.cell(r_inv + 1, 4).value = inv.date_txt
    for rr in (r_inv, r_inv + 1):
        ws.cell(rr, 4)._style = tpl_ws["D38"]._style  # noqa: SLF001
    ws["A38"], ws["B38"] = tpl_ws["A38"].value, tpl_ws["B38"].value
    ws["A39"], ws["B39"] = cont.container, _seal(cont, opt.seal_mode)
    # ---- vessel / dates --------------------------------------------------------------
    ws[f"B{52 + extra}"] = cont.feeder_etd           # landed on board = feeder departure
    ws[f"B{53 + extra}"] = f"{cont.mother.strip()} {cont.mother_voy.strip()}".strip()
    ws[f"A{54 + extra}"] = f"ETD {cont.mother_pol.strip().upper()} :"
    ws[f"B{54 + extra}"] = cont.mother_etd
    return extra


def _sheet_title(name: str, used: set[str]) -> str:
    t = re.sub(r"[\[\]:*?/\\]", "-", name)[:31]
    base, i = t, 2
    while t.lower() in used:
        t = f"{base[:26]} ({i})"
        i += 1
    used.add(t.lower())
    return t


def _waybill(opt: Options, i: int, bill: Bill) -> str:
    """Way Bill No.: numbered series if a start no. was given, else the S/O no. from the ETD."""
    if opt.waybill_start.strip():
        return _next_waybill(opt, i)
    return opt.waybill_prefix + bill.so


def _next_waybill(opt: Options, i: int) -> str:
    if not opt.waybill_start.strip():
        return ""
    m = re.match(r"^(\D*)(\d+)$", opt.waybill_start.strip())
    if not m:
        return opt.waybill_prefix + opt.waybill_start.strip()
    pre, num = m.groups()
    return f"{opt.waybill_prefix}{pre}{int(num) + i:0{len(num)}d}"


def waybill_index(bills: list[Bill]) -> list[int]:
    """Series position per bill: C266433, -1, -2 of the same container + S/O share one number."""
    seen: dict[tuple, int] = {}
    return [seen.setdefault((b.container.sheet, b.invoice.no, b.so), len(seen)) for b in bills]


def build_workbook(bills: list[Bill], opt: Options, template=TEMPLATE_PATH) -> bytes:
    """Return xlsx bytes: one sheet per bill, template drawings re-attached."""
    template_bytes = Path(template).read_bytes() if isinstance(template, (str, Path)) else template.read()
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    tpl_ws = wb.worksheets[0]
    used: set[str] = set()
    new_ws = []
    extras: list[int] = []
    for i, b in zip(waybill_index(bills), bills):
        ws = wb.copy_worksheet(tpl_ws)
        ws.title = _sheet_title(b.no, used)
        extras.append(_fill_sheet(ws, tpl_ws, b, opt, _waybill(opt, i, b)))
        new_ws.append(ws)
    # drop template sheets, external link and the broken 't' names
    for w in list(wb.worksheets):
        if w not in new_ws:
            wb.remove(w)
    wb._external_links = []  # noqa: SLF001
    for k in list(wb.defined_names.keys()):
        del wb.defined_names[k]
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = False
        for k in list(ws.defined_names.keys()):
            del ws.defined_names[k]
    wb.active = 0
    wb.worksheets[0].sheet_view.tabSelected = True
    buf = io.BytesIO()
    wb.save(buf)
    return _attach_drawings(buf.getvalue(), template_bytes, extras)


def _shift_drawing(xml: bytes, extra: int) -> bytes:
    """Move anchor points at/below the footer down by `extra` rows (anchor rows are 0-based)."""
    if not extra:
        return xml

    def bump(m):
        r = int(m.group(2))
        return f"{m.group(1)}{r + extra if r >= FOOTER_ROW - 1 else r}{m.group(3)}"

    return re.sub(r"(<(?:xdr:)?row>)(\d+)(</(?:xdr:)?row>)", bump, xml.decode("utf8")).encode("utf8")


def _add_logo(drawing: bytes) -> bytes:
    """Add the header logo picture (top right, under the title) to the drawing XML."""
    png = LOGO_PATH.read_bytes()
    w, h = int.from_bytes(png[16:20], "big"), int.from_bytes(png[20:24], "big")
    cx = 125 * 9525                      # 125 px wide, in EMU
    cy = cx * h // w
    anchor = (
        '<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<xdr:from><xdr:col>7</xdr:col><xdr:colOff>428625</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>28575</xdr:rowOff></xdr:from>'
        f'<xdr:ext cx="{cx}" cy="{cy}"/>'
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="900" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>'
        '<xdr:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
        '</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
    )
    xml = drawing.decode("utf8")
    return re.sub(r"</(?:xdr:)?wsDr>\s*$", lambda m: anchor + m.group(0), xml).encode("utf8")


def _attach_drawings(xlsx: bytes, template_xlsx: bytes, extras: list[int]) -> bytes:
    """Re-attach the template's drawing (text-box labels + divider lines) to every sheet."""
    with zipfile.ZipFile(io.BytesIO(template_xlsx)) as zt:
        drawing = zt.read("xl/drawings/drawing1.xml")
    zin = zipfile.ZipFile(io.BytesIO(xlsx))
    files = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    wbxml = files["xl/workbook.xml"].decode("utf8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf8")
    rid_to_target = dict(re.findall(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels))
    rid_to_target.update({a: b for b, a in re.findall(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
    sheet_rids = re.findall(r'<sheet [^>]*?r:id="([^"]+)"', wbxml)
    ct = files["[Content_Types].xml"].decode("utf8")
    add_ct = ""
    for i, rid in enumerate(sheet_rids, start=1):
        target = rid_to_target[rid].lstrip("/")
        sheet_path = target if target.startswith("xl/") else "xl/" + target
        sx = files[sheet_path].decode("utf8")
        rel_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
        dname = f"xl/drawings/drawing{i}.xml"
        files[dname] = _shift_drawing(drawing, extras[i - 1])
        if LOGO_PATH.exists():
            files[dname] = _add_logo(files[dname])
            files["xl/media/logo_hdr.png"] = LOGO_PATH.read_bytes()
            files[f"xl/drawings/_rels/drawing{i}.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                'Target="../media/logo_hdr.png"/></Relationships>').encode("utf8")
        add_ct += f'<Override PartName="/{dname}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
        if rel_path in files:
            rx = files[rel_path].decode("utf8")
            rid_d = "rIdDrw1"
            rx = rx.replace("</Relationships>",
                            f'<Relationship Id="{rid_d}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{i}.xml"/></Relationships>')
        else:
            rid_d = "rIdDrw1"
            rx = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  f'<Relationship Id="{rid_d}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{i}.xml"/></Relationships>')
        files[rel_path] = rx.encode("utf8")
        if 'xmlns:r=' not in sx.split(">", 2)[1] and "xmlns:r=" not in sx[:600]:
            sx = sx.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
        tag = f'<drawing r:id="{rid_d}"/>'
        # <drawing> must come after pageSetup/headerFooter/rowBreaks/colBreaks and before legacyDrawing/tableParts/extLst
        m = re.search(r"<(legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b", sx)
        sx = sx[:m.start()] + tag + sx[m.start():] if m else sx.replace("</worksheet>", tag + "</worksheet>")
        files[sheet_path] = sx.encode("utf8")
    if LOGO_PATH.exists() and 'Extension="png"' not in ct:
        add_ct += '<Default Extension="png" ContentType="image/png"/>'
    files["[Content_Types].xml"] = ct.replace("</Types>", add_ct + "</Types>").encode("utf8")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        zo.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))
        for n, b in files.items():
            zo.writestr(n, b)
    return out.getvalue()


def output_name(etd_name: str) -> str:
    stem = Path(etd_name).stem.strip() or "ETD"
    return f"Bill_Apply_DAMCO_{stem}.xlsx"
