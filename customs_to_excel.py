#!/usr/bin/env python3
"""
customs_to_excel.py - read customs export PDF bundles and add their rows to the
CDC export Excel sheet. No AI service is used: digital PDFs are read with
pdfplumber, scanned PDFs with Tesseract OCR, and the fields are found with
fixed rules (regular expressions) defined below.

Usage
    python customs_to_excel.py E319336.pdf E56084.pdf --template CDC_Export_Report_2026.xlsx
    python customs_to_excel.py *.pdf --template sheet.xlsx --out result.xlsx
    python customs_to_excel.py            (no arguments: opens a small window, needs tkinter)

Rules for the sheet
  * one row per commercial invoice
  * one blank row between PDFs
  * new rows go below the last filled row of the template
"""
import argparse
import copy
import datetime as dt
import functools
import os
import re
import sys
from collections import Counter

# ----------------------------------------------------------------------------
# Settings you may want to change
# ----------------------------------------------------------------------------
OCR_DPI = 300                 # resolution used to read scanned pages
MIN_TEXT_CHARS = 250          # a page with less text than this is treated as scanned
OFFICE_SEA = "Sea Collect"    # CUSTOMS OFFICE CODE column for sea shipments
OFFICE_SEA_PREPAID = "Sea Prepaid"
OFFICE_AIR = "Air"
# Forwarder names searched in the forwarder documents, first match wins.
FORWARDERS = ["MAERSK", "DAMCO", "DHL", "KUEHNE", "SCHENKER", "FEDEX", "UPS", "EXPEDITORS", "DSV", "AGILITY", "TENG LAY", "ASIAN FREIGHT"]
DEFAULT_SHEET_NAME = "Customs sheet 2026"
# If Poppler / Tesseract are not on PATH, type their locations here (leave "" to auto-detect).
# Example: POPPLER_PATH = r"C:\poppler\Library\bin"
#          TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
POPPLER_PATH = r"C:\Users\Admin\OneDrive - S.E.C. Accessories Ltd\Desktop\poppler-26.09.0\Library\bin"
TESSERACT_CMD = ""

HEADERS = ['CAT.', 'NO.', 'INV.NO.', 'Customer', 'ONBOARD DATE', 'Customs Declaration no.', 'DATE',
           'CUSTOMS OFFICE CODE(SEA OR AIR )', 'COMMODITY CODE/HTS CODE', 'PROCEDURE CODE', 'C/O NO.', 'DATE',
           'DESCRIPTION', 'QTY/PC', 'QTY/SET', 'TOTAL PRICE (USD)', 'ERP  (USD)', 'DESTINATION', 'Rate KHR',
           'Amount/KHR', 'NW', 'GW', 'LIST OF CONTAINERS ', 'Kind of fabric', 'CUTSTOCK DATE:', 'RETURN DATE:',
           'Customs\nRecept', 'FWD', 'KIND CONTAINER', 'Form CO ']
DATE_COLS = (5, 7, 12, 25, 26)

# ----------------------------------------------------------------------------
# 1. Reading pages (text layer first, OCR for scanned pages)
# ----------------------------------------------------------------------------

@functools.lru_cache(maxsize=1)      # looked up once, not for every page
def _find_tools():
    """Return (poppler_bin_folder or None, tesseract_exe or None). Uses PATH first, then common places."""
    import glob
    import shutil
    home = os.path.expanduser("~")
    poppler = POPPLER_PATH if (POPPLER_PATH and os.path.isdir(POPPLER_PATH)) else None   # ignore a folder that does not exist on this PC
    tess = TESSERACT_CMD or None
    if getattr(sys, "frozen", False):                  # packaged .exe: use the copies bundled inside it (see build_exe.py)
        base = getattr(sys, "_MEIPASS", "")
        if not poppler and os.path.exists(os.path.join(base, "poppler", "pdftoppm.exe")):
            poppler = os.path.join(base, "poppler")
        if not tess and os.path.exists(os.path.join(base, "tesseract", "tesseract.exe")):
            tess = os.path.join(base, "tesseract", "tesseract.exe")
    if not poppler and not shutil.which("pdftoppm"):
        pats = []
        for root in ("C:\\", "C:\\Program Files\\", "C:\\Program Files (x86)\\", home + os.sep,
                     home + os.sep + "Downloads" + os.sep, home + os.sep + "Desktop" + os.sep,
                     os.path.dirname(os.path.abspath(__file__)) + os.sep):
            pats += [root + "poppler*" + os.sep + "**" + os.sep + "pdftoppm.exe"]
        for pat in pats:
            hits = glob.glob(pat, recursive=True)
            if hits:
                poppler = os.path.dirname(hits[0])
                break
    if not tess and not shutil.which("tesseract"):
        for cand in ("C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
                     "C:\\Program Files (x86)\\Tesseract-OCR\\tesseract.exe",
                     home + "\\AppData\\Local\\Programs\\Tesseract-OCR\\tesseract.exe"):
            if os.path.exists(cand):
                tess = cand
                break
    return poppler, tess


def check_tools():
    """Print whether OCR tools can be found. Run: python customs_to_excel.py --check"""
    import shutil
    poppler, tess = _find_tools()
    print("Poppler  :", poppler or ("on PATH: " + shutil.which("pdftoppm") if shutil.which("pdftoppm") else "NOT FOUND"))
    print("Tesseract:", tess or ("on PATH: " + shutil.which("tesseract") if shutil.which("tesseract") else "NOT FOUND"))
    print("Only scanned PDFs need these two. Digital PDFs work without them.")


KEY_PAGE_RE = re.compile(r"COMM\w{0,2}RCIAL\s+INV|PACK\w{0,2}NG\s+LIST|Tot\.?\s+Invoice\s+Amount", re.I)


def _remove_lines(gray):
    """Erase long table lines (box borders, double underlines under totals) that touch digits and spoil OCR."""
    import numpy as np
    import cv2
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 35, 15)
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (80, 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, 80))
    lines = cv2.add(cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk), cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk))
    lines = cv2.dilate(lines, np.ones((3, 3), np.uint8))
    return 255 - cv2.bitwise_and(bw, cv2.bitwise_not(lines))


def _page_consistent(text):
    """True when an invoice / packing list page adds up by itself (subtotals = grand total), so a second
    reading is not needed. Declaration pages are never 'consistent': they are always read twice."""
    try:
        if not re.search(r"COMM\w{0,2}RCIAL\s+INV|PACK\w{0,2}NG\s+LIST", text, re.I):
            return False
        srows, n = _subtotal_rows(text), _n_sections(text)
        if not n or len(srows) != n or any(r_[0] is None for r_ in srows):
            return False
        if re.search(r"PACK\w{0,2}NG\s+LIST", text, re.I):
            m = re.search(r"GRAND\s*TOTAL:?[^\d\n]{0,6}(\d[\d,]*)[^\d\n]{0,6}(\d[\d,]*[.,]\d{2})[^\d\n]{0,6}(\d[\d,]*[.,]\d{2})", text)
            if not m or any(len(r_[1]) != 2 for r_ in srows):
                return False
            return (sum(r_[0] for r_ in srows) == _num(m.group(1))
                    and abs(sum(r_[1][0] for r_ in srows) - _money(m.group(2))) <= 0.011
                    and abs(sum(r_[1][1] for r_ in srows) - _money(m.group(3))) <= 0.011)
        m = re.search(r"GRAND TOTAL:?[^\d\n]*(?<![\d,.])([\d,]+)(?![\d,.])[^\d\n]+([\d,]+\.\d{2})", text)
        if not m or any(len(r_[1]) != 1 for r_ in srows):
            return False
        return (sum(r_[0] for r_ in srows) == _num(m.group(1))
                and abs(sum(r_[1][0] for r_ in srows) - _num(m.group(2))) <= 0.011)
    except Exception:
        return False


def _ocr_page(pdf_path, page_no):
    """OCR one page. Returns (text, alt). `alt` is a second, independent reading (table lines removed) of
    invoice / packing list / declaration pages: the parser compares both readings, so one OCR slip no longer
    decides a number."""
    import numpy as np
    import cv2
    import pytesseract
    from pdf2image import convert_from_path
    poppler, tess = _find_tools()
    if tess:
        pytesseract.pytesseract.tesseract_cmd = tess
    try:
        img = convert_from_path(pdf_path, dpi=OCR_DPI, first_page=page_no, last_page=page_no, grayscale=True,
                                poppler_path=poppler)[0]
    except Exception as e:
        raise RuntimeError("Scanned page needs Poppler, which was not found. Install it, or set POPPLER_PATH at the "
                           "top of customs_to_excel.py (folder that contains pdftoppm.exe). Run with --check to test. "
                           f"Details: {e}")
    gray = np.array(img)
    text = pytesseract.image_to_string(gray, config="--psm 6")
    alt = ""
    if "LIST OF CONTAINERS" in text.upper():
        # table borders confuse OCR: remove long lines and read again
        text += "\n" + pytesseract.image_to_string(_remove_lines(gray), config="--psm 4")
    elif KEY_PAGE_RE.search(text) and not _page_consistent(text):
        alt = pytesseract.image_to_string(_remove_lines(gray), config="--psm 6")
    return text, alt


def _ocr_header(pdf_path, page_no):
    """Quick look at the top of a scanned page (cheap). Used to skip continuation pages."""
    import numpy as np
    from pdf2image import convert_from_path
    import pytesseract
    poppler, tess = _find_tools()
    if tess:
        pytesseract.pytesseract.tesseract_cmd = tess
    img = convert_from_path(pdf_path, dpi=150, first_page=page_no, last_page=page_no, grayscale=True,
                            poppler_path=poppler)[0]
    g = np.array(img)
    return pytesseract.image_to_string(g[: int(g.shape[0] * 0.28)], config="--psm 6")


def _cache_path(pdf_path):
    """Folder where OCR text of this exact file is remembered, so re-running the same PDF is instant."""
    import hashlib
    h = hashlib.sha1()
    with open(pdf_path, "rb") as fh:
        h.update(fh.read())
    h.update(str(OCR_DPI).encode())
    h.update(b"alt-v2")                      # cache format with the second reading
    d = os.path.join(os.path.expanduser("~"), ".customs_to_excel_cache")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, h.hexdigest() + ".json")


def read_pages(pdf_path, log=print):
    """Read every page. Digital pages: direct text. Scanned pages: OCR, run in parallel,
    skipping 'Attachment No.' continuation pages, with results cached on disk."""
    import json
    import pdfplumber
    from concurrent.futures import ThreadPoolExecutor
    pages = []
    todo = []
    with pdfplumber.open(pdf_path) as pdf:
        n = len(pdf.pages)
        for i, pg in enumerate(pdf.pages, 1):
            text = pg.extract_text() or ""
            if len(text.strip()) < MIN_TEXT_CHARS:
                pages.append({"n": i, "text": "", "ocr": True})
                todo.append(i)
            else:
                log(f"  page {i}/{n}: text")
                pages.append({"n": i, "text": text, "ocr": False})
    if not todo:
        return pages

    cache_file, cache = None, {}
    try:
        cache_file = _cache_path(pdf_path)
        if os.path.exists(cache_file):
            cache = json.load(open(cache_file, encoding="utf-8"))
    except Exception:
        cache_file, cache = None, {}

    def work(i):
        key = str(i)
        if key in cache:
            return i, cache[key], "cached", cache.get(key + "a", "")
        head = _ocr_header(pdf_path, i)
        if re.search(r"ATTACHMENT\s*N[O0]", head, re.I):
            return i, "", "skipped", ""      # continuation page of a forwarder receipt: nothing we need
        text, alt = _ocr_page(pdf_path, i)
        return i, text, "ocr", alt

    workers = max(1, min(os.cpu_count() or 1, 6, len(todo)))
    log(f"  {len(todo)} scanned page(s), reading with {workers} worker(s)...")
    first_error = None
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for fut in [ex.submit(work, i) for i in todo]:
            try:
                i, text, how, alt = fut.result()
            except Exception as e:
                first_error = first_error or e
                continue
            pg = pages[i - 1]
            pg["text"] = text
            pg["alt"] = alt
            pg["ocr"] = how == "ocr" or how == "cached"
            if how == "skipped":
                pg["ocr"] = False
            cache[str(i)] = text
            cache[str(i) + "a"] = alt
            log(f"  page {i}/{n}: scanned, {how}")
    if first_error:
        raise first_error
    if cache_file:
        try:
            json.dump(cache, open(cache_file, "w", encoding="utf-8"))
        except Exception:
            pass
    return pages

# ----------------------------------------------------------------------------
# 2. Field rules
# ----------------------------------------------------------------------------
MONTHS = {m: i for i, m in enumerate(
    ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"], 1)}


def _num(s):
    try:
        return float(str(s).replace(",", ""))
    except (TypeError, ValueError):
        return None


def _iso(d, m, y):
    try:
        return dt.date(int(y), int(m), int(d)).isoformat()
    except ValueError:
        return None


def _dmy(s):
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})", s)
    return _iso(m.group(1), m.group(2), m.group(3)) if m else None


WT_N = r"TOTAL\s*N\s*[.W]{0,2}\s*W\s*\.?\s*:?\s*(\d[\d,]*(?:\.\d+)?)"
WT_G = r"TOTAL\s*G\s*[.W]{0,2}\s*W\s*\.?\s*:?\s*(\d[\d,]*(?:\.\d+)?)"

# --- helpers for cross-checking numbers that OCR may have misread -----------------------------
MONEY = r"(?<![\d.,])(?:\d{1,3}(?:,\d{3})+\.\d{2}|\d+[.,]\d{2})(?!\d)"


def _money(s):
    """'1,673.59' -> 1673.59 ; OCR sometimes gives a comma as decimal point: '28,59' -> 28.59"""
    s = str(s).strip()
    if "." not in s and re.search(r",\d{2}$", s):
        s = s[:-3].replace(",", "") + "." + s[-2:]
    return _num(s)


def _n_sections(t):
    """Number of 'TOTAL : 8 CARTONS.' headers = number of style blocks = number of subtotal lines expected."""
    return len(re.findall(r"TOTAL\s*:[^\n]{0,14}?CARTON", t, re.I))


def _subtotal_rows(t):
    """Every 'TOTAL: qty ...' subtotal line, read tolerantly (OCR may spoil the word TOTAL or the quantity).
    Returns [(qty or None, [money, ...]), ...]."""
    rows = []
    for ln in t.splitlines():
        s_ = ln.strip()
        m = re.match(r"^[^\w\n]*(?:[A-Za-z]\s+)?T[O0]\w{0,3}\s?:(.*)$", s_, re.I)   # "TOTAL:", "y TOTAL:", "Tora:"
        if not m or re.search(r"CARTON|PACKED|KGS|N\s*\.?\s*W|G\s*\.?\s*W", s_, re.I):
            continue
        rest = m.group(1)
        ms = list(re.finditer(MONEY, rest))
        if not ms:
            continue
        q = re.search(r"(?<![\d.,])(\d{1,3}(?:,\d{3})*)(?![\d.,])", rest[:ms[0].start()])
        rows.append((int(_num(q.group(1))) if q else None, [_money(x.group(0)) for x in ms]))
    return rows


def _find_rate(texts):
    """Exchange rate (box 23, e.g. 4,083.0000). First read it from the page; if OCR spoiled it, work it out
    from the declaration itself: customs value (KHR) = item price (USD) x rate."""
    from collections import Counter
    rx = r"(?<![\d,.])(\d[,.]?\d{3})\s?[.,]\s?0{3,4}(?!\d)"

    def val(x):
        v = _num(re.sub(r"[,.]", "", x))
        return v if v is not None and 2000 <= v <= 9999 else None
    for t in texts:                                   # the line with the currency / "Exch. rate" first
        for ln in t.splitlines():
            if re.search(r"\bUSD\b|Exch", ln, re.I):
                for m in re.finditer(rx, ln):
                    if val(m.group(1)):
                        return val(m.group(1))
    for t in texts:
        for m in re.finditer(rx, t):
            if val(m.group(1)):
                return val(m.group(1))
    votes = Counter()
    text = "\n".join(texts)
    prices = {_money(x) for x in re.findall(MONEY, text)}
    values = {int(_num(x)) for x in re.findall(r"(?<![\d,.])\d{1,3}(?:,\d{3}){2,}(?![\d.,])", text)}
    for P in prices:
        if not P or P < 1:
            continue
        for V in values:
            r_ = round(V / P)
            if 3000 <= r_ <= 5000 and abs(V - r_ * P) <= 1.0:
                votes[r_] += 1
    return float(votes.most_common(1)[0][0]) if votes else None


def _vote(vals, tol=0.005, weights=None):
    """vals in order of trust. Returns (value, how_many_sources_agree, how_many_values). The value with the
    most weight wins (default weight 1 each); a tie goes to the value listed first."""
    weights = weights or [1.0] * len(vals)
    groups = []                      # [value, weight, count]
    n = 0
    for v, w in zip(vals, weights):
        if v is None:
            continue
        n += 1
        for g in groups:
            if abs(g[0] - v) <= tol:
                g[1] += w
                g[2] += 1
                break
        else:
            groups.append([v, w, 1])
    if not groups:
        return None, 0, 0
    best = max(groups, key=lambda g: g[1])
    return best[0], best[2], n


def _solve(cand_lists, target, tol):
    """Pick one candidate per invoice so that they add up to `target` (taken from the declaration)."""
    import itertools
    size = 1
    for c in cand_lists:
        size *= max(1, len(c))
    if not target or size > 20000:
        return None
    for combo in itertools.product(*[c or [None] for c in cand_lists]):
        if None not in combo and abs(sum(combo) - target) <= tol:
            return list(combo)
    return None


def _resolve(invoices, attr, key, label, targets, tol, warnings, as_int=False, allow_diff=True, plausible=None):
    """Choose the final value of one field for every invoice of a PDF.
    1) the value most sources agree on; 2) if the invoices do not add up to what the (verified) declaration
    figure says, try the other candidates until they do; 3) if exactly one invoice is still doubtful, work it
    out by difference. `plausible(inv, v)` can rule out impossible candidates (e.g. net weight above gross)."""
    for inv in invoices:
        named = inv["_c"][attr]
        ws = inv["_w"].get(attr) or [1.0] * len(named)
        trip = [(nm, v, w) for (nm, v), w in zip(named, ws)]
        if plausible:
            good = [x for x in trip if x[1] is None or plausible(inv, x[1])]
            if any(x[1] is not None for x in good):
                trip = good
        inv["_c"][attr] = [(nm, v) for nm, v, _ in trip]
        best, votes, n = _vote([v for _, v, _ in trip], weights=[w for _, _, w in trip])
        inv[key] = int(round(best)) if (as_int and best is not None) else best
        inv["_u"][attr] = best is None or votes == 1          # supported by a single reading only
    if not invoices:
        return
    targets = [t for t in targets if t]
    cur = None if any(i[key] is None for i in invoices) else sum(i[key] for i in invoices)
    if targets and cur is not None and any(abs(cur - t) <= tol for t in targets):
        return                                   # agrees with the declaration
    if targets:
        lists = []
        for inv in invoices:
            seen = []
            for _, v in inv["_c"][attr]:
                if v is not None and not any(abs(v - x) <= tol for x in seen):
                    seen.append(v)
            lists.append(seen)
        for t in targets:
            sol = _solve(lists, t, tol)
            if sol:
                for inv, v in zip(invoices, sol):
                    inv[key] = int(round(v)) if as_int else v
                return
        doubtful = [i for i in invoices if i["_u"][attr]]
        if (allow_diff and len(doubtful) == 1 and all(abs(t - targets[0]) <= tol for t in targets)
                and all(i[key] is not None for i in invoices if i is not doubtful[0])):
            v = round(targets[0] - sum(i[key] for i in invoices if i is not doubtful[0]), 2)
            if v > 0 and (not plausible or plausible(doubtful[0], v)):
                doubtful[0][key] = int(round(v)) if as_int else v
                shown = f"{v:,.0f}" if as_int else f"{v:,.2f}"
                warnings.append(f"Invoice {doubtful[0]['no']}: {label} worked out from the declaration total ({shown}) because "
                                f"the scan could not be read reliably. Check against the PDF.")
                return
    if attr == "amt":
        return                                   # the amount check against the declaration is reported by the caller
    for inv in invoices:
        named = [(nm, v) for nm, v in inv["_c"][attr] if v is not None]
        if inv["_u"][attr] and len({round(v, 2) for _, v in named}) > 1:
            warnings.append(f"Invoice {inv['no']}: {label} read differently ({', '.join(f'{nm} {v:g}' for nm, v in named)}); "
                            f"used {inv[key]:g}. Check against the PDF.")


def parse_bundle(pages, filename=""):
    warnings = []
    ocr_pages = [p["n"] for p in pages if p["ocr"]]
    if ocr_pages:
        warnings.append("Scanned pages were read by OCR (pages %s). Check numbers against the PDF." %
                        ", ".join(map(str, ocr_pages)))

    # every page can have a second reading ("alt"); both are searched, the answers are compared by voting
    alts = [{"n": p["n"], "text": p["alt"], "ocr": p["ocr"], "alt": True} for p in pages if p.get("alt")]
    scan = pages + alts
    decl_pages = [p for p in scan if re.search(r"33\s*Commodity|ADMINSTRATIVE|ADMINISTRATIVE DOCUMENT", p["text"], re.I)
                  and re.search(r"\bE\s?\d{4,7}\s+\d{2}/\d{2}/\d{4}", p["text"])]
    def _is_invoice(t):
        if not re.search(r"INV\.?\s*NO", t) or re.search(r"PACK\w{0,2}NG\s+LIST", t):
            return False
        return bool(re.search(r"COMM\w{0,2}RCIAL\s+INV", t) or ("GRAND" in t and re.search(r"PRICE\s*/\s*USD|AMOUNT", t)))
    invoice_pages = [p for p in scan if _is_invoice(p["text"])]
    pl_pages = [p for p in scan if re.search(r"PACK\w{0,2}NG\s+LIST", p["text"]) and re.search(r"INV\.?\s*NO", p["text"])
                and p not in invoice_pages]
    other_text = "\n".join(p["text"] for p in pages if p not in decl_pages and p not in invoice_pages and p not in pl_pages)
    all_text = "\n".join(p["text"] for p in pages)

    # --- declaration -------------------------------------------------------
    d = {}
    dtext = decl_pages[0]["text"] if decl_pages else all_text
    m = re.search(r"\bE\s?(\d{4,7})\s+(\d{2}/\d{2}/\d{4})", dtext)
    if m:
        d["no"], d["date"] = "E" + m.group(1), _dmy(m.group(2))
    else:
        warnings.append("Declaration number/date not found.")
    d["rate"] = _find_rate([dtext] + [p["text"] for p in pages if p not in invoice_pages and p not in pl_pages])
    if d["rate"] is None:
        warnings.append("Exchange rate not found.")
    m = re.search(r"\b(\d{4})\s*[|{\[]?\s*000\b", dtext)
    d["procedure"] = int(m.group(1)) if m else None
    if d["procedure"] is None:
        warnings.append("Procedure code not found.")
    usd_reads = []                                  # declared total, from every reading of the first declaration page
    first_decl = [p for p in decl_pages if not p.get("alt")][:1]
    for p in first_decl + [a for a in alts if first_decl and a["n"] == first_decl[0]["n"]]:
        for mm in re.finditer(r"USD[^\d\n]{0,5}([\d,]+\.\d{2})", p["text"], re.I):
            usd_reads.append(_num(mm.group(1)))
            break
    d["invoice_total"] = usd_reads[0] if usd_reads else None

    # --- transport, destination, customer (from invoices) --------------------
    transport = destination = customer = None
    for p in invoice_pages:
        for line in p["text"].splitlines():
            mm = re.search(r"BY\s+(SEA|AIR)\b.*\bTO\s+([A-Z][A-Z ]+?)\s*$", line.strip())
            if mm:
                transport, destination = mm.group(1).lower(), mm.group(2).title()
            mm = re.search(r"SOLD TO MESSRS\s*:?.*?-\s*([A-Z][A-Z0-9 &]+?)\s*$", line.strip())
            if mm and not customer:
                customer = mm.group(1).strip()
        if transport:
            break
    if not transport:
        warnings.append("Sea/air not found on the invoice.")
    if not destination:
        m = re.search(r"Country of Destination\s*[;:]?\s*\n(?:.*\s)?([A-Z][a-z]+(?: [A-Z][a-z]+)?)\s*$", dtext, re.M)
        destination = m.group(1) if m else None
        if not destination:
            warnings.append("Destination not found.")
    if not customer:
        customer = "ADIDAS" if "ADIDAS" in all_text.upper() else ""
        if not customer:
            # no "- BRAND" after SOLD TO: use the consignee on the invoice (e.g. "SCORE DRAW LTD" -> "SCORE DRAW")
            for p in invoice_pages:
                mm = re.search(r"CONSIGNEE\s*:\s*([A-Z][A-Z0-9 &.'\-]+?)\s*$", p["text"], re.M)
                if mm:
                    customer = re.sub(r"\s+(LTD|LIMITED|CO|INC|LLC|GMBH|AG|S\.?A\.?)\.?$", "", mm.group(1).strip(), flags=re.I).strip()
                    break
        if not customer:
            warnings.append("Customer not found.")

    # --- onboard date ----------------------------------------------------------
    onboard = None
    if transport == "air":
        m = re.search(r"\b(?:[A-Z]{2}|[A-Z]\d|\d[A-Z])\d{3,4}\s*/?\s*(\d{2}[/.-]\d{2}[/.-]\d{4})", dtext)
        onboard = _dmy(m.group(1).replace("-", "/").replace(".", "/")) if m else None
    else:
        m = re.search(r"SAILING DATE.*?(\d{1,2})\s*([A-Za-z]{3})[A-Za-z]*[.,;:\s]+(\d{4})", all_text, re.S | re.I)
        if m and m.group(2).upper() in MONTHS:
            onboard = _iso(m.group(1), MONTHS[m.group(2).upper()], m.group(3))
    if not onboard and transport != "air":
        lines_ = all_text.splitlines()
        for k, ln in enumerate(lines_):
            if re.search(r"\bETD\b", ln) and re.search(r"\bATD\b", ln):
                for nxt in lines_[k + 1:k + 3]:
                    ds = re.findall(r"(\d{1,2})[-/ ]([A-Za-z]{3})[-/ ](\d{2,4})", nxt)
                    if ds:
                        dd, mo, yy = ds[1] if len(ds) > 1 else ds[0]       # ATD (actual) if present, else ETD
                        if mo.upper() in MONTHS:
                            onboard = _iso(dd, MONTHS[mo.upper()], int(yy) + (2000 if len(yy) == 2 else 0))
                        break
                break
    if not onboard:
        warnings.append("Onboard date (sailing/flight date) not found. Fill it in by hand.")

    # --- forwarder, receipt, container -----------------------------------------
    fwd = ""
    for name in FORWARDERS:
        if re.search(r"\b" + name + r"\b", other_text, re.I):
            fwd = name if name != "SCHENKER" else "DB SCHENKER"
            break
    if not fwd:
        warnings.append("Forwarder not recognised. Add it to FORWARDERS in the script or fill in by hand.")
    receipt = ""
    m = (re.search(r"\bR\s?(\d{5})\b(?=\s+\d{2}/\d{2}/\d{4})", all_text)
         or re.search(r"Receipt No\.?[^\n]{0,40}?\bR\s?(\d{5})\b", all_text, re.I))
    if m:
        receipt = "R" + m.group(1)
    container, kind = "", ""
    ctext = "\n".join(p["text"] for p in pages if "LIST OF CONTAINERS" in p["text"].upper())
    found = []
    for x in re.findall(r"\b[A-Z0]{4,5}\s?\d\s?\d{6}\b", ctext):   # OCR may add/mis-read letters, e.g. "OO0CU8052613"
        x = re.sub(r"\s", "", x)
        owner, num = x[:-7], x[-7:]
        owner = owner[-4:].replace("0", "O")
        found.append(owner + num)
    if found:
        container = Counter(found).most_common(1)[0][0]
    ks = [a.replace("A", "4").replace("O", "0") + b
          for a, b in re.findall(r"(?<![0-9A-Z])(20|40|45|[A4][O0])\s?(HT|HC|GP|DC|RF|HQ)\b", ctext)]
    if ks:
        kind = Counter(ks).most_common(1)[0][0]
    freight_prepaid = bool(re.search(r"FREIGHT\s+PREPAID", other_text, re.I))

    # --- invoice numbers: OCR often drops or changes the letter ("266372", "G266372"); vote per digit group ---------
    NO_RE = re.compile(r"INV\.?\s*NO\.?\s*[:.]?\s*([A-Z€©¢]{0,3})\s?(\d{5,}(?:-\d+)?)")
    prefix_votes = {}
    for p in scan:
        for pre, dg in NO_RE.findall(p["text"]):
            prefix_votes.setdefault(dg, Counter())[pre.translate(str.maketrans("€©¢", "CCC"))] += 1
    for pre, dg in re.findall(r"IN\s*\+\s*PL\s*:\s*([A-Z]{0,3})\s?(\d{5,}(?:-\d+)?)", all_text):
        prefix_votes.setdefault(dg, Counter())[pre] += 2
    all_pre = Counter()
    for c_ in prefix_votes.values():
        all_pre.update({k: v for k, v in c_.items() if k})
    default_pre = all_pre.most_common(1)[0][0] if all_pre else ""

    def _inv_no(t):
        m_ = NO_RE.search(t)
        if not m_:
            return None
        dg = m_.group(2)
        pre = next((k for k, _ in (prefix_votes.get(dg) or Counter()).most_common() if k), default_pre)
        return pre + dg

    # --- packing lists: every weight/quantity is read in several ways so they can be compared ------------------
    pl_info = {}
    for p in pl_pages:
        t = p["text"]
        no = _inv_no(t)
        if not no:
            continue
        mn = re.search(WT_N, t, re.I)
        mg = re.search(WT_G, t, re.I)
        mgt = re.search(r"GRAND\s*TOTAL:?[^\d\n]{0,6}(\d[\d,]*)[^\d\n]{0,6}(\d[\d,]*[.,]\d{2})[^\d\n]{0,6}(\d[\d,]*[.,]\d{2})", t)
        srows = _subtotal_rows(t)
        sok = [r_ for r_ in srows if len(r_[1]) == 2]
        n_sec = _n_sections(t)
        complete = bool(n_sec) and len(srows) == n_sec and len(sok) == n_sec
        pl_info.setdefault(no, []).append({
            "qty": [_num(mgt.group(1)) if mgt else None,
                    sum(r_[0] for r_ in sok) if complete and all(r_[0] is not None for r_ in sok) else None],
            "nw": [_money(mgt.group(2)) if mgt else None,
                   round(sum(r_[1][0] for r_ in sok), 2) if complete else None,
                   _num(mn.group(1)) if mn else None],
            "gw": [_money(mgt.group(3)) if mgt else None,
                   round(sum(r_[1][1] for r_ in sok), 2) if complete else None,
                   _num(mg.group(1)) if mg else None],
        })

    # --- invoices: each invoice page can be read twice; candidates of both readings are merged ---------------------
    invoices, by_no = [], {}
    for p in invoice_pages:
        t = p["text"]
        no = _inv_no(t)
        if not no:
            continue
        mt = re.search(r"GRAND TOTAL:?[^\d\n]*(?<![\d,.])([\d,]+)(?![\d,.])[^\d\n]+([\d,]+\.\d{2})", t)
        grand_q = int(_num(mt.group(1))) if mt else None
        grand_a = _num(mt.group(2)) if mt else None
        if grand_a is None:      # the quantity next to the amount may be unreadable: take the amount alone
            mga = re.search(r"GRAND\s*TOTAL[^\n]*?(\d{1,3}(?:,\d{3})*\.\d{2})[\W_]*$", t, re.M)
            grand_a = _num(mga.group(1)) if mga else None
        # subtotal lines ("TOTAL: qty amount"), only trusted when one was read for every style block
        srows = _subtotal_rows(t)
        sok = [r_ for r_ in srows if len(r_[1]) == 1]
        n_sec = _n_sections(t)
        complete = bool(n_sec) and len(srows) == n_sec and len(sok) == n_sec
        sub_a = round(sum(r_[1][0] for r_ in sok), 2) if complete else None
        sub_q = sum(r_[0] for r_ in sok) if complete and all(r_[0] is not None for r_ in sok) else None
        biggest = max([r_[0] for r_ in srows if r_[0]] or [0])
        if grand_q is not None and biggest and grand_q < biggest:
            grand_q = None       # "GRAND TOTAL: 1)" -> a stray 1: the grand total cannot be below a subtotal
        # order lines "qty price amount": only lines where qty x price = amount are counted
        line_q = line_a = 0
        for q_, pr_, a_ in re.findall(r"(?<![\d,.])(\d[\d,]*)\s+(\d+\.\d{2})\s+(\d[\d,]*\.\d{2})(?!\d)", t):
            q_, pr_, a_ = _num(q_), _num(pr_), _num(a_)
            if q_ and abs(q_ * pr_ - a_) <= max(0.05, a_ * 0.002):
                line_q += int(q_)
                line_a += a_
        mn = re.search(WT_N, t, re.I)
        mg = re.search(WT_G, t, re.I)
        hts = []
        for h in re.findall(r"HTS\.?\s*CODE[^\w\n]{0,4}(\d{6,12})", t):
            h = h[:10]   # HTS is taken exactly as written on the invoice (8 or 10 digits)
            if h not in hts:
                hts.append(h)
        names = []
        for nm in re.findall(r"([A-Z][A-Z' /\-]*(?:\([A-Z ]+\))?)\s*\(HTS\.?\s*CODE", t):
            nm = re.sub(r"\s+", " ", nm).strip()
            if nm and nm not in names:
                names.append(nm)
        if not hts:
            # OCR sometimes garbles "(HTS.CODE :" (e.g. "HTS.CQDE", "LrScove"): read "NAME (garbage) : digits)" lines
            for ln in t.splitlines():
                m_ = re.match(r"^[^\w\n]*([A-Z][A-Z' /\-]*)[^:\n]{0,15}:\s*(\d{6,12})\)?\s*$", ln.strip())
                if m_:
                    h = m_.group(2)[:10]
                    if h not in hts:
                        hts.append(h)
                    nm = re.sub(r"\s+", " ", m_.group(1)).strip()
                    nm = re.sub(r"\s+[A-Z]{1,2}$", "", nm) if " " in nm else nm   # stray OCR letter, e.g. "SHIRT L"
                    if nm and nm not in names:
                        names.append(nm)
        fabric = "WOVEN" if re.search(r"\bWOVEN\b", t) else ("KNITTED" if re.search(r"\bKNIT", t) else "")
        inv = {
            "no": no, "desc": " / ".join(names), "hts": "/".join(hts), "fabric": fabric, "_u": {}, "_lines": [(line_q, line_a)],
            "_w": {"nw": [0.45], "gw": [0.45]},
            "_c": {
                "qty": [("invoice total", grand_q), ("invoice subtotals", sub_q)],
                "amt": [("invoice subtotals", sub_a), ("invoice total", grand_a)],
                "nw": [("invoice", _num(mn.group(1)) if mn else None)],
                "gw": [("invoice", _num(mg.group(1)) if mg else None)],
            },
        }
        ex = by_no.get(no)
        if ex is None:
            by_no[no] = inv
            invoices.append(inv)
            continue
        for k in ("qty", "amt", "nw", "gw"):          # second reading of the same invoice: add its candidates
            ex["_c"][k] += inv["_c"][k]
        for k in ("nw", "gw"):
            ex["_w"][k] += inv["_w"][k]
        ex["_lines"] += inv["_lines"]
        for k in ("desc", "hts", "fabric"):
            if not ex[k] and inv[k]:
                ex[k] = inv[k]

    for inv in invoices:                               # packing-list candidates (one set per reading)
        for pi in pl_info.get(inv["no"], []):
            pq, pn, pg = pi["qty"], pi["nw"], pi["gw"]
            inv["_c"]["qty"] += [("packing list total", pq[0]), ("packing list subtotals", pq[1])]
            inv["_c"]["nw"] += [("packing list total", pn[0]), ("packing list subtotals", pn[1]), ("packing list", pn[2])]
            inv["_c"]["gw"] += [("packing list total", pg[0]), ("packing list subtotals", pg[1]), ("packing list", pg[2])]
            inv["_w"]["nw"] += [1.0, 0.7, 0.45]
            inv["_w"]["gw"] += [1.0, 0.7, 0.45]
        q_best = _vote([v for _, v in inv["_c"]["qty"]])[0]
        line_ok = None
        for lq, la in inv["_lines"]:
            if lq and q_best is not None and lq == q_best:
                line_ok = round(la, 2)
                break
        inv["_c"]["amt"].append(("invoice lines", line_ok))

    # what the declaration itself says (item quantities, item prices, net masses of every item)
    decl_text = "\n".join(p["text"] for p in pages if p not in invoice_pages and p not in pl_pages)
    decl_hts = {c[:6] for c in re.findall(r"(?<!\d)(\d{8})\s*[|\[\]{}]?\s*00(?!\d)", decl_text)}
    if decl_hts:
        for inv in invoices:
            fixed = []
            for h in inv["hts"].split("/") if inv["hts"] else []:
                if len(h) >= 6 and h[:6] not in decl_hts:
                    near = [c for c in decl_hts if sum(x != y for x, y in zip(c, h[:6])) == 1]
                    if len(near) == 1:
                        warnings.append(f"Invoice {inv['no']}: HTS {h} was misread; the declaration has {near[0]} (used).")
                        h = near[0] + h[6:]
                fixed.append(h)
            inv["hts"] = "/".join(fixed)
    nar = [(_num(re.sub(r"[ ,]", "", q_)), _money(a_)) for q_, a_ in
           re.findall(r"\bNAR[\s_|]*(\d{1,3}(?:[ ,]\d{3})+|\d+)\s+(\d[\d,]*[.,]\d{2})", decl_text)]
    nets = [_money(x) for x in re.findall(r"\b\d{4}\s*[|{\[]?\s*000\s*[|\[\]}_]{0,2}\s*(\d[\d,]*\.\d{2})", decl_text)]
    mitems = re.search(r"(?:Nbr\s+of\s+Items|Total\s+No\.?\s+of\s+Items)[^\d\n]{0,25}(\d{1,2})\b", decl_text, re.I)
    n_items = int(mitems.group(1)) if mitems else None
    # a declaration figure is only used as a check when every item line was read (else its sum is too small)
    nar_ok = bool(nar) and (len(nar) == n_items if n_items else True)
    nets_ok = bool(nets) and len(nets) == len(nar) and (len(nets) == n_items if n_items else True)
    d_qty = sum(q_ for q_, _ in nar) if nar_ok else None
    d_amt = round(sum(a_ for _, a_ in nar), 2) if nar_ok else None
    d_nw = round(sum(nets), 2) if nets_ok else None
    # the declared total was read in up to two ways ("133,670.44" / "33,670.44"): the item prices decide, else the majority
    if d_amt and any(v is not None and abs(v - d_amt) <= 0.011 for v in usd_reads):
        d["invoice_total"] = d_amt
    elif usd_reads:
        d["invoice_total"] = Counter(v for v in usd_reads if v is not None).most_common(1)[0][0] if any(usd_reads) else None
    amt_targets = [d.get("invoice_total"), d_amt]
    # Amounts first. Quantities / net weights are only checked against the declaration when the invoices add up
    # to the declared amount, i.e. when no invoice of the declaration is missing from this list.
    _resolve(invoices, "amt", "total", "total amount", amt_targets, 0.011, warnings, allow_diff=bool(d_amt))
    cur_amt = None if any(i["total"] is None for i in invoices) else sum(i["total"] for i in invoices)
    amt_verified = bool(invoices) and cur_amt is not None and any(
        t and abs(cur_amt - t) <= 0.011 for t in amt_targets)
    _resolve(invoices, "qty", "qty", "quantity", [d_qty] if amt_verified else [], 0.5, warnings, as_int=True)
    _resolve(invoices, "gw", "gw", "gross weight", [], 0.011, warnings)
    _resolve(invoices, "nw", "nw", "net weight", [d_nw] if amt_verified else [], 0.011, warnings,
             plausible=lambda inv, v: inv.get("gw") is None or 0.5 * inv["gw"] <= v <= inv["gw"] * 1.001)
    for inv in invoices:
        miss = [k for k in ("desc", "hts", "qty", "total", "nw", "gw") if inv[k] in (None, "")]
        if miss:
            warnings.append(f"Invoice {inv['no']}: could not read {', '.join(miss)}.")
    if not invoices:
        warnings.append("No commercial invoices found in this PDF.")

    s = round(sum(i["total"] or 0 for i in invoices), 2)
    if d.get("invoice_total") and invoices and abs(s - d["invoice_total"]) > 0.01 \
            and not (d_amt and abs(s - d_amt) <= 0.011):
        warnings.append(f"Invoice totals add to {s:,.2f} but the declaration says {d['invoice_total']:,.2f}.")

    office = OFFICE_AIR if transport == "air" else (OFFICE_SEA_PREPAID if freight_prepaid else OFFICE_SEA)
    rows = []
    for i in invoices:
        rows.append({
            3: i["no"], 4: customer, 5: onboard, 6: d.get("no"), 7: d.get("date"), 8: office,
            9: i["hts"], 10: d.get("procedure"), 13: i["desc"], 14: i["qty"], 16: i["total"],
            18: destination, 19: d.get("rate"), 21: i["nw"], 22: i["gw"], 23: container,
            24: i["fabric"], 27: receipt, 28: fwd, 29: kind,
        })
    return {"file": os.path.basename(filename), "rows": rows, "warnings": warnings}

# ----------------------------------------------------------------------------
# 3. Excel
# ----------------------------------------------------------------------------

def _to_cell(col, v):
    if v is None or v == "":
        return None
    if col in DATE_COLS and isinstance(v, str) and re.match(r"\d{4}-\d{2}-\d{2}$", v):
        return dt.datetime.strptime(v, "%Y-%m-%d")
    return v


def write_excel(blocks, template, out):
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
    if template:
        wb = openpyxl.load_workbook(template)
        ws = wb.worksheets[0]
        hdr = next((r for r in range(1, 21) if str(ws.cell(r, 1).value or "").strip() == "CAT."), 5)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = DEFAULT_SHEET_NAME
        hdr = 5
        for c, h in enumerate(HEADERS, 1):
            cell = ws.cell(hdr, c, h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.fill = PatternFill("solid", fgColor="E8EEF7")
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = max(12, min(34, len(h) + 4))
        ws.column_dimensions["I"].width = 30
        ws.column_dimensions["M"].width = 38
        ws.freeze_panes = ws.cell(hdr + 1, 1)
    last = hdr
    for r in range(hdr + 1, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in (3, 6, 13, 16)):
            last = r
    style_row = last if last > hdr else None
    r = last + 2 if last > hdr else hdr + 1       # one blank row after the previous PDF
    first_new = r
    for bi, blk in enumerate(blocks):
        if not blk["rows"]:
            continue
        if r > first_new:
            r += 1                                  # one blank row between PDFs
        for row in blk["rows"]:
            for c in range(1, 31):
                cell = ws.cell(r, c)
                if style_row:
                    src = ws.cell(style_row, c)
                    if src.has_style:
                        cell._style = copy.copy(src._style)
                if c == 20:
                    cell.value = f"=P{r}*S{r}"
                    continue
                v = _to_cell(c, row.get(c))
                if v is not None:
                    cell.value = v
                    if c in DATE_COLS and not style_row:
                        cell.number_format = "dd-mmm-yy"
            r += 1
    wb.save(out)
    return first_new, r - 1

# ----------------------------------------------------------------------------
# 4. Command line and small window
# ----------------------------------------------------------------------------
SHOW = [(3, "INV.NO."), (6, "Decl."), (5, "Onboard"), (8, "Office"), (9, "HTS"), (14, "Qty"), (16, "USD"),
        (18, "Dest."), (19, "Rate"), (21, "NW"), (22, "GW"), (23, "Container"), (24, "Fabric"), (27, "Receipt"), (28, "FWD")]


def process(pdfs, template, out, log=print):
    blocks = []
    for f in pdfs:
        log(f"Reading {os.path.basename(f)}")
        blk = parse_bundle(read_pages(f, log), f)
        blocks.append(blk)
        for row in blk["rows"]:
            log("  row: " + " | ".join(f"{h}={row.get(c)}" for c, h in SHOW))
        for w in blk["warnings"]:
            log("  ! " + w)
    first, last = write_excel(blocks, template, out)
    log(f"Saved {out} (new rows {first}-{last})")
    return blocks


def default_out(template, pdfs):
    if template:
        base, ext = os.path.splitext(template)
        return base + "_filled" + ext
    return os.path.join(os.path.dirname(os.path.abspath(pdfs[0])), "CDC_Export_Report_filled.xlsx")


def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext
    root = tk.Tk()
    root.title("Customs PDF to Excel")
    st = {"pdfs": [], "tpl": None}
    box = scrolledtext.ScrolledText(root, width=110, height=24)
    lab = tk.Label(root, text="No files chosen", anchor="w")

    def say(m):
        box.insert("end", m + "\n"); box.see("end"); root.update()

    def pick_pdfs():
        st["pdfs"] = list(filedialog.askopenfilenames(filetypes=[("PDF", "*.pdf")]))
        lab.config(text=f"{len(st['pdfs'])} PDF, sheet: {st['tpl'] or 'new sheet'}")

    def pick_tpl():
        st["tpl"] = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")]) or None
        lab.config(text=f"{len(st['pdfs'])} PDF, sheet: {st['tpl'] or 'new sheet'}")

    def run():
        if not st["pdfs"]:
            messagebox.showinfo("Customs PDF to Excel", "Choose PDF files first."); return
        out = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=os.path.basename(default_out(st["tpl"], st["pdfs"])))
        if not out:
            return
        try:
            process(st["pdfs"], st["tpl"], out, say)
            messagebox.showinfo("Customs PDF to Excel", "Done. Check the messages for warnings.")
        except Exception as e:  # show any problem in the window
            say(f"ERROR: {e}")
    bar = tk.Frame(root)
    for t, cmd in (("1. Choose PDFs", pick_pdfs), ("2. Choose Excel sheet (optional)", pick_tpl), ("3. Extract and save", run)):
        tk.Button(bar, text=t, command=cmd).pack(side="left", padx=4, pady=6)
    bar.pack(); lab.pack(fill="x", padx=8); box.pack(padx=8, pady=8)
    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description="Add customs PDF data to the CDC export Excel sheet.")
    ap.add_argument("pdfs", nargs="*", help="PDF files (one bundle per file)")
    ap.add_argument("--template", "-t", help="existing Excel sheet to add rows to")
    ap.add_argument("--out", "-o", help="output .xlsx (default: <template>_filled.xlsx)")
    ap.add_argument("--check", action="store_true", help="test that Poppler and Tesseract can be found")
    a = ap.parse_args()
    if a.check:
        check_tools(); return
    if not a.pdfs:
        gui(); return
    process(a.pdfs, a.template, a.out or default_out(a.template, a.pdfs))


if __name__ == "__main__":
    main()
