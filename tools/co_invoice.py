"""Extract INVOICE NO (plus reference / date) from CO Reference Form (GSP) PDFs.

Works on scanned PDFs (OCR via Tesseract) and falls back gracefully on
digital PDFs (text layer is tried first).

Invoice numbers on these forms look like  C265983  or  SC260398
(1-2 letters + 6 digits).  OCR often confuses  S -> $ / 5,  C -> € / (,
O -> 0 ...  so several OCR passes are run, each result is normalised and
the passes vote on the answer.
"""
from __future__ import annotations

import io
import os
import re
import shutil
from collections import Counter
from dataclasses import dataclass, field

import pypdfium2 as pdfium
import pytesseract
from PIL import Image, ImageOps

# --- locate tesseract on Windows if it is not on PATH ---------------------
if not shutil.which("tesseract"):
    for _p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
               r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
               os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe")):
        if os.path.exists(_p):
            pytesseract.pytesseract.tesseract_cmd = _p
            break

INV_RE = re.compile(r"^(SC|C)(\d{6})$")
REF_RE = re.compile(r"\bKH[A-Z]{2}\d{10}\b")
DATE_RE = re.compile(r"(\d{2})\s*[-~]?\s*([A-Z]{3})\s*[-~]?\s*(20\d{2})")

_TO_DIGIT = str.maketrans({"O": "0", "o": "0", "D": "0", "Q": "0", "I": "1", "l": "1", "|": "1",
                           "!": "1", "Z": "2", "S": "5", "$": "5", "B": "8", "G": "6", "g": "9"})


@dataclass
class COResult:
    file: str
    invoice_no: str = ""
    reference_no: str = ""
    invoice_date: str = ""
    confidence: str = "none"          # high / medium / low / none
    candidates: dict = field(default_factory=dict)
    note: str = ""


# --------------------------------------------------------------------------
def _render(pdf_bytes: bytes, scale: float = 3.5) -> Image.Image:
    pdf = pdfium.PdfDocument(pdf_bytes)
    try:
        return pdf[0].render(scale=scale).to_pil().convert("L")   # scale 4 ~ 288 dpi
    finally:
        pdf.close()


def _normalise(tok: str) -> str | None:
    """Turn an OCR'd token into a valid invoice number, or None."""
    tok = re.sub(r"[^A-Za-z0-9$€£|!(]", "", tok)
    if len(tok) < 7:
        return None
    digits_raw, prefix_raw = tok[-6:], tok[:-6]
    digits = digits_raw.translate(_TO_DIGIT)
    if not digits.isdigit():
        return None
    # prefix: anything S-like (S $ 5) followed by C-like (C € ( G) -> SC ; else C
    p = prefix_raw.upper().translate(str.maketrans({"$": "S", "5": "S", "€": "C", "(": "C", "£": "C", "G": "C"}))
    p = re.sub(r"[^SC]", "", p)
    if p.endswith("SC") or (len(p) >= 2 and "S" in p and "C" in p):
        p = "SC"
    elif p.endswith("C"):
        p = "C"
    else:
        return None
    cand = p + digits
    return cand if INV_RE.match(cand) else None


def _invoice_from_text(text: str) -> list[str]:
    out = []
    for line in text.splitlines():
        if re.search(r"INV\w*\s*N|NVOI|INVO", line, re.I) and not re.search(r"DATE", line, re.I):
            tail = re.split(r"N[O0Q]\s*[:;?.]?", line, maxsplit=1, flags=re.I)
            tail = tail[-1] if len(tail) > 1 else line
            for tok in re.findall(r"[^\s:;]{7,10}", tail):
                n = _normalise(tok)
                if n:
                    out.append(n)
    return out


def _date_from_text(text: str) -> str:
    for line in text.splitlines():
        if re.search(r"INVOICE\s*D", line, re.I):
            tail = line.upper().split(":", 1)[-1]
            m = re.search(r"([0-9OIL]{2})\s*[-~ ]*\s*(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s*[-~ ]*\s*(20[0-9OIL]{2})", tail)
            if m:
                fix = lambda x: x.replace("O", "0").replace("I", "1").replace("L", "1")
                dd = fix(m.group(1))
                if dd.isdigit() and 1 <= int(dd) <= 31:
                    return f"{dd}-{m.group(2)}-{fix(m.group(3))}"
    return ""


def _preprocess(im: Image.Image, mode: str) -> Image.Image:
    if mode == "gray":
        return im
    if mode == "contrast":
        return ImageOps.autocontrast(im, cutoff=2)
    if mode == "bw":
        return ImageOps.autocontrast(im, cutoff=2).point(lambda v: 255 if v > 150 else 0)
    return im


def extract_co_invoice(pdf_bytes: bytes, filename: str = "") -> COResult:
    res = COResult(file=filename)

    # 1) digital text layer (fast path)
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            txt = pdf.pages[0].extract_text() or ""
    except Exception:
        txt = ""
    votes: Counter = Counter()
    if len(txt) > 80:
        for c in _invoice_from_text(txt):
            votes[c] += 3
        m = REF_RE.search(txt)
        if m:
            res.reference_no = m.group(0)

    # 2) OCR: description area first (small = fast), stop early once passes agree;
    #    full page only if nothing usable was found
    page = _render(pdf_bytes)
    W, H = page.size
    regions = [("desc", (int(W * .17), int(H * .30), int(W * .67), int(H * .85))),
               ("page", (0, 0, W, H))]
    all_text = ""
    dates: Counter = Counter()
    for rname, box in regions:
        if rname == "page" and votes and votes.most_common(1)[0][1] >= 3:
            break
        crop = page.crop(box)
        for mode, psm in (("gray", 6), ("contrast", 4), ("bw", 6), ("gray", 4), ("contrast", 6)):
            img = _preprocess(crop, mode)
            try:
                t = pytesseract.image_to_string(img, config=f"--psm {psm}")
            except pytesseract.TesseractNotFoundError:
                res.note = "Tesseract OCR is not installed"
                return res
            all_text += "\n" + t
            for c in _invoice_from_text(t):
                votes[c] += 1
            d = _date_from_text(t)
            if d:
                dates[d] += 1
            if votes and votes.most_common(1)[0][1] >= 3 and len(votes) == 1 and dates:
                break
        if votes and votes.most_common(1)[0][1] >= 3:
            break

    # 3) reference no. / invoice date
    if not res.reference_no:
        head = page.crop((int(W * .50), 0, int(W * .90), int(H * .06)))
        for psm in (6, 7):
            all_text += "\n" + pytesseract.image_to_string(_preprocess(head, "contrast"), config=f"--psm {psm}")
        refs = Counter(REF_RE.findall(all_text))
        if refs:
            res.reference_no = refs.most_common(1)[0][0]
    if dates:
        res.invoice_date = dates.most_common(1)[0][0]

    # 4) decide
    res.candidates = dict(votes.most_common())
    if votes:
        (best, n1), *rest = votes.most_common()
        n2 = rest[0][1] if rest else 0
        res.invoice_no = best
        total = sum(votes.values())
        share = n1 / total
        res.confidence = "high" if share >= .8 and n1 >= 3 else "medium" if share >= .6 else "low"
        if n2 and share < .8:
            res.note = "OCR readings disagreed - please verify"
    else:
        res.note = "INVOICE NO not found"
    return res
