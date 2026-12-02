"""Rename commercial-invoice PDFs (e.g. C266489_INV.pdf) to the Invoice Number inside (C266489.pdf)."""
from __future__ import annotations

import io
import re
from collections import Counter

import pdfplumber

INV = r"(?:SC|C)\d{6}"
_LABEL_RE = re.compile(r"Invoice\s*Number[^\n]*\n\s*(" + INV + r")\b", re.I)
_ANY_RE = re.compile(r"\b(" + INV + r")\b")


def extract_invoice_number(pdf_bytes: bytes, filename: str = "") -> tuple[str, str]:
    """Return (invoice_no, source).  source: 'label' | 'vote' | 'filename' | ''."""
    pages = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages = [(p.extract_text() or "") for p in pdf.pages]
    except Exception:
        pass
    text = "\n".join(pages)

    # 1) value printed right under the "Invoice Number" label (most reliable)
    labelled = Counter(m.group(1).upper() for m in _LABEL_RE.finditer(text))
    if labelled:
        return labelled.most_common(1)[0][0], "label"

    # 2) any invoice-looking token, most frequent wins
    anyc = Counter(m.upper() for m in _ANY_RE.findall(text))
    if anyc:
        return anyc.most_common(1)[0][0], "vote"

    # 3) fall back to the file name
    m = _ANY_RE.search(filename.upper())
    if m:
        return m.group(1), "filename"
    return "", ""
