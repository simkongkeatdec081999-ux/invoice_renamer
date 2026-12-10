"""Core logic: copy the adidas 'Document checklist for import customs clearance'
PDF once per invoice number. The old number is removed from the PDF text and the
new one is written at the same position / size / spacing (Arial Bold)."""
import io
import os

import pdfplumber
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject, ContentStream, NameObject, TextStringObject
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

BOLD_FONTS = [
    r"C:\Windows\Fonts\arialbd.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    "/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf",
    "/Library/Fonts/Arial Bold.ttf",
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
]
BAD_CHARS = r'<>:"/\|?*'


def _font():
    for p in BOLD_FONTS:
        if os.path.exists(p):
            try:
                pdfmetrics.getFont("InvBold")
            except KeyError:
                pdfmetrics.registerFont(TTFont("InvBold", p))
            return "InvBold"
    return "Helvetica-Bold"


def detect_old_number(pdf_bytes: bytes) -> str:
    """Number printed to the right of the 'Invoice No.' label."""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        words = pdf.pages[0].extract_words()
    for i, w in enumerate(words):
        if w["text"] == "No." and i and words[i - 1]["text"] == "Invoice":
            for v in words[i + 1:]:
                if abs(v["top"] - w["top"]) < 8 and v["x0"] > w["x1"]:
                    return v["text"]
    raise ValueError("Could not find the invoice number in this PDF.")


def _tj_text(operands):
    return "".join(x for x in operands[0] if isinstance(x, str))


def make_copy(template: bytes, old: str, new: str) -> bytes:
    writer = PdfWriter()
    writer.append(PdfReader(io.BytesIO(template)))
    page = writer.pages[0]
    cs = ContentStream(page.get_contents(), writer)
    ops = cs.operations
    pos = size = charsp = None
    for i, (operands, op) in enumerate(ops):
        if op == b"TJ" and _tj_text(operands) == old:
            for j in range(i - 1, max(i - 15, 0), -1):
                o, p = ops[j]
                if p == b"Tm" and pos is None:
                    pos = (float(o[4]), float(o[5]))
                elif p == b"Tf" and size is None:
                    size = float(o[1])
                elif p == b"Tc" and charsp is None:
                    charsp = float(o[0])
            ops[i] = ([ArrayObject([TextStringObject("")])], b"TJ")
            break
    else:
        raise ValueError(f"Text '{old}' not found in the PDF content.")
    page[NameObject("/Contents")] = writer._add_object(cs)

    mb = page.mediabox
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(float(mb.width), float(mb.height)))
    t = c.beginText(pos[0], pos[1])
    t.setFont(_font(), size or 7.2)
    t.setCharSpace(charsp or 0)
    t.textOut(new)
    c.drawText(t)
    c.save()
    buf.seek(0)
    page.merge_page(PdfReader(buf).pages[0])
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


# ---------------------------------------------------------------- screenshot OCR
import re  # noqa: E402

# the leading C is optional: OCR often loses it next to the PDF icon in a file list
_NUM_RE = re.compile(r"(?<![A-Za-z0-9])C?\s?(\d{6})(?:\s?-\s?(\d{1,2}))?(?![0-9])", re.I)


def _ocr_text(img_bytes: bytes) -> str:
    """Read text from an image. Uses rapidocr (pip only) if installed,
    otherwise pytesseract (needs the tesseract program)."""
    try:
        from rapidocr_onnxruntime import RapidOCR
        res, _ = RapidOCR()(img_bytes)
        return "\n".join(r[1] for r in (res or []))
    except ImportError:
        pass
    try:
        import pytesseract
        from PIL import Image
        im = Image.open(io.BytesIO(img_bytes)).convert("L")
        im = im.resize((im.width * 2, im.height * 2))
        return pytesseract.image_to_string(im, config="--psm 6")
    except ImportError:
        raise RuntimeError("No OCR engine installed. Add 'rapidocr-onnxruntime' "
                           "to requirements.txt.")


def numbers_from_image(img_bytes: bytes) -> list:
    """Invoice numbers like C266985 or C266985-1 found in a screenshot."""
    out = []
    for m in _NUM_RE.finditer(_ocr_text(img_bytes)):
        n = "C" + m.group(1) + (f"-{m.group(2)}" if m.group(2) else "")
        if n not in out:
            out.append(n)
    return out
