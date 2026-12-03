"""Find the INVOICE NO inside a (scanned) CO / GSP PDF and build a new file name."""
import io
import os
import re
import threading
from dataclasses import dataclass

import pytesseract
from collections import Counter

from PIL import Image, ImageOps

os.environ.setdefault("OMP_THREAD_LIMIT", "1")   # let several PDFs run in parallel
VERSION = "2026-12-03.7"
LOCATOR_SCALE = 0.6   # shown in the app; bump when reading logic changes
FULL_DPI = 300                       # the number itself is always read at this resolution
LOC_DPI = int(FULL_DPI * LOCATOR_SCALE)   # the locator only needs a rough picture (180 dpi)
REGION = (0.08, 0.25, 0.72, 0.90)   # where the INVOICE NO label normally sits (fractions of the page)
# Remembered positions of the number from pages that read cleanly, newest first. One per form layout
# (CO Reference Form, AANZ, Form E ...), so a mixed batch does not keep overwriting a single memory.
# Shared by all worker threads: the tuple is only ever replaced as a whole, never edited in place.
_HINTS: tuple = ()          # entries: (page_no, rect as fractions, loose)
_MAX_HINTS = 3
# PyMuPDF is not thread-safe: every call into it (open, render, text) takes this lock. Tesseract runs outside it.
_FITZ_LOCK = threading.RLock()

# Default Tesseract location on Windows (change here if installed elsewhere)
_WIN_TESS = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
if os.name == "nt" and os.path.exists(_WIN_TESS):
    pytesseract.pytesseract.tesseract_cmd = _WIN_TESS

# Packaged .exe: use the Tesseract that is bundled inside it (see build_exe.py)
import sys
if getattr(sys, "frozen", False):
    _bundled = os.path.join(getattr(sys, "_MEIPASS", ""), "tesseract", "tesseract.exe")
    if os.path.exists(_bundled):
        pytesseract.pytesseract.tesseract_cmd = _bundled
        os.environ["TESSDATA_PREFIX"] = os.path.join(os.path.dirname(_bundled), "tessdata")

# "INVOICE NO: SC260398" / "C265981-1"  (tolerates OCR noise such as INVOTCE / NO?)
LABEL_RE = re.compile(r"INV\w{0,4}\s*N(?:[O0Q]|C(?=[:.;,?!\s]))?[:.;,?!\s]{0,4}(?P<val>[^\n]{0,24})", re.I)
_NO_WORD_RE = re.compile(r"^N[O0QC]?[:.;,?!]?$", re.I)
# prefix letters (non-greedy) + 6 digits (OCR look-alikes allowed) + optional "-1" suffix
VALUE_RE = re.compile(r"^([A-Z]{0,3}?)([0-9OZIL]{6})(?![0-9])(?:[-\u2013\u2014_~]+(\d{1,2}))?")
STRICT_RE = re.compile(r"^S?C\d{6}(-\d{1,2})?$")   # e.g. C265537, SC260398, C265981-1
DIGIT_FIX = str.maketrans("OZIL", "0211")

EXPECTED_RE = STRICT_RE


@dataclass
class Result:
    invoice_no: str = ""
    status: str = "not found"      # ok | review | not found
    method: str = ""               # text | ocr
    page: int = 0
    options: str = ""              # other numbers the OCR saw (to help a human decide)
    line_png: bytes = b""          # picture of the INVOICE NO line, for a quick visual check


def _norm_value(val: str) -> str:
    """Turn raw text that should start with the invoice number into C######(-#) / SC######(-#), or ''."""
    val = re.sub(r"[^A-Z0-9\-\u2013\u2014_~]", "", val)
    v = VALUE_RE.match(val)
    if not v:
        return ""
    prefix, digits, suffix = v.group(1), v.group(2).translate(DIGIT_FIX), v.group(3)
    if digits == "000000":                           # "OOOOOO" garbage from lines/boxes, never a real number
        return ""
    if prefix not in ("C", "SC"):                    # junk letters, e.g. "GC" -> "C"
        if prefix.endswith("SC"):
            prefix = "SC"
        elif prefix.endswith("C"):
            prefix = "C"
    return f"{prefix}{digits}" + (f"-{suffix}" if suffix else "")


def _parse(text: str) -> str:
    """Return the invoice number found in text, exactly as printed (OCR look-alike fixes only)."""
    for m in LABEL_RE.finditer(text):
        val = m.group("val").upper().replace("$", "S").replace("\u20ac", "C")
        found = _norm_value(val)
        if found:
            return found
    return ""


LOOSE_RE = re.compile(r"(?<![A-Z0-9])(S?C)\s?([0-9OZIL]{6})(?:\s?[-\u2013\u2014~]\s?(\d{1,2}))?(?![0-9])")


def _parse_loose(text: str) -> str:
    """Fallback when the 'INVOICE NO' label itself was misread: find C######(-#) anywhere."""
    t = text.upper().replace("$", "S").replace("\u20ac", "C")
    for m in LOOSE_RE.finditer(t):
        if m.group(2).translate(DIGIT_FIX) == "000000":
            continue
        return m.group(1) + m.group(2).translate(DIGIT_FIX) + (f"-{m.group(3)}" if m.group(3) else "")
    return ""


def _pix_to_image(page, dpi: int, clip=None) -> Image.Image:
    """Render (part of) a PyMuPDF page to a grey PIL image without a PNG round-trip."""
    import fitz  # PyMuPDF

    with _FITZ_LOCK:
        return _pix_to_image_locked(page, dpi, clip)


def _pix_to_image_locked(page, dpi, clip):
    import fitz

    try:                                                    # grey is ~3x less data to render and copy
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY, clip=clip)
    except Exception:
        pix = page.get_pixmap(dpi=dpi, clip=clip)
    mode = {1: "L", 3: "RGB", 4: "RGBA"}.get(pix.n)
    try:
        if not mode:
            raise ValueError(pix.n)
        return Image.frombytes(mode, (pix.width, pix.height), pix.samples).convert("L")
    except Exception:
        return Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")


class PageView:
    """One PDF page, rendered lazily.
    clip() renders ONLY the part asked for (a few % of the page -> very fast); full() renders the whole
    page once, and only when the careful path really needs it."""

    def __init__(self, no: int, embedded: str = "", full: Image.Image | None = None, fitz_page=None):
        self.no, self.embedded = no, embedded
        self._full, self._page = full, fitz_page
        if full is not None:
            self.size = full.size
        else:
            with _FITZ_LOCK:
                r = fitz_page.rect
            self.size = (int(r.width * FULL_DPI / 72), int(r.height * FULL_DPI / 72))

    def full(self) -> Image.Image:
        if self._full is None:
            self._full = _pix_to_image(self._page, FULL_DPI)
        return self._full

    def clip(self, rect, dpi: int) -> Image.Image:
        """rect = (left, top, right, bottom) as fractions of the page -> grey image at `dpi`."""
        l, t, r, b = [min(max(v, 0.0), 1.0) for v in rect]
        if self._full is None and not getattr(self._page, "rotation", 0):
            import fitz
            with _FITZ_LOCK:
                pr = self._page.rect
                area = fitz.Rect(pr.x0 + l * pr.width, pr.y0 + t * pr.height,
                                 pr.x0 + max(r, l + 0.001) * pr.width, pr.y0 + max(b, t + 0.001) * pr.height)
            return _pix_to_image(self._page, dpi, area)
        full = self.full()                                  # stub renderer / rotated page: crop the full image
        W, H = full.size
        x0, y0 = int(l * W), int(t * H)
        im = full.crop((x0, y0, max(int(r * W), x0 + 1), max(int(b * H), y0 + 1))).convert("L")
        if dpi != FULL_DPI:
            k = dpi / FULL_DPI
            im = im.resize((max(int(im.width * k), 1), max(int(im.height * k), 1)), Image.LANCZOS)
        return im


def render_pages(pdf_bytes: bytes, dpi: int = FULL_DPI):
    """Yield one lazy PageView per page (nothing is rendered until it is asked for)."""
    import fitz  # PyMuPDF

    with _FITZ_LOCK:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        count = len(doc)
    for i in range(count):
        with _FITZ_LOCK:
            page = doc[i]
            text = page.get_text()
        yield PageView(i + 1, text, fitz_page=page)


def _as_view(item) -> PageView:
    """Accept a PageView or the older (page_no, PIL image, embedded_text) tuple (used by tests)."""
    if isinstance(item, PageView):
        return item
    no, img, text = item
    return PageView(no, text, full=img)


def _ocr_lines(img: Image.Image, psm: int):
    """OCR a page; return (text, word-data) so the INVOICE NO line can be located."""
    d = pytesseract.image_to_data(img, config=f"--psm {psm}", output_type=pytesseract.Output.DICT)
    lines: dict = {}
    for i, w in enumerate(d["text"]):
        if w.strip():
            lines.setdefault((d["block_num"][i], d["par_num"][i], d["line_num"][i]), []).append(w)
    return "\n".join(" ".join(v) for v in lines.values()), d


def _label_geom(d):
    """(x, y, height) of the 'INVOICE NO' label in OCR word data, or None.
    1st choice: the label words themselves. 2nd choice (label garbled, e.g. 'INVOL NC sC 260404'): the line that
    starts with INV... and holds a C/SC + 6-digit number."""
    t = d["text"]
    for i, w in enumerate(t):
        if re.match(r"INV\w{0,3}CE", w.strip(), re.I) and i + 1 < len(t) and t[i + 1].strip().upper().startswith("N"):
            return d["left"][i], d["top"][i], d["height"][i]
    lines: dict = {}
    for i, w in enumerate(t):
        if w.strip():
            lines.setdefault((d["block_num"][i], d["par_num"][i], d["line_num"][i]), []).append(i)
    cands = []
    for idx in lines.values():
        first = t[idx[0]].strip().upper()
        if not re.match(r"^[I1L|]?N?V\w{0,6}$", first) or "INV" not in first[:4]:
            continue
        text = " ".join(t[i] for i in idx)
        has_number = bool(STRICT_RE.match(_parse(text) or _parse_loose(text)))
        # the word right after INVOICE must be the 'NO' word ('AS PER INVOICE CUSTOMER NO. 659019' is not the label)
        no_word = len(idx) > 1 and bool(_NO_WORD_RE.match(t[idx[1]].strip()))
        if has_number or no_word:
            cands.append((not has_number, idx[0]))          # lines that really hold a number first
    if cands:
        k = min(cands)[1]
        return d["left"][k], d["top"][k], d["height"][k]
    return None


def _label_box(img: Image.Image, d, scale: float = 1.0, offset=(0, 0), full=None):
    """Box around the 'INVOICE NO: ...' line in full-page pixels, or None if the label was not located.
    d comes from OCR of img; scale/offset map it back to the full page (`full` = full-page size)."""
    g = _label_geom(d)
    if not g:
        return None
    full_w = (full or img.size)[0]
    x, y, h = g[0] / scale + offset[0], g[1] / scale + offset[1], g[2] / scale
    # margins scale with the text height; a tall bottom margin lets the next line ('INVOICE DATE') leak into
    # the single-line read and blank it out
    return (int(max(x - 12, 0)), int(max(y - 0.7 * h, 0)), int(min(x + full_w * 0.45, full_w)), int(y + h + 0.4 * h))


_WL = "--psm 7 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789:.-"
_PLAIN = "--psm 7"


def _read_box(img: Image.Image, box, binarize: bool = True, stop_votes: int = 0, quick: bool = False,
              loose: bool = False) -> list[str]:
    """Read one small box (the INVOICE NO line) several ways. Whitelist read first (the most reliable).
    Full: 3x, 3x black/white, 4x, each with/without whitelist. quick=True (fast path): 3x both ways + 4x
    whitelist only = at most 3 reads. With stop_votes=N the reading stops as soon as N reads agree on a
    valid invoice number. Variants are built lazily, so a stopped read never pays for the unused ones."""
    out = []
    base = img.crop(box).convert("L")
    if loose:                                               # bare number: white margin so psm 7 sees a clean line
        base = ImageOps.expand(base, border=max(int(base.height * 0.4), 6), fill=255)
    for scale, bw in ((3, False), (3, True), (4, False)):
        if bw and (quick or not binarize):
            continue
        crop = ImageOps.autocontrast(base.resize((base.width * scale, base.height * scale), Image.LANCZOS))
        if bw:                                              # hard black/white version
            crop = crop.point(lambda p: 255 if p > 150 else 0)
        for cfg in ((_WL,) if (quick and scale == 4) else (_WL, _PLAIN)):
            txt = pytesseract.image_to_string(crop, config=cfg)
            out.append(_parse(txt) or (_parse_loose(txt) if loose else ""))
            if stop_votes:
                top = Counter(r for r in out if STRICT_RE.match(r)).most_common(2)
                if top and top[0][1] >= stop_votes and (len(top) == 1 or top[1][1] < 2):
                    return out
    return out


def _crop_reads(img: Image.Image, d) -> list[str]:
    box = _label_box(img, d)
    return _read_box(img, box) if box else []


def _token_reads(img: Image.Image, box, quick: bool = False) -> list[str]:
    """Read ONLY the number, not the 'INVOICE NO:' label or its colon.
    A smudged ':' or the label's last letter is a common source of a phantom leading 'S' (C265539 -> SC265539),
    so the number is cut out on its own (tight crop + a slightly wider one that still catches a faint real 'S')
    and read with a whitelist of S, C, digits and '-'. These reads decide S/C and -1 conflicts."""
    base = img.crop(box).convert("L")
    big = ImageOps.autocontrast(base.resize((base.width * 3, base.height * 3), Image.LANCZOS))
    d = pytesseract.image_to_data(big, config="--psm 7", output_type=pytesseract.Output.DICT)
    idx = [i for i, w in enumerate(d["text"]) if len(re.findall(r"[0-9OZIL]", w.upper())) >= 5]
    if not idx:
        return []
    i = idx[-1]                                           # the number is the last word on the line
    h = max(d["height"][i], 12)
    x1 = min(d["left"][i] + d["width"][i] + int(h * 0.4), big.width)
    y0, y1 = max(d["top"][i] - int(h * 0.3), 0), min(d["top"][i] + h + int(h * 0.3), big.height)
    out = []
    # (crop padding, psm): tight crop + wide crop, each read two ways. The wide psm 8 read is the least
    # reliable one, so quick mode (fast path) keeps only the two dependable reads: tight/psm 8 and wide/psm 7.
    plan = ((0.25, 8), (0.9, 7)) if quick else ((0.25, 8), (0.25, 7), (0.9, 8), (0.9, 7))
    for pad, psm in plan:
        x0 = max(d["left"][i] - int(h * pad), 0)
        tok = ImageOps.expand(big.crop((x0, y0, x1, y1)), border=int(h * 0.5), fill=255)
        txt = pytesseract.image_to_string(
            tok, config=f"--psm {psm} -c tessedit_char_whitelist=SC0123456789-")
        out.append(_norm_value(txt.upper()))
    return out


def _digits(v: str) -> str:
    """Compare numbers ignoring the S/C prefix and the -1 suffix."""
    return re.sub(r"\D", "", v.split("-")[0])


def _clean_line(line: Image.Image) -> Image.Image:
    """Keep only the text row of a line crop: erase table rules, drop slivers of the rows above / below and
    add a white margin. A table border or half of 'INVOICE DATE' inside the crop is what blanks psm 7 / 8."""
    g = ImageOps.autocontrast(line.convert("L"))
    W, H = g.size

    def ink(im):
        return im.point(lambda p: 255 if p < 150 else 0)

    cols = ink(g).resize((W, 1), Image.BOX).tobytes()       # share of ink per column (0..255)
    for x, v in enumerate(cols):
        if v > 190:                                         # vertical rule: ink over >75% of the height
            g.paste(255, (max(x - 1, 0), 0, min(x + 2, W), H))
    rows = ink(g).resize((1, H), Image.BOX).tobytes()
    for y, v in enumerate(rows):
        if v > 140:                                         # horizontal rule: no text row is >55% ink
            g.paste(255, (0, max(y - 1, 0), W, min(y + 2, H)))
    rows = ink(g).resize((1, H), Image.BOX).tobytes()
    bands, start = [], None
    for y, v in enumerate(rows + b"\0"):
        if v > 2 and start is None:
            start = y
        elif v <= 2 and start is not None:
            bands.append((start, y))
            start = None
    if bands:
        y0, y1 = max(bands, key=lambda b: sum(rows[b[0]:b[1]]))
        g = g.crop((0, max(y0 - 3, 0), W, min(y1 + 3, H)))
    return ImageOps.expand(g, border=16, fill=255)


def _confirm(view: PageView, box, locator: str = "", loose: bool = False):
    """Render ONLY the INVOICE NO line at full resolution and read it. Accepts only when several crop reads
    agree, nothing competes, the number read on its own (no label/colon) backs the same spelling and, when
    a locator read exists, its digits agree. Returns (value, box, other_values, line_image) or None."""
    W, H = view.size
    line = view.clip((box[0] / W, box[1] / H, box[2] / W, box[3] / H), FULL_DPI)
    got = _verify(line, locator, loose) or _verify(_clean_line(line), locator, loose)
    return (got[0], box, got[1], line) if got else None


def _verify(line: Image.Image, locator: str, loose: bool):
    """The acceptance test for one line image. Returns (value, other_values) or None."""
    whole = (0, 0, line.width, line.height)
    reads = [r for r in _read_box(line, whole, binarize=False, stop_votes=3, quick=True, loose=loose) if r]
    strict = Counter(r for r in reads if STRICT_RE.match(r))
    if not strict:
        return None
    ranked = strict.most_common()
    best, votes = ranked[0]
    rivals = [v for v, c in ranked[1:] if c >= 2]
    # a valid-looking read of the same number that differs only by the S prefix or the -1 suffix means the
    # OCR is unsure about that part -> let the careful path decide (and flag it for review)
    clash = any(_core(v) == _core(best) and v != best for v, _ in ranked[1:])
    if votes < 3 or rivals or clash or (locator and _digits(locator) != _digits(best)):
        return None
    tok = Counter(r for r in _token_reads(line, whole, quick=True) if STRICT_RE.match(r))
    if tok.get(best, 0) < 1 or any(c >= tok[best] for v, c in tok.items() if v != best):
        return None
    return best, [v for v, _ in ranked[1:4]]


LOOSE_REGION = (0.68, 0.38, 1.0, 0.80)   # certificate forms (AANZ, Form E ...) print the number in the right-hand
LOOSE_DPI = 240                          # 'Invoice number(s)' column, with no 'INVOICE NO' label in front of it


def _find_number_box(view: PageView):
    """Locate a bare C######(-#) in the right-hand column. Returns (box_on_page, value) or None.
    Renders only that column (~30% x 40% of the page) at 240 dpi."""
    W, H = view.size
    k = LOOSE_DPI / FULL_DPI
    rx0, ry0 = int(W * LOOSE_REGION[0]), int(H * LOOSE_REGION[1])
    region = view.clip(LOOSE_REGION, LOOSE_DPI)
    for psm in (6, 11):                                     # 11 (sparse text) copes better with table rules
        d = pytesseract.image_to_data(region, config=f"--psm {psm}", output_type=pytesseract.Output.DICT)
        for i, w in enumerate(d["text"]):
            val = _parse_loose(w.strip())
            if val and STRICT_RE.match(val):
                x, y = d["left"][i] / k + rx0, d["top"][i] / k + ry0
                wd, ht = d["width"][i] / k, max(d["height"][i] / k, 10)
                # small left margin (table border stays out), right margin keeps a '-1' that was split off
                return (int(max(x - 0.35 * ht, 0)), int(max(y - 0.25 * ht, 0)),
                        int(min(x + wd + 1.0 * ht, W)), int(min(y + 1.1 * ht, H))), val
    return None


def _looks_numbered(view: PageView, box, loose: bool) -> bool:
    """One cheap read: is there a number at this remembered spot at all? Skips the full test on another layout."""
    W, H = view.size
    line = view.clip((box[0] / W, box[1] / H, box[2] / W, box[3] / H), FULL_DPI)
    big = _clean_line(line)
    big = big.resize((big.width * 3, big.height * 3), Image.LANCZOS)
    txt = pytesseract.image_to_string(big, config=_PLAIN)
    return bool(STRICT_RE.match(_parse(txt) or (_parse_loose(txt) if loose else "")))


def _remember(entry) -> None:
    """Put a position in front; drop older entries for (nearly) the same spot."""
    global _HINTS

    def same(a, b):
        return a[0] == b[0] and a[2] == b[2] and all(abs(x - y) < 0.02 for x, y in zip(a[1], b[1]))

    _HINTS = (entry, *[h for h in _HINTS if not same(h, entry)])[:_MAX_HINTS]


def _fast_read(view: PageView, use_hint: bool = True):
    """FAST PATH. Renders only small pieces of the page, never the whole page:
    1. remembered positions of the number (from earlier pages/files) -> read just that spot;
    2. 'INVOICE NO: ...' label: render the middle of the page at 180 dpi, locate the label, read that line at 300;
    3. certificate forms without that label: locate the number in the right-hand column, read it at 300.
    Returns (value, box_on_page, other_values, line_image) or None when it is not clear-cut."""
    W, H = view.size
    for entry in (_HINTS if use_hint else ()):
        page, rect, loose = entry
        if page != view.no:
            continue
        box = (int(rect[0] * W), int(rect[1] * H), int(rect[2] * W), int(rect[3] * H))
        if not _looks_numbered(view, box, loose):
            continue
        got = _confirm(view, box, loose=loose)
        if got:
            _remember(entry)
            return got

    def remember(got, loose):
        if use_hint:
            box = got[1]
            _remember((view.no, (box[0] / W, box[1] / H, box[2] / W, box[3] / H), loose))

    rx0, ry0 = int(W * REGION[0]), int(H * REGION[1])
    region = view.clip(REGION, LOC_DPI)
    text, d = _ocr_lines(region, 6)
    box = _label_box(region, d, scale=LOCATOR_SCALE, offset=(rx0, ry0), full=view.size)
    if box:
        locator = _parse(text) or _parse_loose(text)        # independent, lower-resolution read
        if locator:
            got = _confirm(view, box, locator)
            if got:
                remember(got, False)
                return got

    found = _find_number_box(view)                          # no label (certificate form): number column
    if found:
        got = _confirm(view, found[0], found[1], loose=True)
        if got:
            remember(got, True)
            return got
    return None


def _line_picture(img: Image.Image, d, box=None) -> bytes:
    """PNG of the invoice line (or the usual area of the page) so the user can eyeball it."""
    box = box or _label_box(img, d)
    if not box:                                             # certificate form: show the bare number instead
        for i, w in enumerate(d["text"]):
            if _parse_loose(w.strip()):
                x, y, wd, h = d["left"][i], d["top"][i], d["width"][i], d["height"][i]
                box = (max(x - h, 0), max(y - 2 * h, 0), min(x + wd + h, img.width), min(y + 3 * h, img.height))
                buf = io.BytesIO()
                img.crop(box).convert("L").save(buf, "PNG", optimize=True)
                return buf.getvalue()
    if box:
        box = (max(box[0] - 8, 0), box[1] + 6, int(box[0] + img.width * 0.40), box[3] - 8)
    else:                                                   # label not found: show where it normally is
        w, h = img.size
        box = (int(w * 0.15), int(h * 0.44), int(w * 0.62), int(h * 0.58))
    crop = img.crop(box).convert("L")
    crop = crop.resize((int(crop.width * 0.6), int(crop.height * 0.6)), Image.LANCZOS)
    buf = io.BytesIO()
    crop.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def _line_picture_from(line: Image.Image, page_w: int) -> bytes:
    """PNG of the invoice line from the small image the fast path already rendered (same crop as _line_picture)."""
    if line.width < page_w * 0.3:                           # bare number (certificate form): tight box, don't trim it
        crop = ImageOps.expand(line.convert("L"), border=10, fill=255)
    else:
        crop = line.crop((0, 6, min(line.width, int(page_w * 0.40)), max(line.height - 8, 7))).convert("L")
    crop = crop.resize((max(int(crop.width * 0.6), 1), max(int(crop.height * 0.6), 1)), Image.LANCZOS)
    buf = io.BytesIO()
    crop.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def _core(v: str) -> str:
    """SC265548, C265548 and C265548-1 share the same core."""
    return re.sub(r"^S(?=C)", "", v).split("-")[0]


def _score(reads):
    """reads: list of (value, source) with source = (variant_no, 'page' | 'crop' | 'token').
    Returns (ranked, has_strict, conflict, alts).
    Numbers that differ only by the S prefix or the -1 suffix are a family. The family is NOT merged
    into the longer spelling any more (that always favoured a phantom 'S' / '-1'); the winner is the
    spelling the number-only reads back, then the one with most independent sources. The family is
    flagged as a conflict unless the number-only reads were unanimous."""
    by: dict = {}
    for val, src in reads:
        if val:
            by.setdefault(val, []).append(src)
    strict = {v: x for v, x in by.items() if STRICT_RE.match(v)}
    pool = dict(strict or by)

    def tok(v):
        return sum(1 for s in by[v] if s[1] == "token")

    def key(v):
        return (tok(v), len(set(by[v])), len(by[v]))

    families: dict = {}
    for v in pool:
        families.setdefault(_core(v), []).append(v)
    conflict, alts = False, []
    for members in families.values():
        if len(members) < 2:
            continue
        members.sort(key=key, reverse=True)
        rivals = members[1:]
        alts += rivals
        if not (tok(members[0]) >= 2 and all(tok(r) == 0 for r in rivals)):
            conflict = True
        for r in rivals:
            pool.pop(r)
    ranked = sorted(((v, by[v]) for v in pool),
                    key=lambda kv: (len(set(kv[1])), tok(kv[0]), len(kv[1])), reverse=True)
    return ranked, bool(strict), conflict, alts


def _rescue(img: Image.Image) -> list[str]:
    """Last resort when the label could not be found at all: read the middle of the page as loose text
    (sparse-text modes) at 2x/3x, grey and black/white, and pick out any C/SC + 6 digits. Always 'review'."""
    W, H = img.size
    reg = img.crop((int(W * 0.05), int(H * 0.25), int(W * 0.80), int(H * 0.92))).convert("L")
    out: list[str] = []
    for scale, bw in ((2, False), (2, True), (3, False)):
        im = ImageOps.autocontrast(reg.resize((reg.width * scale, reg.height * scale), Image.LANCZOS))
        if bw:
            im = im.point(lambda p: 255 if p > 150 else 0)
        for psm in (11, 12):
            text = pytesseract.image_to_string(im, config=f"--psm {psm}")
            out.append(_parse(text) or _parse_loose(text))
        if len({r for r in out if STRICT_RE.match(r)}) == 1 and sum(1 for r in out if STRICT_RE.match(r)) >= 2:
            break                                           # two reads agree: no need to go on
    return out


_FORM_WORDS = ("INVOICE", "CERTIFICATE", "ORIGIN", "CAMBODIA", "TOTAL", "GOODS", "COUNTRY", "DECLARATION",
               "QUANTITY", "EXPORTER", "CARTONS", "PHNOM")


def _word_hits(img: Image.Image) -> int:
    text = pytesseract.image_to_string(img, config="--psm 3").upper()
    return sum(w in text for w in _FORM_WORDS)


def _turn(img: Image.Image) -> int:
    """Degrees (0 / 90 / 180 / 270) needed to make the page upright. An upright page costs one small OCR."""
    small = img.resize((img.width // 3, img.height // 3), Image.LANCZOS)     # ~100 dpi
    best, hits = 0, _word_hits(small)
    if hits >= 3:
        return 0
    for angle in (180, 90, 270):
        n = _word_hits(small.rotate(angle, expand=True))
        if n >= 3 and n > hits:
            best, hits = angle, n
    return best


def _skew_angle(img: Image.Image) -> float:
    """Tilt correction in degrees: the angle at which text rows give the sharpest row profile."""
    small = img.resize((600, max(int(img.height * 600 / img.width), 1)), Image.BOX)
    mask = small.point(lambda p: 255 if p < 150 else 0)

    def sharpness(a):
        rows = mask.rotate(a, resample=Image.BILINEAR).resize((1, mask.height), Image.BOX).tobytes()
        return sum((x - y) ** 2 for x, y in zip(rows, rows[1:]))

    return max((i * 0.25 for i in range(-20, 21)), key=sharpness)


# contrast levels (black point, white point) that push a printed watermark towards white and keep the text
_WATERMARK_LEVELS = ((80, 140), (70, 130), (60, 130))


def _has_watermark(img: Image.Image) -> bool:
    """A printed emblem leaves a large mid-grey share in the middle of the goods box (plain forms: under 20%)."""
    W, H = img.size
    hist = img.crop((int(W * 0.20), int(H * 0.45), int(W * 0.55), int(H * 0.65))).convert("L").histogram()
    return sum(hist[90:190]) > 0.30 * sum(hist)


def _read_watermarked(page_no: int, img: Image.Image):
    """For text printed over a watermark (e.g. the Ministry of Commerce emblem): read contrast-stretched copies,
    each with the full fast-path test. 'ok' needs two copies to agree and none to differ, otherwise 'review'.
    The check picture comes from the ORIGINAL page, so a faint '-1' lost by the cleanup is still visible."""
    found = []                                              # (value, box)
    for lo, hi in _WATERMARK_LEVELS:
        clean = img.point(lambda p: 0 if p <= lo else 255 if p >= hi else (p - lo) * 255 // (hi - lo))
        got = _fast_read(PageView(page_no, "", full=clean), use_hint=False)
        if got:
            found.append((got[0], got[1]))
            if len(found) == 2 and found[0][0] == found[1][0]:
                break
    if not found:
        return None
    values = [v for v, _ in found]
    best = Counter(values).most_common(1)[0][0]
    box = next(b for v, b in found if v == best)
    status = "ok" if len(values) >= 2 and set(values) == {best} else "review"
    picture = _line_picture_from(img.crop(box).convert("L"), img.width)
    return Result(best, status, "watermark", page_no, " | ".join(sorted(set(values) - {best})), picture)


def _extract_view(view: PageView):
    """Read ONE page. Returns a Result, or None when nothing at all could be read."""
    page_no = view.no
    reads, method = [], "ocr"
    found = _parse(view.embedded or "")
    if found:
        return Result(found, "ok" if STRICT_RE.match(found) else "review", "text", page_no)

    fast = _fast_read(view)                             # most pages finish here; only small crops rendered
    if fast:
        val, _fbox, others, line = fast
        return Result(val, "ok", "fast", page_no, " | ".join(others), _line_picture_from(line, view.size[0]))

    img = view.full()                                   # careful path: now the whole page is needed
    # upside-down / sideways / tilted scans: straighten a copy first, then try the fast path again
    turn = _turn(img)
    if turn:
        img = img.rotate(turn, expand=True)
    tilt = _skew_angle(img)
    if abs(tilt) < 0.75:
        tilt = 0.0
    else:
        img = img.rotate(tilt, resample=Image.BICUBIC, fillcolor=255)
    if turn or tilt:
        fast = _fast_read(PageView(page_no, "", full=img), use_hint=False)
        if fast:
            val, _fbox, others, line = fast
            return Result(val, "ok", "fast", page_no, " | ".join(others), _line_picture_from(line, img.width))
    marked = _read_watermarked(page_no, img) if _has_watermark(img) else None
    if marked:
        return marked
    # Scans differ in quality: try the page as rendered, then enlarged / sharpened copies.
    # Two reads only count as agreeing when they come from independent sources
    # (a different image variant, or page-level vs. cropped-line reading).
    w, h = img.size
    variants = [
        img,
        ImageOps.autocontrast(img.convert("L").resize((int(w * 1.5), int(h * 1.5)), Image.LANCZOS)),
        ImageOps.autocontrast(img.convert("L").resize((w * 2, h * 2), Image.LANCZOS)),
        # last resort: hard black/white at 2x (different look-alike mistakes than the grey versions)
        ImageOps.autocontrast(img.convert("L").resize((w * 2, h * 2), Image.LANCZOS)).point(lambda p: 255 if p > 140 else 0),
    ]
    first_data = None
    memo: dict = {}                                     # psm 6 and psm 4 often give the same line box: read it once
    for vi, v in enumerate(variants):
        for psm in (6, 4):
            text, d = _ocr_lines(v, psm)
            if vi == 0 and psm == 6:
                first_data = d
            reads.append((_parse(text) or _parse_loose(text), (vi, "page")))
            box = _label_box(v, d)
            if box:
                if (vi, box) not in memo:
                    memo[(vi, box)] = (_read_box(v, box), _token_reads(v, box))
                crop_reads, tok_reads = memo[(vi, box)]
                reads += [(c, (vi, "crop")) for c in crop_reads]
                reads += [(c, (vi, "token")) for c in tok_reads]
        ranked, has_strict, _, _ = _score(reads)
        if ranked and has_strict and len(set(ranked[0][1])) >= 2 and \
                (len(ranked) == 1 or len(set(ranked[1][1])) < len(set(ranked[0][1]))):
            break                                       # confirmed by 2 independent sources
    ranked, has_strict, conflict, alts = _score(reads)
    rescued = False
    if not ranked:                                      # nothing at all: try loose-text reading before giving up
        reads += [(v, (9, "rescue")) for v in _rescue(img) if v]
        ranked, has_strict, conflict, alts = _score(reads)
        rescued = bool(ranked)
    if not ranked:
        return None
    best, srcs = ranked[0]
    n = len(set(srcs))
    unique = len(ranked) == 1 or len(set(ranked[1][1])) < n
    others = alts + [v for v, _ in ranked[1:4] if v not in alts]
    if not STRICT_RE.match(best):                           # junk such as 'PEG266585': never use it as a file name
        return Result("", "not found", "ocr", page_no, " | ".join([best] + others),
                      _line_picture(img, first_data or {"text": []}))
    return Result(best, "ok" if (has_strict and n >= 2 and unique and not conflict and not rescued) else "review",
                  "rescue" if rescued else method, page_no,
                  " | ".join(others), _line_picture(img, first_data or {"text": []}))


def extract_invoice_no(pdf_bytes: bytes, render=render_pages) -> Result:
    for item in render(pdf_bytes):
        res = _extract_view(_as_view(item))
        if res is not None:
            return res
    return Result()


def safe_name(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("._")


def unique_names(names: list[str]) -> list[str]:
    """SC260398.pdf, SC260398_2.pdf ... when the same invoice appears in several files."""
    seen: dict[str, int] = {}
    out = []
    for n in names:
        seen[n] = seen.get(n, 0) + 1
        out.append(f"{n}.pdf" if seen[n] == 1 else f"{n}_{seen[n]}.pdf")
    return out


# ---------------------------------------------------------------------------------------------
# Combined PDFs: cut one PDF into one file per invoice number
# ---------------------------------------------------------------------------------------------
@dataclass
class Part:
    """One output document cut out of a combined PDF."""
    pages: list          # 1-based page numbers in the source file
    result: Result       # invoice no / status / picture for this document
    pdf: bytes = b""     # the split PDF itself


def split_pdf(pdf_bytes: bytes, workers: int | None = None, progress=None) -> list:
    """Read every page on its own and cut the PDF into one file per invoice number.
    Consecutive pages with the SAME invoice no stay together; a page whose number
    could not be read becomes its own part (status 'not found').

    Speed:
    - pages with embedded text are read instantly, without rendering or OCR;
    - scanned pages are OCR'd in parallel (`workers` threads, each with its own PDF handle because
      PyMuPDF documents must not be shared between threads);
    - the first scanned page is read alone so its INVOICE NO position is remembered (_HINT) and the
      other pages of the same scanner skip the page-wide label search.
    progress(done, total) is called after every page (optional)."""
    import fitz  # PyMuPDF
    from concurrent.futures import ThreadPoolExecutor

    with _FITZ_LOCK:
        src = fitz.open(stream=pdf_bytes, filetype="pdf")
        texts = [page.get_text() or "" for page in src]
        src.close()
    n = len(texts)
    per_page: list = [None] * n
    todo = []
    for i in range(n):
        found = _parse(texts[i])
        if found:
            per_page[i] = Result(found, "ok" if STRICT_RE.match(found) else "review", "text", i + 1)
        else:
            todo.append(i)
    done = n - len(todo)
    if progress:
        progress(done, n)

    failed: set = set()

    def read(i: int) -> Result:
        doc = None
        try:
            with _FITZ_LOCK:
                doc = fitz.open(stream=pdf_bytes, filetype="pdf")
                view = PageView(1, "", fitz_page=doc[i])
            res = _extract_view(view) or Result()
            failed.discard(i)
        except Exception as ex:                             # never hide it: shown in 'Other reads', page is retried
            res = Result(options=f"error: {type(ex).__name__}: {ex}"[:200])
            failed.add(i)
        finally:
            if doc is not None:
                with _FITZ_LOCK:
                    doc.close()
        res.page = i + 1
        return res

    if todo:
        per_page[todo[0]] = read(todo[0])                   # seeds _HINT for the remaining pages
        done += 1
        if progress:
            progress(done, n)
        rest = todo[1:]
        if rest:
            w = max(1, min(workers or os.cpu_count() or 1, 3, len(rest)))
            with ThreadPoolExecutor(max_workers=w) as pool:
                for i, res in zip(rest, pool.map(read, rest)):
                    per_page[i] = res
                    done += 1
                    if progress:
                        progress(done, n)
        for i in sorted(failed):                            # parallel read failed (memory / threads): redo one at a time
            per_page[i] = read(i)

    groups = []                                             # [[page_numbers], Result]
    for res in per_page:
        if groups and res.invoice_no and groups[-1][1].invoice_no == res.invoice_no:
            groups[-1][0].append(res.page)
        else:
            groups.append([[res.page], res])

    with _FITZ_LOCK:
        src = fitz.open(stream=pdf_bytes, filetype="pdf")
        parts = []
        for pages, res in groups:
            out = fitz.open()
            for p in pages:
                out.insert_pdf(src, from_page=p - 1, to_page=p - 1)
            parts.append(Part(pages, res, out.tobytes(garbage=3, deflate=True)))
    return parts
