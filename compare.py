"""Document comparison: read the text of reference and compared files (PDF, DOCX,
TXT, images; scans and photos through the Windows OCR engine), diff them word by
word and sort the differences into real changes and minor ones (OCR misreads,
punctuation, list numbering)."""

import asyncio
import contextlib
import difflib
import os
import re
import unicodedata

import pymupdf as fitz
from PIL import Image, ImageOps

PDF_EXT = {".pdf"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
DOC_EXT = {".docx", ".txt"}
COMPARE_EXT = PDF_EXT | IMG_EXT | DOC_EXT

OCR_DPI = 300          # PDF pages without a text layer are rendered at this resolution
MIN_PAGE_TEXT = 25     # fewer characters than this on a PDF page -> treat it as a scan
CONTEXT = 7            # words of context around each difference


class CompareError(Exception):
    pass


# ------------------------------------------------------------------ OCR

_engine = None


def _ocr_engine():
    """Windows OCR, Polish when installed, otherwise the user's own languages."""
    global _engine
    if _engine is None:
        try:
            from winrt.windows.globalization import Language
            from winrt.windows.media.ocr import OcrEngine
        except Exception as e:  # noqa: BLE001
            raise CompareError("OCR") from e
        tags = [lang.language_tag for lang in OcrEngine.available_recognizer_languages]
        pl = next((t for t in tags if t.lower().startswith("pl")), None)
        eng = (OcrEngine.try_create_from_language(Language(pl)) if pl
               else OcrEngine.try_create_from_user_profile_languages())
        if eng is None:
            raise CompareError("OCR")
        _engine = eng
    return _engine


def ocr_language():
    """Language tag the OCR engine reads in (e.g. 'pl'), or None if OCR is unavailable."""
    try:
        return _ocr_engine().recognizer_language.language_tag
    except Exception:  # noqa: BLE001
        return None


def ocr_image(img):
    """Text of a PIL image, one OCR line per text line."""
    from winrt.windows.graphics.imaging import (BitmapAlphaMode, BitmapPixelFormat,
                                                SoftwareBitmap)
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.storage.streams import DataWriter

    eng = _ocr_engine()
    img = img.convert("RGBA")
    limit = OcrEngine.max_image_dimension
    if max(img.size) > limit:
        img.thumbnail((limit, limit), Image.Resampling.LANCZOS)
    elif max(img.size) < 1600:  # small pictures read better enlarged
        k = 1600 / max(img.size)
        img = img.resize((round(img.width * k), round(img.height * k)),
                         Image.Resampling.LANCZOS)
    w = DataWriter()
    w.write_bytes(img.tobytes())
    bmp = SoftwareBitmap.create_copy_from_buffer(
        w.detach_buffer(), BitmapPixelFormat.RGBA8, img.width, img.height,
        BitmapAlphaMode.PREMULTIPLIED)

    async def run():
        return await eng.recognize_async(bmp)

    res = asyncio.run(run())
    return "\n".join(line.text for line in res.lines)


# ------------------------------------------------------------------ reading

def _docx_text(path):
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(path)
    out = []

    def walk(parent):
        for child in parent.iter_inner_content():
            if isinstance(child, Paragraph):
                out.append(child.text)
            elif isinstance(child, Table):
                for row in child.rows:
                    seen = set()
                    for cell in row.cells:
                        if id(cell._tc) in seen:  # merged cells repeat
                            continue
                        seen.add(id(cell._tc))
                        walk(cell)
    walk(doc)
    return "\n".join(out)


def _txt_text(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1250"):
        with contextlib.suppress(UnicodeDecodeError):
            return raw.decode(enc)
    return raw.decode("latin-1")


def _image_frames(path):
    with Image.open(path) as im:
        n = getattr(im, "n_frames", 1) if im.format == "TIFF" else 1
        frames = []
        for f in range(n):
            im.seek(f)
            frames.append(ImageOps.exif_transpose(im.copy()).convert("RGB"))
        return frames


def read_pages(path, lock=None, progress=None):
    """[(page number or None, text, read_by_ocr)] for one file."""
    lock = lock or contextlib.nullcontext()
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return [(None, _docx_text(path), False)]
    if ext == ".txt":
        return [(None, _txt_text(path), False)]
    if ext in IMG_EXT:
        frames = _image_frames(path)
        pages = []
        for i, fr in enumerate(frames):
            if progress:
                progress(i + 1, len(frames), True)
            pages.append((i + 1 if len(frames) > 1 else None, ocr_image(fr), True))
        return pages
    if ext in PDF_EXT:
        pages = []
        with lock:
            doc = fitz.open(path)
            try:
                if doc.needs_pass:
                    raise CompareError("password")
                n = doc.page_count
                raw = []
                for i in range(n):
                    page = doc[i]
                    text = page.get_text()
                    if len(text.strip()) >= MIN_PAGE_TEXT:
                        raw.append((text, None))
                    else:
                        z = OCR_DPI / 72
                        pix = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False,
                                              colorspace=fitz.csGRAY)
                        raw.append((None, Image.frombytes("L", (pix.width, pix.height),
                                                          pix.samples)))
            finally:
                doc.close()
        for i, (text, img) in enumerate(raw):  # OCR outside the PyMuPDF lock
            if progress:
                progress(i + 1, n, img is not None)
            if img is not None:
                pages.append((i + 1, ocr_image(img), True))
            else:
                pages.append((i + 1, text, False))
        return pages
    raise CompareError("type")


# ------------------------------------------------------------------ tokens

class Tok:
    __slots__ = ("text", "key", "loose", "space", "line_start", "file", "page", "ocr")

    def __init__(self, text, space, line_start, file, page, ocr):
        self.text, self.space, self.line_start = text, space, line_start
        self.file, self.page, self.ocr = file, page, ocr
        self.key = _key(text)
        self.loose = _loose(self.key)


_PUNCT_MAP = str.maketrans({"„": '"', "”": '"', "“": '"', "«": '"', "»": '"', "‘": "'",
                            "’": "'", "`": "'", "–": "-", "—": "-", "‑": "-", "−": "-",
                            "…": "."})
# characters OCR engines mix up, folded together for the "same up to OCR" check
_OCR_MAP = str.maketrans({"i": "1", "l": "1", "|": "1", "!": "1", "o": "0", "§": "s",
                          "ı": "1"})
_TOKEN = re.compile(r"\w+(?:[.,:/-]\w+)*%?|[^\w\s]", re.UNICODE)
# list markers at the start of a line ("1.", "a)", "IV.", "•"): Word keeps automatic
# numbering out of the text, so they are left out on both sides
_LIST = re.compile(r"^\s*(?:\(?(?:\d{1,3}|[a-zA-Z]|[IVXivxl]{1,4})[.)]|[•·▪◦\-–])\s+")
_PAGE_NO = re.compile(r"^\s*(?:(?:strona|str\.|page)\s*)?\d{1,4}\s*(?:(?:/|z|of)\s*\d{1,4})?\s*$"
                      r"|^\s*-\s*\d{1,4}\s*-\s*$", re.IGNORECASE)


def _strip_accents(s):
    s = s.replace("ł", "l").replace("Ł", "L")
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def _key(text):
    if text in ("S", "$"):   # a lone "§" as OCR often reads it
        return "§"
    return _strip_accents(text.translate(_PUNCT_MAP)).lower()


def _loose(key):
    return key.translate(_OCR_MAP)


def _clean(text):
    text = text.replace("\r", "").replace("\u00ad", "").replace("\u00a0", " ")
    text = re.sub(r"(\w)-\n\s*(\w)", r"\1\2", text)   # words split at line ends
    return "\n".join(_LIST.sub("", line, count=1) for line in text.split("\n")
                     if not _PAGE_NO.match(line))


def tokenize(text, file, page, ocr):
    toks = []
    for line in _clean(text).split("\n"):
        first = True
        for m in _TOKEN.finditer(line):
            space = m.start() > 0 and line[m.start() - 1].isspace()
            toks.append(Tok(m.group(), space or first, first, file, page, ocr))
            first = False
    return toks


def _is_punct(t):
    return not any(c.isalnum() for c in t.text)


def _is_numbering(t):
    k = t.key
    return (_is_punct(t) or (k.isdigit() and len(k) <= 3) or k in ("§", "s")
            or (len(k) == 1 and k.isalpha())
            or re.fullmatch(r"[ivxlc]{1,5}", k) is not None)


# ------------------------------------------------------------------ diff

class Change:
    """One difference: kind is 'change' (real) or 'minor'; why explains minor ones."""

    def __init__(self, kind, why, a, a1, a2, b, b1, b2):
        self.kind, self.why = kind, why
        self.a, self.a1, self.a2 = a, a1, a2
        self.b, self.b1, self.b2 = b, b1, b2

    @property
    def removed(self):
        return self.a[self.a1:self.a2]

    @property
    def added(self):
        return self.b[self.b1:self.b2]

    def where(self):
        """(nearest '§ n' before it in the reference or None,
        (file index, page) on the reference side, (file index, page) on the compared side);
        a side with no text gives None."""
        par = None
        for i in range(min(self.a1, len(self.a) - 1), -1, -1):
            if self.a[i].key == "§" and i + 1 < len(self.a) and self.a[i + 1].key[:1].isdigit():
                par = "§ " + self.a[i + 1].text.rstrip(".")
                break

        def loc(toks, i):
            if not toks:
                return None
            t = toks[min(i, len(toks) - 1)]
            return t.file, t.page
        return par, loc(self.a, self.a1), loc(self.b, self.b1)


def _classify(ra, rb):
    """'change' or ('minor', reason) for a non-equal diff chunk."""
    ocr = any(t.ocr for t in ra) or any(t.ocr for t in rb)
    la = "".join(t.loose for t in ra)
    lb = "".join(t.loose for t in rb)
    if la == lb:
        return "minor", "ocr" if ocr else "format"
    if all(_is_punct(t) for t in ra + rb):
        return "minor", "punct"
    one_side = rb if not ra else ra if not rb else None
    if one_side is not None and all(_is_numbering(t) for t in one_side) \
            and one_side[0].line_start and len(one_side) <= 4:
        return "minor", "numbering"
    if ocr:
        digits_a = re.sub(r"\D", "", la.translate(str.maketrans("", "", "10")))
        digits_b = re.sub(r"\D", "", lb.translate(str.maketrans("", "", "10")))
        sim = difflib.SequenceMatcher(None, la, lb, autojunk=False).ratio()
        if digits_a == digits_b and sim >= 0.8:
            return "minor", "ocr"
        if one_side is not None and all(sum(c.isalnum() for c in t.text) <= 2
                                        and not any(c.isdigit() for c in t.text)
                                        for t in one_side):
            return "minor", "ocr"   # stray marks: signatures, stamps, specks
    return "change", None


def diff(a, b):
    """Changes between token lists a (reference) and b (compared) and the match ratio."""
    sm = difflib.SequenceMatcher(None, [t.key for t in a], [t.key for t in b],
                                 autojunk=False)
    changes, changed = [], 0
    for op, a1, a2, b1, b2 in sm.get_opcodes():
        if op == "equal":
            continue
        kind, why = _classify(a[a1:a2], b[b1:b2])
        if kind == "change":
            changed += max(a2 - a1, b2 - b1)
        changes.append(Change(kind, why, a, a1, a2, b, b1, b2))
    total = max(len(a), len(b), 1)
    ratio = max(0.0, 1 - changed / total) if (a or b) else 1.0
    return changes, ratio


def detok(toks):
    out = []
    for i, t in enumerate(toks):
        if i and t.space:
            out.append(" ")
        out.append(t.text)
    return "".join(out)


class Result:
    def __init__(self, a, b, names_a, names_b, ocr_pages):
        self.a, self.b, self.names_a, self.names_b = a, b, names_a, names_b
        self.ocr_pages = ocr_pages
        self.changes, self.ratio = diff(a, b)

    @property
    def real(self):
        return [c for c in self.changes if c.kind == "change"]

    @property
    def minor(self):
        return [c for c in self.changes if c.kind == "minor"]


def compare(ref_paths, cmp_paths, lock=None, progress=None):
    """Read both sides (files of a side are joined in order) and diff them.

    progress(side, file_index, file_count, path, page, pages, ocr) is called while reading.
    """
    sides, ocr_pages = [], 0
    for side, paths in (("ref", ref_paths), ("cmp", cmp_paths)):
        toks = []
        for fi, p in enumerate(paths):
            def cb(page, pages, ocr, side=side, fi=fi, p=p):
                if progress:
                    progress(side, fi, len(paths), p, page, pages, ocr)
            try:
                pages = read_pages(p, lock, cb)
            except CompareError:
                raise
            except Exception as e:  # noqa: BLE001
                raise CompareError(f"{os.path.basename(p)}: {e}") from e
            for page, text, ocr in pages:
                ocr_pages += ocr
                toks += tokenize(text, fi, page, ocr)
        sides.append(toks)
    names = [[os.path.basename(p) for p in ps] for ps in (ref_paths, cmp_paths)]
    return Result(sides[0], sides[1], names[0], names[1], ocr_pages)
