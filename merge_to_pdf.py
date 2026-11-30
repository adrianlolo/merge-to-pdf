"""Merge to PDF — drop PDF and image files, save them as a single A4 PDF."""

import ctypes
import io
import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

import pymupdf as fitz
from PIL import Image, ImageDraw, ImageOps, ImageTk
from tkinterdnd2 import DND_FILES, TkinterDnD

import compare as diffeng

# A4 in PDF points
A4_W, A4_H = 595.276, 841.890
MARGIN = 0  # page margin in points (0 = content fitted to the page edges)
NUM_BAND = 22  # strip kept free at the bottom of each page for its number
NUM_SIZE = 9   # page number font size (pt)

# "Compress": images are kept at about 150 dpi on A4 (long x short side in pixels)
COMPRESS_LONG, COMPRESS_SHORT = 1754, 1240
COMPRESS_QUALITY = 75

PDF_EXT = {".pdf"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
DOC_EXT = diffeng.DOC_EXT   # text documents (comparison only)

# PyMuPDF is not thread-safe: every use goes through this lock
FITZ_LOCK = threading.Lock()

# Color scheme: "Night and sky blue" (taste-skill palette blue-black-cornflower)
C = {
    "bg": "#0a0d14",          # window
    "surface": "#131824",     # file list panel
    "row_hover": "#18203a",   # list row under the pointer
    "button": "#1a2030",      # secondary buttons
    "selected": "#16314a",    # selected list row, button hover
    "line": "#232b3b",
    "thumb": "#2a3448",       # scrollbar thumb
    "thumb_hover": "#3a4a66",
    "fg": "#e9edf3",
    "fg_muted": "#8891a1",
    "accent": "#5ab9fc",
    "accent_hover": "#8ccfff",
    "accent_press": "#3a9ee6",
    "on_accent": "#0a0d14",
    "alarm": "#ff6b6b",
    "warn": "#ffcc00",
    "ok": "#5fd38d",          # comparison: content matches
    "del_bg": "#2a1519",      # comparison: removed text (line / changed words)
    "del_word": "#7a2833",
    "add_bg": "#10291c",      # comparison: added text (line / changed words)
    "add_word": "#1f6b40",
    "minor_bg": "#1a2030",    # comparison: minor differences
}


# ------------------------------------------------------------- translations

STRINGS = {
    "en": {
        "hint": "Drag PDF files or images here\n(JPG, PNG, BMP, GIF, TIFF, WEBP)\n\n"
                "or click “Add files”",
        "add": "Add files",
        "remove": "Remove",
        "clear": "Clear",
        "save": "Save PDF",
        "compress": "Compress",
        "options": "OPTIONS",
        "numbers": "Page numbers",
        "num_from": "from",
        "tip_numbers": "Adds a page number at the bottom center of every page, "
                       "e.g. “3 / 12”. Page content is scaled down slightly "
                       "so the number never covers it.",
        "tip_start": "Number of the first page. Useful when this file continues "
                     "a larger document, e.g. 13 gives “13 / 24”.",
        "tip_compress": "Makes the file smaller: images are kept at about 150 dpi on A4 "
                        "(JPEG quality 75), including images inside added PDFs. "
                        "Good enough for printing and email.",
        "count": "Files: {n}",
        "skipped": "Skipped unsupported: {names}",
        "pick_title": "Select files",
        "pick_types": "PDF and images",
        "all_files": "All files",
        "add_first": "Add some files first.",
        "save_title": "Save as",
        "default_name": "merged.pdf",
        "no_overwrite": "Cannot overwrite one of the input files.",
        "processing": "Processing {i}/{total}: {name}",
        "finishing": "Compressing…",
        "save_error": "Save failed",
        "error_msg": "Could not create the PDF:\n\n{err}",
        "saved": "Saved: {name} ({size})",
        "open_q": "PDF saved. Open the file?",
        "password": "the file is password-protected",
        "unreadable": "Can't read this file",
        "loading": "…",
        "tab_merge": "Merge",
        "tab_compare": "Compare",
        "ref_title": "REFERENCE",
        "cmp_title": "TO COMPARE",
        "ref_hint": "Drop the original files here\n(PDF, DOCX, TXT, images)",
        "cmp_hint": "Drop the returned files here\n(scans and photos too)",
        "add_short": "Add",
        "compare": "Compare",
        "cmp_types": "PDF, Word, text and images",
        "need_both": "Add files to both columns first.",
        "side_ref": "reference",
        "side_cmp": "compared",
        "reading": "Reading {side} {i}/{n}: {name}",
        "reading_page": ", page {p}/{pages}",
        "cmp_error": "Comparison failed",
        "cmp_error_msg": "Could not compare the files:\n\n{err}",
        "no_ocr": "Text recognition (OCR) is not available on this computer, "
                  "so scans and photos can't be read.",
        "res_title": "Comparison result",
        "match": "match",
        "same": "Content matches",
        "summary": "Reference: {a} · Compared: {b}",
        "ocr_pages": " · OCR: {pages}",
        "show_minor": "Show minor differences ({n})",
        "no_diffs": "No differences found.",
        "copy": "Copy report",
        "copied": "Copied",
        "close": "Close",
        "page_short": "p. {p}",
        "why_ocr": "probably an OCR misread",
        "why_punct": "punctuation",
        "why_numbering": "numbering",
        "why_format": "formatting",
        "more_words": "… {n} more words …",
    },
    "pl": {
        "hint": "Przeciągnij tutaj pliki PDF lub obrazy\n(JPG, PNG, BMP, GIF, TIFF, WEBP)\n\n"
                "lub kliknij „Dodaj pliki”",
        "add": "Dodaj pliki",
        "remove": "Usuń",
        "clear": "Wyczyść",
        "save": "Zapisz PDF",
        "compress": "Kompresuj",
        "options": "OPCJE",
        "numbers": "Numeruj strony",
        "num_from": "od",
        "tip_numbers": "Dodaje numer strony na dole, na środku każdej strony, "
                       "np. „3 / 12”. Treść strony jest lekko pomniejszana, "
                       "żeby numer jej nie zasłaniał.",
        "tip_start": "Numer pierwszej strony. Przydaje się, gdy plik jest dalszą "
                     "częścią większego dokumentu, np. 13 da „13 / 24”.",
        "tip_compress": "Zmniejsza plik: obrazy są zapisywane w ok. 150 dpi na A4 "
                        "(JPEG, jakość 75), także obrazy w dodanych PDF-ach. "
                        "Wystarcza do druku i wysyłki mailem.",
        "count": "Plików: {n}",
        "skipped": "Pominięto nieobsługiwane: {names}",
        "pick_title": "Wybierz pliki",
        "pick_types": "PDF i obrazy",
        "all_files": "Wszystkie pliki",
        "add_first": "Najpierw dodaj pliki.",
        "save_title": "Zapisz jako",
        "default_name": "polaczone.pdf",
        "no_overwrite": "Nie można nadpisać jednego z plików wejściowych.",
        "processing": "Przetwarzanie {i}/{total}: {name}",
        "finishing": "Kompresowanie…",
        "save_error": "Błąd zapisu",
        "error_msg": "Nie udało się utworzyć PDF:\n\n{err}",
        "saved": "Zapisano: {name} ({size})",
        "open_q": "PDF zapisany. Otworzyć plik?",
        "password": "plik jest zabezpieczony hasłem",
        "unreadable": "Nie można odczytać pliku",
        "loading": "…",
        "tab_merge": "Łączenie",
        "tab_compare": "Porównanie",
        "ref_title": "WZORZEC",
        "cmp_title": "DO PORÓWNANIA",
        "ref_hint": "Wrzuć tu pliki wzorcowe\n(PDF, DOCX, TXT, obrazy)",
        "cmp_hint": "Wrzuć tu pliki do porównania\n(także skany i zdjęcia)",
        "add_short": "Dodaj",
        "compare": "Porównaj",
        "cmp_types": "PDF, Word, tekst i obrazy",
        "need_both": "Dodaj pliki do obu kolumn.",
        "side_ref": "wzorzec",
        "side_cmp": "porównywane",
        "reading": "Odczyt ({side}) {i}/{n}: {name}",
        "reading_page": ", str. {p}/{pages}",
        "cmp_error": "Porównanie nie powiodło się",
        "cmp_error_msg": "Nie udało się porównać plików:\n\n{err}",
        "no_ocr": "Rozpoznawanie tekstu (OCR) jest niedostępne na tym komputerze, "
                  "więc nie da się odczytać skanów i zdjęć.",
        "res_title": "Wynik porównania",
        "match": "zgodności",
        "same": "Treść zgodna",
        "summary": "Wzorzec: {a} · Porównywane: {b}",
        "ocr_pages": " · OCR: {pages}",
        "show_minor": "Pokaż drobne różnice ({n})",
        "no_diffs": "Nie znaleziono różnic.",
        "copy": "Kopiuj raport",
        "copied": "Skopiowano",
        "close": "Zamknij",
        "page_short": "str. {p}",
        "why_ocr": "prawdopodobnie błąd OCR",
        "why_punct": "interpunkcja",
        "why_numbering": "numeracja",
        "why_format": "formatowanie",
        "more_words": "… jeszcze {n} słów …",
    },
}


def _detect_lang():
    """Polish if the Windows UI language is Polish, English otherwise."""
    try:
        langid = ctypes.windll.kernel32.GetUserDefaultUILanguage()
        return "pl" if (langid & 0x3FF) == 0x15 else "en"
    except Exception:  # noqa: BLE001
        return "en"


LANG = os.environ.get("MERGETOPDF_LANG") or _detect_lang()
T = STRINGS.get(LANG, STRINGS["en"])


def pages_text(n):
    if LANG == "pl":
        if n == 1:
            return "1 strona"
        if n % 10 in (2, 3, 4) and n % 100 not in (12, 13, 14):
            return f"{n} strony"
        return f"{n} stron"
    return "1 page" if n == 1 else f"{n} pages"


def _plural(n, one, few, many):
    if n == 1:
        return one
    if n % 10 in (2, 3, 4) and n % 100 not in (12, 13, 14):
        return few
    return many


def words_text(n):
    if LANG == "pl":
        return f"{n} " + _plural(n, "słowo", "słowa", "słów")
    return "1 word" if n == 1 else f"{n} words"


def diffs_text(n):
    if LANG == "pl":
        return f"Znaleziono {n} " + _plural(n, "różnicę", "różnice", "różnic")
    return "1 difference found" if n == 1 else f"{n} differences found"


def size_text(nbytes):
    if nbytes < 1024 * 1024:
        s = f"{max(1, round(nbytes / 1024))} KB"
    else:
        s = f"{nbytes / (1024 * 1024):.1f} MB"
    return s.replace(".", ",") if LANG == "pl" else s


# ---------------------------------------------------------------- PDF logic

def _a4_rect_for(w, h):
    """A4 in the orientation that matches the content (portrait/landscape)."""
    return fitz.Rect(0, 0, A4_H, A4_W) if w > h else fitz.Rect(0, 0, A4_W, A4_H)


def _fit_rect(page_rect, w, h, bottom=0):
    """Rectangle with aspect ratio w:h, centered and fitted into the page
    (minus `bottom` points kept free at the bottom)."""
    box = fitz.Rect(page_rect.x0 + MARGIN, page_rect.y0 + MARGIN,
                    page_rect.x1 - MARGIN, page_rect.y1 - max(MARGIN, bottom))
    scale = min(box.width / w, box.height / h)
    nw, nh = w * scale, h * scale
    x0 = box.x0 + (box.width - nw) / 2
    y0 = box.y0 + (box.height - nh) / 2
    return fitz.Rect(x0, y0, x0 + nw, y0 + nh)


def _add_pdf(out, path, bottom=0):
    src = fitz.open(path)
    try:
        if src.needs_pass:
            raise ValueError(T["password"])
        for i in range(src.page_count):
            r = src[i].rect  # accounts for page rotation
            page_rect = _a4_rect_for(r.width, r.height)
            page = out.new_page(width=page_rect.width, height=page_rect.height)
            page.show_pdf_page(_fit_rect(page_rect, r.width, r.height, bottom), src, i)
    finally:
        src.close()


def _flatten(frame):
    """Any image mode -> RGB or L, transparency on white."""
    if frame.mode in ("RGBA", "LA", "P"):
        frame = frame.convert("RGBA")
        bg = Image.new("RGB", frame.size, (255, 255, 255))
        bg.paste(frame, mask=frame.split()[-1])
        return bg
    if frame.mode not in ("RGB", "L"):
        return frame.convert("RGB")
    return frame


def _image_frames(path):
    """Upright frames of an image file (every frame of a TIFF, the first otherwise)."""
    with Image.open(path) as im:
        n = getattr(im, "n_frames", 1) if im.format == "TIFF" else 1
        frames = []
        for f in range(n):
            im.seek(f)
            frames.append(_flatten(ImageOps.exif_transpose(im.copy())))
        return frames


def _add_image(out, path, compress=False, bottom=0):
    for frame in _image_frames(path):
        w, h = frame.size
        buf = io.BytesIO()
        if compress:
            limit = (COMPRESS_LONG, COMPRESS_SHORT) if w > h else (COMPRESS_SHORT, COMPRESS_LONG)
            frame.thumbnail(limit, Image.Resampling.LANCZOS)
            frame.save(buf, "JPEG", quality=COMPRESS_QUALITY, optimize=True)
        elif w * h > 1_000_000:
            # high-quality JPEG for large photos, lossless PNG for smaller graphics
            frame.save(buf, "JPEG", quality=92)
        else:
            frame.save(buf, "PNG")
        page_rect = _a4_rect_for(w, h)
        page = out.new_page(width=page_rect.width, height=page_rect.height)
        page.insert_image(_fit_rect(page_rect, w, h, bottom), stream=buf.getvalue())


def _number_pages(out, start=1):
    """'n / N' centered in the free strip at the bottom of every page,
    counting from `start` (N is the last page's number)."""
    last = start + out.page_count - 1
    for i, page in enumerate(out):
        text = f"{start + i} / {last}"
        tw = fitz.get_text_length(text, fontname="helv", fontsize=NUM_SIZE)
        r = page.rect
        y = r.y1 - (NUM_BAND - NUM_SIZE * 0.7) / 2  # baseline: digits centered in the strip
        page.insert_text(((r.width - tw) / 2, y), text, fontname="helv",
                         fontsize=NUM_SIZE, color=(0.35, 0.35, 0.35))


def merge(paths, output, progress=None, compress=False, numbers=None):
    """numbers: None = no page numbers, otherwise the first page's number."""
    with FITZ_LOCK:
        out = fitz.open()
        try:
            for idx, p in enumerate(paths):
                if progress:
                    progress(idx, len(paths), p)
                ext = os.path.splitext(p)[1].lower()
                bottom = NUM_BAND if numbers is not None else 0
                try:
                    if ext in PDF_EXT:
                        _add_pdf(out, p, bottom)
                    else:
                        _add_image(out, p, compress, bottom)
                except Exception as e:  # noqa: BLE001
                    raise RuntimeError(f"{os.path.basename(p)}: {e}") from e
            if numbers is not None:
                _number_pages(out, numbers)
            if compress:
                if progress:
                    progress(len(paths), len(paths), None)
                try:  # images inside the source PDFs: down to ~150 dpi
                    out.rewrite_images(dpi_threshold=200, dpi_target=150,
                                       quality=COMPRESS_QUALITY)
                except Exception:  # noqa: BLE001  (keep the uncompressed images)
                    pass
                try:
                    out.subset_fonts()
                except Exception:  # noqa: BLE001
                    pass
                out.save(output, garbage=4, deflate=True, deflate_images=True,
                         deflate_fonts=True, use_objstms=1)
            else:
                out.save(output, garbage=3, deflate=True)
        finally:
            out.close()


# ------------------------------------------------------------- thumbnails

THUMB_W, THUMB_H = 34, 48   # A4 portrait box in the list (landscape: swapped)
_THUMB_SS = 2               # rendered at 2x, then scaled down for smooth edges


def _doc_icon(w, h):
    """A page with grey text lines, for documents without a rendered preview."""
    img = Image.new("RGB", (w, h), (255, 255, 255))
    d = ImageDraw.Draw(img)
    m, step = w // 8, h // 16
    for i, k in enumerate((0.55, 1, 1, 0.8, 0, 1, 1, 0.9, 1, 0.6, 0, 1, 0.95, 0.7)):
        if k:
            y = m + i * step
            d.rectangle((m, y, m + (w - 2 * m) * k, y + step // 3), fill=(185, 190, 198))
    return img


def page_preview(path):
    """The first output page as it will look (A4, content fitted) and a meta line."""
    s = _THUMB_SS
    ext = os.path.splitext(path)[1].lower()
    if ext in DOC_EXT:
        content = _doc_icon(THUMB_W * s * 4, THUMB_H * s * 4)
        meta = f"{'DOCX' if ext == '.docx' else 'TXT'} · {size_text(os.path.getsize(path))}"
    elif ext in PDF_EXT:
        with FITZ_LOCK:
            doc = fitz.open(path)
            try:
                if doc.needs_pass:
                    raise ValueError(T["password"])
                n = doc.page_count
                r = doc[0].rect
                z = THUMB_H * s / max(r.width, r.height)
                pix = doc[0].get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                content = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            finally:
                doc.close()
        meta = f"PDF · {pages_text(n)}"
    else:
        with Image.open(path) as im:
            fmt = (im.format or os.path.splitext(path)[1][1:]).upper()
            n = getattr(im, "n_frames", 1) if im.format == "TIFF" else 1
            content = _flatten(ImageOps.exif_transpose(im))
        w, h = content.size
        meta = f"{fmt} · {w} × {h}" + (f" · {pages_text(n)}" if n > 1 else "")
        content.thumbnail((THUMB_H * s * 2, THUMB_H * s * 2), Image.Resampling.LANCZOS)

    cw, ch = content.size
    pw, ph = (THUMB_H, THUMB_W) if cw > ch else (THUMB_W, THUMB_H)
    page = Image.new("RGB", (pw * s, ph * s), (255, 255, 255))
    k = min(pw * s / cw, ph * s / ch)
    content = content.convert("RGB").resize((max(1, round(cw * k)), max(1, round(ch * k))),
                                            Image.Resampling.LANCZOS)
    page.paste(content, ((pw * s - content.width) // 2, (ph * s - content.height) // 2))
    return page.resize((pw, ph), Image.Resampling.LANCZOS), meta


class ThumbLoader:
    """Renders previews on a worker thread; Tk images are made on the main thread."""

    def __init__(self, widget, on_ready):
        self.widget, self.on_ready = widget, on_ready
        self.cache = {}          # path -> (PhotoImage | None, meta, ok)
        self._pending = set()
        self._jobs, self._done = queue.Queue(), queue.Queue()
        threading.Thread(target=self._work, daemon=True).start()
        self._poll()

    def get(self, path):
        if path in self.cache:
            return self.cache[path]
        if path not in self._pending:
            self._pending.add(path)
            self._jobs.put(path)
        return None

    def _work(self):
        while True:
            p = self._jobs.get()
            try:
                img, meta = page_preview(p)
                self._done.put((p, img, meta, True))
            except Exception:  # noqa: BLE001
                self._done.put((p, None, T["unreadable"], False))

    def _poll(self):
        changed = False
        while True:
            try:
                p, img, meta, ok = self._done.get_nowait()
            except queue.Empty:
                break
            self.cache[p] = (ImageTk.PhotoImage(img) if img else None, meta, ok)
            self._pending.discard(p)
            changed = True
        if changed:
            self.on_ready()
        self.widget.after(80, self._poll)


# ---------------------------------------------------------------------- GUI

APP_TITLE = "Merge to PDF"


def _colorref(hex_color):
    """'#rrggbb' -> Windows COLORREF (0x00bbggrr)."""
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (1, 3, 5))
    return r | (g << 8) | (b << 16)


def style_window_frame(root):
    """Paint the native title bar and border in the app colours (Windows 11).

    Keeps the real window (snap, taskbar, Alt+Tab, rounded corners from Windows 11)
    while making the frame blend into the window. Older Windows ignores the
    colour attributes and gets the dark title bar only.
    """
    try:
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        dwm = ctypes.windll.dwmapi.DwmSetWindowAttribute

        def set_attr(attr, value):
            v = ctypes.c_int(value)
            dwm(hwnd, attr, ctypes.byref(v), ctypes.sizeof(v))

        set_attr(20, 1)                          # DWMWA_USE_IMMERSIVE_DARK_MODE
        set_attr(33, 2)                          # DWMWA_WINDOW_CORNER_PREFERENCE: round
        set_attr(34, _colorref(C["line"]))       # DWMWA_BORDER_COLOR
        set_attr(35, _colorref(C["bg"]))         # DWMWA_CAPTION_COLOR
        set_attr(36, _colorref(C["fg_muted"]))   # DWMWA_TEXT_COLOR
    except Exception:  # noqa: BLE001  (not Windows, or an old one)
        pass


RADIUS = 10      # list panel
BTN_RADIUS = 7   # buttons
ROW_RADIUS = 6   # list rows
_SS = 4          # supersampling factor for smooth (antialiased) corners


def _hex_rgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (1, 3, 5))


def rounded_image(w, h, r, fill, outline=None, bg=None):
    """Antialiased rounded rectangle as a Tk image (Tk's canvas draws jagged arcs)."""
    w, h = max(int(w), 2 * r + 2), max(int(h), 2 * r + 2)
    im = Image.new("RGB", (w * _SS, h * _SS), _hex_rgb(bg or fill))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((0, 0, w * _SS - 1, h * _SS - 1), radius=r * _SS,
                        fill=_hex_rgb(fill),
                        outline=_hex_rgb(outline) if outline else None,
                        width=_SS if outline else 0)
    return ImageTk.PhotoImage(im.resize((w, h), Image.Resampling.LANCZOS))


def check_image(size, checked, bg, hover=False):
    """Antialiased checkbox square, ticked or empty."""
    n = size * _SS
    im = Image.new("RGB", (n, n), _hex_rgb(bg))
    d = ImageDraw.Draw(im)
    if checked:
        d.rounded_rectangle((0, 0, n - 1, n - 1), radius=4 * _SS, fill=_hex_rgb(C["accent"]))
        pts = [(0.26 * n, 0.52 * n), (0.43 * n, 0.69 * n), (0.75 * n, 0.34 * n)]
        d.line(pts, fill=_hex_rgb(C["on_accent"]), width=2 * _SS, joint="curve")
    else:
        d.rounded_rectangle((0, 0, n - 1, n - 1), radius=4 * _SS, fill=_hex_rgb(C["button"]),
                            outline=_hex_rgb(C["thumb_hover"] if hover else C["thumb"]),
                            width=_SS)
    return ImageTk.PhotoImage(im.resize((size, size), Image.Resampling.LANCZOS))


def text_bottom_y(f, h):
    """y for anchor="s" text that puts the cap height in the middle of height h.

    Tk centres the whole line box (ascent + descent), which sits capitals ~2px low.
    """
    cap = round(f.metrics("ascent") * 0.72)
    return round((h + cap) / 2 + f.metrics("descent"))


def elide(f, text, max_w):
    """Shorten text with an ellipsis in the middle so it fits max_w pixels."""
    if f.measure(text) <= max_w:
        return text
    stem, ext = os.path.splitext(text)
    while len(stem) > 4:
        stem = stem[:len(stem) // 2 - 1] + stem[len(stem) // 2 + 1:]
        half = len(stem) // 2
        candidate = f"{stem[:half]}…{stem[half:]}{ext}"
        if f.measure(candidate) <= max_w:
            return candidate
    return f"{stem}…{ext}"


class RoundButton(tk.Canvas):
    """Flat button with rounded corners, hover and press states."""

    def __init__(self, parent, text, command, *, bg, fg, hover, press, outline=None,
                 font=("Segoe UI", 9), padx=12, pady=6, min_width=0):
        self._parent_bg = parent.cget("bg")
        f = tkfont.Font(root=parent, font=font)
        w = max(f.measure(text) + 2 * padx, min_width)
        h = f.metrics("linespace") + 2 * pady
        super().__init__(parent, width=w, height=h, bg=self._parent_bg,
                         highlightthickness=0, bd=0, cursor="hand2")
        self._cmd, self._enabled, self._inside = command, True, False
        self._imgs = {state: rounded_image(w, h, BTN_RADIUS, col, outline, self._parent_bg)
                      for state, col in (("normal", bg), ("hover", hover), ("press", press))}
        self._bg_item = self.create_image(0, 0, anchor="nw", image=self._imgs["normal"])
        # 1px left for the trailing side bearing of multi-letter labels
        cx = w / 2 - (1 if len(text) > 1 else 0)
        self._text = self.create_text(cx, text_bottom_y(f, h), anchor="s",
                                      text=text, fill=fg, font=font)
        self._fg = fg
        self.bind("<Enter>", lambda e: self._set(True, "hover"))
        self.bind("<Leave>", lambda e: self._set(False, "normal"))
        self.bind("<ButtonPress-1>", lambda e: self._enabled and self._show("press"))
        self.bind("<ButtonRelease-1>", self._release)

    def _show(self, state):
        self.itemconfigure(self._bg_item, image=self._imgs[state])

    def _set(self, inside, state):
        self._inside = inside
        if self._enabled:
            self._show(state)

    def _release(self, _e):
        if not self._enabled:
            return
        self._show("hover" if self._inside else "normal")
        if self._inside:
            self._cmd()

    def set_enabled(self, enabled):
        self._enabled = enabled
        self.itemconfigure(self._text, fill=self._fg if enabled else C["fg_muted"])
        self.configure(cursor="hand2" if enabled else "arrow")
        self._show("normal")


class RoundCheck(tk.Canvas):
    """Checkbox with a rounded, antialiased box and a label."""

    def __init__(self, parent, text, value=False, font=("Segoe UI", 9), on_change=None):
        bg = parent.cget("bg")
        f = tkfont.Font(root=parent, font=font)
        box, gap = 16, 8
        w = box + gap + f.measure(text) + 2
        h = max(box, f.metrics("linespace")) + 12
        super().__init__(parent, width=w, height=h, bg=bg, highlightthickness=0, bd=0,
                         cursor="hand2")
        self.value, self._inside, self._on_change = value, False, on_change
        self._imgs = {"on": check_image(box, True, bg), "off": check_image(box, False, bg),
                      "hover": check_image(box, False, bg, hover=True)}
        self._box = self.create_image(0, h / 2, anchor="w")
        self.create_text(box + gap, text_bottom_y(f, h), anchor="sw", text=text,
                         fill=C["fg"], font=font)
        self.bind("<Enter>", lambda e: self._hover(True))
        self.bind("<Leave>", lambda e: self._hover(False))
        self.bind("<ButtonRelease-1>", self._toggle)
        self._draw()

    def _hover(self, inside):
        self._inside = inside
        self._draw()

    def _toggle(self, _e):
        if self._inside:
            self.value = not self.value
            self._draw()
            if self._on_change:
                self._on_change(self.value)

    def _draw(self):
        key = "on" if self.value else ("hover" if self._inside else "off")
        self.itemconfigure(self._box, image=self._imgs[key])


class Tooltip:
    """Small dark popup shown after the mouse rests on `widgets` for a moment."""

    DELAY = 450

    def __init__(self, widgets, text):
        self.text, self._tip, self._job = text, None, None
        for w in widgets:
            w.bind("<Enter>", lambda e, w=w: self._schedule(w), add="+")
            w.bind("<Leave>", lambda e: self._hide(), add="+")
            w.bind("<ButtonPress>", lambda e: self._hide(), add="+")
        self._root = widgets[0]

    def _schedule(self, w):
        self._hide()
        self._job = w.after(self.DELAY, lambda: self._show(w))

    def _show(self, w):
        self._job = None
        tip = tk.Toplevel(w)
        tip.wm_overrideredirect(True)
        tip.attributes("-topmost", True)
        tip.configure(bg=C["line"])
        tk.Label(tip, text=self.text, bg=C["button"], fg=C["fg"], font=("Segoe UI", 9),
                 justify="left", wraplength=260, padx=10, pady=7).pack(padx=1, pady=1)
        tip.update_idletasks()
        x = w.winfo_rootx()
        y = w.winfo_rooty() + w.winfo_height() + 6
        # keep it on screen (the options column is on the right edge of the window)
        x = min(x, w.winfo_screenwidth() - tip.winfo_reqwidth() - 8)
        tip.geometry(f"+{x}+{y}")
        self._tip = tip

    def _hide(self):
        if self._job:
            self._root.after_cancel(self._job)
            self._job = None
        if self._tip:
            self._tip.destroy()
            self._tip = None


class RoundPanel(tk.Canvas):
    """Rounded, outlined panel; put children into .body (a plain Frame)."""

    def __init__(self, parent, *, fill, outline, radius=RADIUS):
        super().__init__(parent, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self._fill, self._outline, self._r = fill, outline, radius
        self._img = None
        self._bg_item = self.create_image(0, 0, anchor="nw")
        self.body = tk.Frame(self, bg=fill)
        # inset so the square body never covers the rounded corners
        self._inset = radius // 2 + 2
        self._win = self.create_window(self._inset, self._inset, anchor="nw", window=self.body)
        self.bind("<Configure>", self._redraw)

    def _redraw(self, e):
        self._img = rounded_image(e.width, e.height, self._r, self._fill, self._outline,
                                  self.cget("bg"))
        self.itemconfigure(self._bg_item, image=self._img)
        self.itemconfigure(self._win, width=max(e.width - 2 * self._inset, 1),
                           height=max(e.height - 2 * self._inset, 1))


ROW_H = 60


class FileList(tk.Canvas):
    """The file list: a preview of each output page, name and details per row.

    Click selects, Ctrl+click adds, Shift+click selects a range; drag rows to
    reorder them; Delete removes, Ctrl+A selects all.
    """

    def __init__(self, parent, on_change, hint=None):
        super().__init__(parent, bg=C["surface"], highlightthickness=0, bd=0,
                         yscrollincrement=20)
        self._hint = hint or T["hint"]
        self.items, self.sel, self._anchor = [], set(), None
        self.on_change = on_change
        self._f_name = tkfont.Font(root=self, family="Segoe UI", size=10)
        self._f_meta = tkfont.Font(root=self, family="Segoe UI", size=9)
        self._f_hint = tkfont.Font(root=self, family="Segoe UI", size=11)
        self._width, self._row_imgs = 1, {}
        self._press = None      # (index, y, ctrl, shift)
        self._drag, self._drop_at, self._hover = False, None, None
        self.thumbs = ThumbLoader(self, self.redraw)

        self.bind("<Configure>", self._on_configure)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_drag)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Motion>", lambda e: self._set_hover(self._index_at(e.y)))
        self.bind("<Leave>", lambda e: self._set_hover(None))
        self.bind("<MouseWheel>", lambda e: self._scroll(int(-e.delta / 40)))
        self.bind("<Delete>", lambda e: self.remove_selected())
        self.bind("<Control-a>", self._select_all)

    # --- public
    def add(self, paths):
        self.items.extend(paths)
        self._changed()

    def clear(self):
        self.items, self.sel, self._anchor = [], set(), None
        self._changed()

    def clear_selection(self):
        if self.sel:
            self.sel, self._anchor = set(), None
            self.redraw()

    def remove_selected(self):
        self.items = [p for i, p in enumerate(self.items) if i not in self.sel]
        self.sel, self._anchor = set(), None
        self._changed()

    def move(self, d):
        """Move the selected rows one place up (d=-1) or down (d=1)."""
        sel = sorted(self.sel)
        if not sel or (d < 0 and sel[0] == 0) or (d > 0 and sel[-1] == len(self.items) - 1):
            return
        for i in (sel if d < 0 else reversed(sel)):
            self.items[i], self.items[i + d] = self.items[i + d], self.items[i]
        self.sel = {i + d for i in sel}
        self._anchor = None if self._anchor is None else self._anchor + d
        self._changed()

    def move_selection_to(self, target):
        """Put the selected rows, in their order, before row `target`."""
        if target is None or not self.sel:
            return
        idx = sorted(self.sel)
        moving = [self.items[i] for i in idx]
        rest = [p for j, p in enumerate(self.items) if j not in self.sel]
        k = target - sum(1 for i in idx if i < target)
        self.items = rest[:k] + moving + rest[k:]
        self.sel, self._anchor = set(range(k, k + len(moving))), k
        self._changed()

    # --- drawing
    def _changed(self):
        self.redraw()
        self.on_change()

    def _row_img(self, kind):
        key = (kind, self._width)
        if key not in self._row_imgs:
            self._row_imgs = {k: v for k, v in self._row_imgs.items() if k[1] == self._width}
            col = C["selected"] if kind == "sel" else C["row_hover"]
            self._row_imgs[key] = rounded_image(self._width - 8, ROW_H - 4, ROW_RADIUS, col,
                                                None, C["surface"])
        return self._row_imgs[key]

    def redraw(self):
        self.delete("all")
        w, n = self._width, len(self.items)
        if not n:
            self.create_text(w / 2, max(self.winfo_height(), 1) / 2, text=self._hint,
                             fill=C["fg_muted"], font=self._f_hint, justify="center")
            self.configure(scrollregion=(0, 0, w, max(self.winfo_height(), 1)))
            self.yview_moveto(0)
            return
        box_cx = 46 + THUMB_H / 2        # thumbnail box centre (fits landscape too)
        tx = 46 + THUMB_H + 12           # text column
        for i, p in enumerate(self.items):
            y, mid = i * ROW_H, i * ROW_H + ROW_H / 2
            if i in self.sel:
                self.create_image(4, y + 2, anchor="nw", image=self._row_img("sel"))
            elif i == self._hover and not self._drag:
                self.create_image(4, y + 2, anchor="nw", image=self._row_img("hover"))
            self.create_text(34, mid, anchor="e", text=str(i + 1), font=self._f_meta,
                             fill=C["accent"] if i in self.sel else C["fg_muted"])
            th = self.thumbs.get(p)
            if th and th[0]:
                self.create_image(box_cx, mid, image=th[0])
            else:
                self.create_rectangle(box_cx - THUMB_W / 2, mid - THUMB_H / 2,
                                      box_cx + THUMB_W / 2, mid + THUMB_H / 2,
                                      fill=C["button"], outline=C["line"])
            name = elide(self._f_name, os.path.basename(p), w - tx - 14)
            self.create_text(tx, mid - 9, anchor="w", text=name, fill=C["fg"],
                             font=self._f_name)
            meta = th[1] if th else T["loading"]
            self.create_text(tx, mid + 11, anchor="w", text=meta, font=self._f_meta,
                             fill=C["alarm"] if th and not th[2] else C["fg_muted"])
        if self._drag and self._drop_at is not None:
            ly = min(max(self._drop_at * ROW_H, 2), n * ROW_H - 2)
            self.create_line(10, ly, w - 10, ly, fill=C["accent"], width=2,
                             capstyle="round")
        # never smaller than the view, so a short list can't be scrolled off the top
        view_h = max(self.winfo_height(), 1)
        self.configure(scrollregion=(0, 0, w, max(n * ROW_H, view_h)))
        if n * ROW_H <= view_h:
            self.yview_moveto(0)

    def _scroll(self, units):
        if len(self.items) * ROW_H > self.winfo_height():
            self.yview_scroll(units, "units")

    def _on_configure(self, e):
        self._width = e.width
        self.redraw()

    # --- mouse and keyboard
    def _index_at(self, y):
        i = int(self.canvasy(y) // ROW_H)
        return i if 0 <= i < len(self.items) else None

    def _set_hover(self, i):
        if i != self._hover:
            self._hover = i
            self.redraw()

    def _select_all(self, _e=None):
        self.sel = set(range(len(self.items)))
        self.redraw()
        return "break"

    def _on_press(self, e):
        self.focus_set()
        i = self._index_at(e.y)
        ctrl, shift = bool(e.state & 0x4), bool(e.state & 0x1)
        self._press, self._drag = (i, e.y, ctrl, shift), False
        if i is None:
            if not (ctrl or shift):
                self.sel, self._anchor = set(), None
        elif shift and self._anchor is not None:
            a, b = sorted((self._anchor, i))
            self.sel = set(range(a, b + 1))
        elif ctrl:
            self.sel ^= {i}
            self._anchor = i
        elif i not in self.sel:
            self.sel, self._anchor = {i}, i
        # a click on a row of a multi-selection narrows it on release, unless dragged
        self.redraw()

    def _on_drag(self, e):
        if not self._press or self._press[0] is None:
            return
        if not self._drag:
            if abs(e.y - self._press[1]) < 5:
                return
            self._drag = True
            if self._press[0] not in self.sel:
                self.sel = {self._press[0]}
            self.configure(cursor="fleur")
        h = self.winfo_height()
        if e.y < 24:
            self._scroll(-1)
        elif e.y > h - 24:
            self._scroll(1)
        y = self.canvasy(e.y)
        self._drop_at = max(0, min(len(self.items), int(round(y / ROW_H))))
        self.redraw()

    def _on_release(self, _e):
        press, dragged, target = self._press, self._drag, self._drop_at
        self._press, self._drag, self._drop_at = None, False, None
        self.configure(cursor="")
        if dragged:
            self.move_selection_to(target)
        elif press and press[0] is not None and not press[2] and not press[3]:
            self.sel, self._anchor = {press[0]}, press[0]
        self.redraw()


class Tabs(tk.Canvas):
    """Segmented control: one rounded pill, the selected segment highlighted."""

    def __init__(self, parent, labels, command, font=("Segoe UI Semibold", 9)):
        bg = parent.cget("bg")
        f = tkfont.Font(root=parent, font=font)
        self._f, self._labels, self._command = f, labels, command
        self._seg_w = [f.measure(t) + 28 for t in labels]
        self._h = f.metrics("linespace") + 14
        w = sum(self._seg_w) + 6
        super().__init__(parent, width=w, height=self._h, bg=bg, highlightthickness=0,
                         bd=0, cursor="hand2")
        self._bg = rounded_image(w, self._h, BTN_RADIUS + 2, C["surface"], C["line"], bg)
        self._seg = [rounded_image(sw, self._h - 6, BTN_RADIUS, C["selected"], None,
                                   C["surface"]) for sw in self._seg_w]
        self.current, self._hover = 0, None
        self.bind("<ButtonRelease-1>", self._click)
        self.bind("<Motion>", lambda e: self._set_hover(self._index(e.x)))
        self.bind("<Leave>", lambda e: self._set_hover(None))
        self._draw()

    def _index(self, x):
        edge = 3
        for i, sw in enumerate(self._seg_w):
            edge += sw
            if x < edge:
                return i
        return len(self._seg_w) - 1

    def _set_hover(self, i):
        if i != self._hover:
            self._hover = i
            self._draw()

    def _click(self, e):
        i = self._index(e.x)
        if i != self.current:
            self.current = i
            self._draw()
            self._command(i)

    def _draw(self):
        self.delete("all")
        self.create_image(0, 0, anchor="nw", image=self._bg)
        x = 3
        for i, (label, sw) in enumerate(zip(self._labels, self._seg_w)):
            if i == self.current:
                self.create_image(x, 3, anchor="nw", image=self._seg[i])
            fg = (C["accent_hover"] if i == self.current
                  else C["fg"] if i == self._hover else C["fg_muted"])
            self.create_text(x + sw / 2, text_bottom_y(self._f, self._h), anchor="s",
                             text=label, fill=fg, font=self._f)
            x += sw


def _pct_text(ratio, has_changes):
    pct = ratio * 100
    if has_changes:
        pct = min(pct, 99.9)   # never "100%" while something differs
    s = f"{pct:.1f}%"
    return s.replace(".", ",") if LANG == "pl" else s


class ResultWindow(tk.Toplevel):
    """Comparison result: match percentage and the differences as a word diff."""

    def __init__(self, master, res):
        super().__init__(master, bg=C["bg"])
        self.res = res
        self.title(f"{APP_TITLE} – {T['res_title']}")
        self.geometry("800x660")
        self.minsize(520, 400)
        real = res.real

        top = tk.Frame(self, bg=C["bg"])
        top.pack(fill="x", padx=18, pady=(14, 6))
        tk.Label(top, text=_pct_text(res.ratio, bool(real)), bg=C["bg"],
                 fg=C["alarm"] if real else C["ok"],
                 font=("Segoe UI Semibold", 26)).pack(side="left")
        info = tk.Frame(top, bg=C["bg"])
        info.pack(side="left", padx=(14, 0))
        self.verdict = diffs_text(len(real)) if real else T["same"]
        tk.Label(info, text=f"{T['match']} · {self.verdict}", bg=C["bg"], fg=C["fg"],
                 font=("Segoe UI Semibold", 11), anchor="w").pack(anchor="w")
        words = lambda toks: sum(1 for t in toks if any(c.isalnum() for c in t.text))
        self.summary = T["summary"].format(a=words_text(words(res.a)),
                                           b=words_text(words(res.b)))
        if res.ocr_pages:
            self.summary += T["ocr_pages"].format(pages=pages_text(res.ocr_pages))
        tk.Label(info, text=self.summary, bg=C["bg"], fg=C["fg_muted"],
                 font=("Segoe UI", 9), anchor="w").pack(anchor="w")

        panel = RoundPanel(self, fill=C["surface"], outline=C["line"])
        panel.pack(fill="both", expand=True, padx=16, pady=6)
        t = self.text = tk.Text(
            panel.body, bg=C["surface"], fg=C["fg"], font=("Segoe UI", 10), wrap="word",
            relief="flat", bd=0, highlightthickness=0, padx=10, pady=6, cursor="arrow",
            insertwidth=0, selectbackground=C["selected"], selectforeground=C["fg"],
            spacing1=2, spacing3=2)
        sb = ttk.Scrollbar(panel.body, command=t.yview, style="Dark.Vertical.TScrollbar")
        t.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        t.pack(side="left", fill="both", expand=True, padx=(0, 4), pady=2)
        t.tag_configure("hdr", foreground=C["fg_muted"], font=("Segoe UI Semibold", 9),
                        spacing1=14, spacing3=4)
        t.tag_configure("first", spacing1=4)
        t.tag_configure("sign", foreground=C["fg_muted"], font=("Consolas", 10))
        for kind, line_bg, word_bg in (("del", C["del_bg"], C["del_word"]),
                                       ("add", C["add_bg"], C["add_word"])):
            t.tag_configure(f"{kind}_line", background=line_bg, lmargin1=8, lmargin2=30,
                            rmargin=8)
            t.tag_configure(f"{kind}_word", background=word_bg)
            t.tag_configure(f"m{kind}_line", background=C["minor_bg"], lmargin1=8,
                            lmargin2=30, rmargin=8, foreground=C["fg_muted"])
            t.tag_configure(f"m{kind}_word", background=C["line"], foreground=C["fg"])
        t.tag_configure("empty", foreground=C["fg_muted"], justify="center", spacing1=40)
        for tag in ("del_word", "add_word", "mdel_word", "madd_word", "sign"):
            t.tag_raise(tag)

        bottom = tk.Frame(self, bg=C["bg"])
        bottom.pack(fill="x", padx=16, pady=(6, 14))
        self.show_minor = RoundCheck(bottom, T["show_minor"].format(n=len(res.minor)),
                                     on_change=lambda v: self._render())
        if res.minor:
            self.show_minor.pack(side="left")
        btn = dict(bg=C["button"], fg=C["fg"], hover=C["selected"], press=C["line"],
                   outline=C["line"])
        RoundButton(bottom, T["close"], self.destroy, **btn).pack(side="right")
        RoundButton(bottom, T["copy"], self._copy, **btn).pack(side="right", padx=(0, 6))
        self.copied = tk.Label(bottom, text="", bg=C["bg"], fg=C["ok"], font=("Segoe UI", 9))
        self.copied.pack(side="right", padx=(0, 10))
        self.bind("<Escape>", lambda e: self.destroy())

        self._render()
        style_window_frame(self)
        self.focus_set()

    def _shown(self):
        return [c for c in self.res.changes if c.kind == "change" or self.show_minor.value]

    def _header(self, c):
        par, _a, b = c.where()
        parts = [par] if par else []
        if b is not None:
            name = self.res.names_b[b[0]]
            parts.append(name + (", " + T["page_short"].format(p=b[1]) if b[1] else ""))
        if c.kind != "change":
            parts.append(T["why_" + c.why])
        return " · ".join(parts)

    @staticmethod
    def _segments(toks, i1, i2):
        """[(text, changed)] for one diff line: context, changed words, context."""
        lo, hi = max(0, i1 - diffeng.CONTEXT), min(len(toks), i2 + diffeng.CONTEXT)
        while lo < i1 and not any(ch.isalnum() for ch in toks[lo].text):
            lo += 1   # context starts at a word, not at a stray "." or ","
        mid = list(range(i1, i2))
        hidden = 0
        if len(mid) > 80:   # very long removals/additions: head and tail only
            hidden = len(mid) - 70
            mid = mid[:40] + [None] + mid[-30:]
        order = list(range(lo, i1)) + mid + list(range(i2, hi))
        segs = [("… ", False)] if lo > 0 else []
        first = True
        for j in order:
            changed = j is None or i1 <= j < i2
            if j is None:
                segs.append((" " + T["more_words"].format(n=hidden), True))
                continue
            tok = toks[j]
            if tok.space and not first:
                segs.append((" ", changed and j != i1))
            segs.append((tok.text, changed))
            first = False
        if hi < len(toks):
            segs.append((" …", False))
        return segs

    def _render(self):
        t = self.text
        t.configure(state="normal")
        t.delete("1.0", "end")
        shown = self._shown()
        if not shown:
            t.insert("end", T["no_diffs"], "empty")
        for n, c in enumerate(shown):
            hdr_tags = ("hdr", "first") if n == 0 else ("hdr",)
            t.insert("end", self._header(c) + "\n", hdr_tags)
            m = "" if c.kind == "change" else "m"
            for sign, kind, toks, i1, i2 in (("−", "del", c.a, c.a1, c.a2),
                                             ("+", "add", c.b, c.b1, c.b2)):
                if i1 == i2:
                    continue
                start = t.index("end-1c")
                t.insert("end", sign + "  ", "sign")
                for text, changed in self._segments(toks, i1, i2):
                    t.insert("end", text, f"{m}{kind}_word" if changed else ())
                t.insert("end", "\n")
                t.tag_add(f"{m}{kind}_line", start, "end-1c")
        t.configure(state="disabled")

    def _copy(self):
        lines = [f"{_pct_text(self.res.ratio, bool(self.res.real))} {T['match']} · "
                 f"{self.verdict}", self.summary, ""]
        for c in self._shown():
            lines.append(f"[{self._header(c)}]")
            for sign, l, r, toks, i1, i2 in (("-", "[-", "-]", c.a, c.a1, c.a2),
                                             ("+", "{+", "+}", c.b, c.b1, c.b2)):
                if i1 == i2:
                    continue
                out, opened = [], False
                for text, changed in self._segments(toks, i1, i2):
                    if changed and not opened:
                        out.append(l)
                        opened = True
                    elif not changed and opened:
                        out.append(r)
                        opened = False
                    out.append(text)
                if opened:
                    out.append(r)
                lines.append(f"{sign} " + "".join(out).replace(l + " ", " " + l))
            lines.append("")
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self.copied.configure(text=T["copied"])
        self.after(2000, lambda: self.copied.winfo_exists() and self.copied.configure(text=""))


class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("680x620")
        root.minsize(560, 420)
        root.configure(bg=C["bg"])

        # header
        head = tk.Frame(root, bg=C["bg"])
        head.pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(head, text="MERGE TO PDF", bg=C["bg"], fg=C["accent"],
                 font=("Segoe UI Semibold", 13)).pack(side="left")
        self.tab = 0
        self.tabs = Tabs(head, [T["tab_merge"], T["tab_compare"]], self._switch)
        self.tabs.pack(side="left", padx=(18, 0))
        self.page_merge = tk.Frame(root, bg=C["bg"])
        self.page_merge.pack(fill="both", expand=True)
        self.count_lbl = tk.Label(head, text="", bg=C["bg"], fg=C["fg_muted"],
                                  font=("Segoe UI", 10))
        self.count_lbl.pack(side="right")

        # drop zone + list (3/4 of the width) | options column (1/4)
        mid = tk.Frame(self.page_merge, bg=C["bg"])
        mid.pack(fill="both", expand=True, padx=16, pady=6)
        mid.grid_columnconfigure(0, weight=3, uniform="cols")
        mid.grid_columnconfigure(1, weight=1, uniform="cols")
        mid.grid_rowconfigure(0, weight=1)
        zone = RoundPanel(mid, fill=C["surface"], outline=C["line"])
        zone.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        inner = zone.body

        style = ttk.Style(root)
        style.theme_use("clam")  # the only built-in theme whose scrollbar takes colours
        style.configure(
            "Dark.Vertical.TScrollbar", background=C["thumb"], troughcolor=C["surface"],
            bordercolor=C["surface"], lightcolor=C["thumb"], darkcolor=C["thumb"],
            arrowcolor=C["fg_muted"], gripcount=0)
        style.map("Dark.Vertical.TScrollbar",
                  background=[("pressed", C["thumb_hover"]), ("active", C["thumb_hover"])],
                  lightcolor=[("pressed", C["thumb_hover"]), ("active", C["thumb_hover"])],
                  darkcolor=[("pressed", C["thumb_hover"]), ("active", C["thumb_hover"])])

        self.list = FileList(inner, on_change=self._list_changed)
        sb = ttk.Scrollbar(inner, command=self.list.yview, style="Dark.Vertical.TScrollbar")
        self.list.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.list.pack(side="left", fill="both", expand=True, padx=(0, 4), pady=2)

        for w in (root, zone, inner, self.list):
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", self.on_drop)

        # options column
        opts_panel = RoundPanel(mid, fill=C["surface"], outline=C["line"])
        opts_panel.grid(row=0, column=1, sticky="nsew")
        opts = opts_panel.body
        sbg = C["surface"]
        tk.Label(opts, text=T["options"], bg=sbg, fg=C["fg_muted"],
                 font=("Segoe UI Semibold", 8)).pack(anchor="w", padx=6, pady=(6, 4))
        self.numbers = RoundCheck(opts, T["numbers"], on_change=self._numbers_toggled)
        self.numbers.pack(anchor="w", padx=6)
        num = tk.Frame(opts, bg=sbg)
        num.pack(anchor="w", padx=(30, 6), pady=(0, 6))
        self.num_from = tk.Label(num, text=T["num_from"], bg=sbg, fg=C["fg_muted"],
                                 font=("Segoe UI", 9))
        self.num_from.pack(side="left", padx=(0, 6))
        digits = (root.register(lambda v: v == "" or (v.isdigit() and len(v) <= 5)), "%P")
        self.num_start = tk.Entry(
            num, width=6, justify="center", font=("Segoe UI", 9), relief="flat", bd=0,
            bg=C["button"], fg=C["fg"], insertbackground=C["fg"],
            disabledbackground=sbg, disabledforeground=C["fg_muted"],
            highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["accent"],
            selectbackground=C["selected"], selectforeground=C["fg"],
            validate="key", validatecommand=digits)
        self.num_start.insert(0, "1")
        self.num_start.pack(side="left", ipady=3)
        self.compress = RoundCheck(opts, T["compress"])
        self.compress.pack(anchor="w", padx=6)
        # status (progress, saved file + size) at the bottom of the column
        self.status = tk.Label(opts, text="", bg=sbg, fg=C["fg_muted"], font=("Segoe UI", 9),
                               anchor="sw", justify="left")
        self.status.pack(side="bottom", fill="x", padx=6, pady=(0, 6))
        opts.bind("<Configure>", lambda e: self.status.configure(wraplength=max(e.width - 12, 40)))
        self._numbers_toggled(False)
        Tooltip([self.numbers], T["tip_numbers"])
        Tooltip([self.num_from, self.num_start], T["tip_start"])
        Tooltip([self.compress], T["tip_compress"])

        # one row: edit buttons on the left, save on the right
        bar = tk.Frame(self.page_merge, bg=C["bg"])
        bar.pack(fill="x", padx=16, pady=(6, 14))
        self._btn(bar, T["add"], self.add_dialog).pack(side="left")
        self._btn(bar, "▲", lambda: self.list.move(-1), square=True).pack(side="left", padx=(8, 0))
        self._btn(bar, "▼", lambda: self.list.move(1), square=True).pack(side="left", padx=(4, 0))
        self._btn(bar, T["remove"], self.list.remove_selected).pack(side="left", padx=(8, 0))
        self._btn(bar, T["clear"], self.list.clear).pack(side="left", padx=(4, 0))
        self.save_btn = RoundButton(
            bar, T["save"], self.save, bg=C["accent"], fg=C["on_accent"],
            hover=C["accent_hover"], press=C["accent_press"],
            font=("Segoe UI Semibold", 10), padx=20, pady=8)
        self.save_btn.pack(side="right")

        self._list_changed()
        self._build_compare(root)

    # --- tabs
    def _switch(self, i):
        self.tab = i
        (self.page_compare if i == 0 else self.page_merge).pack_forget()
        (self.page_merge if i == 0 else self.page_compare).pack(fill="both", expand=True)
        if i == 0:
            self._list_changed()
        else:
            self.count_lbl.configure(text="")

    # --- comparison tab
    def _build_compare(self, root):
        page = self.page_compare = tk.Frame(root, bg=C["bg"])
        cols = tk.Frame(page, bg=C["bg"])
        cols.pack(fill="both", expand=True, padx=16, pady=6)
        for c in (0, 1):
            cols.grid_columnconfigure(c, weight=1, uniform="cmp")
        cols.grid_rowconfigure(0, weight=1)
        self.ref_list = self._compare_column(cols, 0, T["ref_title"], T["ref_hint"])
        self.cmp_list = self._compare_column(cols, 1, T["cmp_title"], T["cmp_hint"])
        # one selection at a time: clicking a column clears the other one
        for a, b in ((self.ref_list, self.cmp_list), (self.cmp_list, self.ref_list)):
            a.bind("<ButtonPress-1>", lambda e, other=b: other.clear_selection(), add="+")

        bar = tk.Frame(page, bg=C["bg"])
        bar.pack(fill="x", padx=16, pady=(6, 14))
        lists = (self.ref_list, self.cmp_list)
        self._btn(bar, "▲", lambda: [l.move(-1) for l in lists], square=True).pack(side="left")
        self._btn(bar, "▼", lambda: [l.move(1) for l in lists],
                  square=True).pack(side="left", padx=(4, 0))
        self._btn(bar, T["remove"], lambda: [l.remove_selected() for l in lists]
                  ).pack(side="left", padx=(8, 0))
        self._btn(bar, T["clear"], lambda: [l.clear() for l in lists]
                  ).pack(side="left", padx=(4, 0))
        self.cmp_btn = RoundButton(
            bar, T["compare"], self.run_compare, bg=C["accent"], fg=C["on_accent"],
            hover=C["accent_hover"], press=C["accent_press"],
            font=("Segoe UI Semibold", 10), padx=20, pady=8)
        self.cmp_btn.pack(side="right")
        self.cmp_status = tk.Label(bar, text="", bg=C["bg"], fg=C["fg_muted"],
                                   font=("Segoe UI", 9), anchor="w")
        self.cmp_status.pack(side="left", fill="x", expand=True, padx=12)

    def _compare_column(self, parent, col, title, hint):
        panel = RoundPanel(parent, fill=C["surface"], outline=C["line"])
        panel.grid(row=0, column=col, sticky="nsew", padx=(0, 5) if col == 0 else (5, 0))
        body = panel.body
        head = tk.Frame(body, bg=C["surface"])
        head.pack(fill="x", padx=(6, 2), pady=(2, 2))
        tk.Label(head, text=title, bg=C["surface"], fg=C["fg_muted"],
                 font=("Segoe UI Semibold", 8)).pack(side="left")
        lst = FileList(body, on_change=lambda: self.cmp_status.configure(text=""), hint=hint)
        RoundButton(head, T["add_short"], lambda: self._cmp_add_dialog(lst),
                    bg=C["button"], fg=C["fg"], hover=C["selected"], press=C["line"],
                    outline=C["line"], padx=10, pady=3).pack(side="right")
        sb = ttk.Scrollbar(body, command=lst.yview, style="Dark.Vertical.TScrollbar")
        lst.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        lst.pack(side="left", fill="both", expand=True, padx=(0, 4), pady=2)
        for w in (panel, body, head, lst):
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", lambda e, l=lst: self._cmp_add(
                l, self.root.tk.splitlist(e.data)))
        return lst

    def _cmp_add(self, lst, paths):
        skipped = []
        lst.add(list(self._expand(paths, skipped, diffeng.COMPARE_EXT)))
        if skipped:
            self.cmp_status.configure(text=T["skipped"].format(names=", ".join(skipped)),
                                      fg=C["warn"])

    def _cmp_add_dialog(self, lst):
        exts = " ".join("*" + e for e in sorted(diffeng.COMPARE_EXT))
        paths = filedialog.askopenfilenames(
            title=T["pick_title"],
            filetypes=[(T["cmp_types"], exts), (T["all_files"], "*.*")])
        if paths:
            self._cmp_add(lst, paths)

    def run_compare(self):
        ref, cmpd = list(self.ref_list.items), list(self.cmp_list.items)
        if not ref or not cmpd:
            messagebox.showinfo(APP_TITLE, T["need_both"])
            return
        self.cmp_btn.set_enabled(False)

        def progress(side, i, n, path, page, pages, ocr):
            text = T["reading"].format(side=T["side_" + side], i=i + 1, n=n,
                                       name=os.path.basename(path))
            if pages and pages > 1:
                text += T["reading_page"].format(p=page, pages=pages)
            if ocr:
                text += " (OCR)"
            self.root.after(0, lambda: self.cmp_status.configure(text=text, fg=C["fg_muted"]))

        def work():
            try:
                res = diffeng.compare(ref, cmpd, FITZ_LOCK, progress)
                self.root.after(0, lambda: self._compare_done(res, None))
            except Exception as e:  # noqa: BLE001
                self.root.after(0, lambda e=e: self._compare_done(None, e))

        threading.Thread(target=work, daemon=True).start()

    def _compare_done(self, res, err):
        self.cmp_btn.set_enabled(True)
        if err:
            msg = {"OCR": T["no_ocr"], "password": T["password"]}.get(str(err), str(err))
            self.cmp_status.configure(text=T["cmp_error"], fg=C["alarm"])
            messagebox.showerror(APP_TITLE, T["cmp_error_msg"].format(err=msg))
            return
        self.cmp_status.configure(text="")
        ResultWindow(self.root, res)

    def _numbers_toggled(self, on):
        self.num_start.configure(state="normal" if on else "disabled")
        self.num_from.configure(fg=C["fg"] if on else C["fg_muted"])
        if on and self.root.focus_get() is not None:
            self.num_start.focus_set()
            self.num_start.select_range(0, "end")

    def _btn(self, parent, text, cmd, square=False):
        return RoundButton(
            parent, text, cmd, bg=C["button"], fg=C["fg"], hover=C["selected"],
            press=C["line"], outline=C["line"], padx=10 if square else 12,
            min_width=36 if square else 0)

    @property
    def files(self):
        return self.list.items

    def _list_changed(self):
        self.count_lbl.configure(text=T["count"].format(n=len(self.files)))
        self.status.configure(text="", fg=C["fg_muted"])

    # --- adding files
    def _expand(self, paths, skipped, exts=PDF_EXT | IMG_EXT):
        for p in paths:
            if os.path.isdir(p):
                inner = sorted(os.path.join(p, f) for f in os.listdir(p))
                yield from self._expand([f for f in inner if os.path.isfile(f)], skipped,
                                        exts)
            elif os.path.splitext(p)[1].lower() in exts:
                yield p
            else:
                skipped.append(os.path.basename(p))

    def add_paths(self, paths):
        skipped = []
        self.list.add(list(self._expand(paths, skipped)))
        if skipped:
            self.status.configure(text=T["skipped"].format(names=", ".join(skipped)),
                                  fg=C["warn"])

    def on_drop(self, event):
        paths = self.root.tk.splitlist(event.data)
        if self.tab == 1:   # outside the columns: fill the reference first
            self._cmp_add(self.ref_list if not self.ref_list.items else self.cmp_list, paths)
        else:
            self.add_paths(paths)

    def add_dialog(self):
        exts = " ".join("*" + e for e in sorted(PDF_EXT | IMG_EXT))
        paths = filedialog.askopenfilenames(
            title=T["pick_title"],
            filetypes=[(T["pick_types"], exts), (T["all_files"], "*.*")])
        if paths:
            self.add_paths(paths)

    # --- save
    def save(self):
        if not self.files:
            messagebox.showinfo(APP_TITLE, T["add_first"])
            return
        out = filedialog.asksaveasfilename(
            title=T["save_title"], defaultextension=".pdf",
            initialfile=T["default_name"], filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        if os.path.abspath(out).lower() in (os.path.abspath(f).lower() for f in self.files):
            messagebox.showerror(APP_TITLE, T["no_overwrite"])
            return
        self.save_btn.set_enabled(False)
        files, compress = list(self.files), self.compress.value
        numbers = int(self.num_start.get() or 1) if self.numbers.value else None

        def progress(i, total, p):
            text = (T["finishing"] if p is None else
                    T["processing"].format(i=i + 1, total=total, name=os.path.basename(p)))
            self.root.after(0, lambda: self.status.configure(text=text, fg=C["fg_muted"]))

        def work():
            try:
                merge(files, out, progress, compress, numbers)
                self.root.after(0, lambda: self._done(out, None))
            except Exception as e:  # noqa: BLE001
                self.root.after(0, lambda e=e: self._done(out, e))

        threading.Thread(target=work, daemon=True).start()

    def _done(self, out, err):
        self.save_btn.set_enabled(True)
        if err:
            self.status.configure(text=T["save_error"], fg=C["alarm"])
            messagebox.showerror(APP_TITLE, T["error_msg"].format(err=err))
            return
        self.status.configure(
            text=T["saved"].format(name=os.path.basename(out),
                                   size=size_text(os.path.getsize(out))),
            fg=C["accent_hover"])
        if messagebox.askyesno(APP_TITLE, T["open_q"]):
            os.startfile(out)


def main():
    root = TkinterDnD.Tk()
    app = App(root)
    style_window_frame(root)
    # files dropped onto the .exe icon arrive as command-line arguments
    if len(sys.argv) > 1:
        app.add_paths(sys.argv[1:])
    root.mainloop()


if __name__ == "__main__":
    main()
