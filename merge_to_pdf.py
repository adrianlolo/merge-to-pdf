"""Merge to PDF — drop PDF and image files, save them as a single A4 PDF."""

import ctypes
import io
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

import pymupdf as fitz
from PIL import Image, ImageDraw, ImageOps, ImageTk
from tkinterdnd2 import DND_FILES, TkinterDnD

# A4 in PDF points
A4_W, A4_H = 595.276, 841.890
MARGIN = 0  # page margin in points (0 = content fitted to the page edges)

PDF_EXT = {".pdf"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}

# Color scheme: "Night and sky blue" (taste-skill palette blue-black-cornflower)
C = {
    "bg": "#0a0d14",          # window
    "surface": "#131824",     # file list panel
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
        "save_error": "Save failed",
        "error_msg": "Could not create the PDF:\n\n{err}",
        "saved": "Saved: {path}",
        "open_q": "PDF saved. Open the file?",
        "password": "the file is password-protected",
    },
    "pl": {
        "hint": "Przeciągnij tutaj pliki PDF lub obrazy\n(JPG, PNG, BMP, GIF, TIFF, WEBP)\n\n"
                "lub kliknij „Dodaj pliki”",
        "add": "Dodaj pliki",
        "remove": "Usuń",
        "clear": "Wyczyść",
        "save": "Zapisz PDF",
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
        "save_error": "Błąd zapisu",
        "error_msg": "Nie udało się utworzyć PDF:\n\n{err}",
        "saved": "Zapisano: {path}",
        "open_q": "PDF zapisany. Otworzyć plik?",
        "password": "plik jest zabezpieczony hasłem",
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


# ---------------------------------------------------------------- PDF logic

def _a4_rect_for(w, h):
    """A4 in the orientation that matches the content (portrait/landscape)."""
    return fitz.Rect(0, 0, A4_H, A4_W) if w > h else fitz.Rect(0, 0, A4_W, A4_H)


def _fit_rect(page_rect, w, h):
    """Rectangle with aspect ratio w:h, centered and fitted into the page."""
    box = fitz.Rect(page_rect.x0 + MARGIN, page_rect.y0 + MARGIN,
                    page_rect.x1 - MARGIN, page_rect.y1 - MARGIN)
    scale = min(box.width / w, box.height / h)
    nw, nh = w * scale, h * scale
    x0 = box.x0 + (box.width - nw) / 2
    y0 = box.y0 + (box.height - nh) / 2
    return fitz.Rect(x0, y0, x0 + nw, y0 + nh)


def _add_pdf(out, path):
    src = fitz.open(path)
    try:
        if src.needs_pass:
            raise ValueError(T["password"])
        for i in range(src.page_count):
            r = src[i].rect  # accounts for page rotation
            page_rect = _a4_rect_for(r.width, r.height)
            page = out.new_page(width=page_rect.width, height=page_rect.height)
            page.show_pdf_page(_fit_rect(page_rect, r.width, r.height), src, i)
    finally:
        src.close()


def _add_image(out, path):
    with Image.open(path) as im:
        frames = []
        n = getattr(im, "n_frames", 1)
        # multi-page TIFF -> every frame separately; GIF -> first frame only
        if im.format != "TIFF":
            n = 1
        for f in range(n):
            im.seek(f)
            frame = ImageOps.exif_transpose(im.copy())
            if frame.mode in ("RGBA", "LA", "P"):
                frame = frame.convert("RGBA")
                bg = Image.new("RGB", frame.size, (255, 255, 255))
                bg.paste(frame, mask=frame.split()[-1])
                frame = bg
            elif frame.mode not in ("RGB", "L"):
                frame = frame.convert("RGB")
            frames.append(frame)

    for frame in frames:
        w, h = frame.size
        buf = io.BytesIO()
        # high-quality JPEG for large photos, lossless PNG for smaller graphics
        if w * h > 1_000_000:
            frame.save(buf, "JPEG", quality=92)
        else:
            frame.save(buf, "PNG")
        page_rect = _a4_rect_for(w, h)
        page = out.new_page(width=page_rect.width, height=page_rect.height)
        page.insert_image(_fit_rect(page_rect, w, h), stream=buf.getvalue())


def merge(paths, output, progress=None):
    out = fitz.open()
    try:
        for idx, p in enumerate(paths):
            if progress:
                progress(idx, len(paths), p)
            ext = os.path.splitext(p)[1].lower()
            try:
                if ext in PDF_EXT:
                    _add_pdf(out, p)
                else:
                    _add_image(out, p)
            except Exception as e:  # noqa: BLE001
                raise RuntimeError(f"{os.path.basename(p)}: {e}") from e
        out.save(output, garbage=3, deflate=True)
    finally:
        out.close()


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
        # Optical centring: Tk centres the whole line box (ascent + descent), which
        # puts capitals ~2px low. Put the baseline so the cap height sits in the
        # middle instead, and nudge 1px left for the trailing side bearing.
        ascent, descent = f.metrics("ascent"), f.metrics("descent")
        cap = round(ascent * 0.72)
        baseline = (h + cap) / 2
        cx = w / 2 - (1 if len(text) > 1 else 0)
        self._text = self.create_text(cx, round(baseline + descent), anchor="s",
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


class App:
    def __init__(self, root):
        self.root = root
        self.files = []
        root.title(APP_TITLE)
        root.geometry("640x560")
        root.minsize(480, 400)
        root.configure(bg=C["bg"])

        # header
        head = tk.Frame(root, bg=C["bg"])
        head.pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(head, text="MERGE TO PDF", bg=C["bg"], fg=C["accent"],
                 font=("Segoe UI Semibold", 13)).pack(side="left")
        self.count_lbl = tk.Label(head, text="", bg=C["bg"], fg=C["fg_muted"],
                                  font=("Segoe UI", 10))
        self.count_lbl.pack(side="right")

        # drop zone + list
        zone = RoundPanel(root, fill=C["surface"], outline=C["line"])
        zone.pack(fill="both", expand=True, padx=16, pady=6)
        inner = zone.body

        self.listbox = tk.Listbox(
            inner, bg=C["surface"], fg=C["fg"], selectbackground=C["selected"],
            selectforeground=C["accent_hover"], highlightthickness=0, bd=0,
            activestyle="none", font=("Segoe UI", 10), selectmode="extended")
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
        sb = ttk.Scrollbar(inner, command=self.listbox.yview,
                           style="Dark.Vertical.TScrollbar")
        self.listbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True, padx=(4, 6), pady=2)

        self.hint = tk.Label(inner, bg=C["surface"], fg=C["fg_muted"],
                             font=("Segoe UI", 11), text=T["hint"])
        self.hint.place(relx=0.5, rely=0.5, anchor="center")

        for w in (root, zone, self.listbox, self.hint, inner):
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", self.on_drop)
        self.listbox.bind("<Delete>", lambda e: self.remove())

        # edit buttons
        bar = tk.Frame(root, bg=C["bg"])
        bar.pack(fill="x", padx=16, pady=(4, 4))
        self._btn(bar, T["add"], self.add_dialog).pack(side="left")
        self._btn(bar, "▲", lambda: self.move(-1), square=True).pack(side="left", padx=(8, 0))
        self._btn(bar, "▼", lambda: self.move(1), square=True).pack(side="left", padx=(4, 0))
        self._btn(bar, T["remove"], self.remove).pack(side="left", padx=(8, 0))
        self._btn(bar, T["clear"], self.clear).pack(side="left", padx=(4, 0))

        # save
        bottom = tk.Frame(root, bg=C["bg"])
        bottom.pack(fill="x", padx=16, pady=(6, 14))
        self.status = tk.Label(bottom, text="", bg=C["bg"], fg=C["fg_muted"],
                               font=("Segoe UI", 9), anchor="w")
        self.status.pack(side="left", fill="x", expand=True)
        self.save_btn = RoundButton(
            bottom, T["save"], self.save, bg=C["accent"], fg=C["on_accent"],
            hover=C["accent_hover"], press=C["accent_press"],
            font=("Segoe UI Semibold", 10), padx=20, pady=8)
        self.save_btn.pack(side="right")

        self.refresh()

    def _btn(self, parent, text, cmd, square=False):
        return RoundButton(
            parent, text, cmd, bg=C["button"], fg=C["fg"], hover=C["selected"],
            press=C["line"], outline=C["line"], padx=10 if square else 12,
            min_width=36 if square else 0)

    # --- list operations
    def add_paths(self, paths):
        skipped = []
        for p in paths:
            if os.path.isdir(p):
                inner = sorted(os.path.join(p, f) for f in os.listdir(p))
                self.add_paths([f for f in inner if os.path.isfile(f)])
                continue
            ext = os.path.splitext(p)[1].lower()
            if ext in PDF_EXT or ext in IMG_EXT:
                self.files.append(p)
            else:
                skipped.append(os.path.basename(p))
        self.refresh()
        if skipped:
            self.status.configure(text=T["skipped"].format(names=", ".join(skipped)),
                                  fg=C["warn"])

    def on_drop(self, event):
        self.add_paths(self.root.tk.splitlist(event.data))

    def add_dialog(self):
        exts = " ".join("*" + e for e in sorted(PDF_EXT | IMG_EXT))
        paths = filedialog.askopenfilenames(
            title=T["pick_title"],
            filetypes=[(T["pick_types"], exts), (T["all_files"], "*.*")])
        if paths:
            self.add_paths(paths)

    def selected(self):
        return list(self.listbox.curselection())

    def move(self, d):
        sel = self.selected()
        if not sel:
            return
        if (d < 0 and sel[0] == 0) or (d > 0 and sel[-1] == len(self.files) - 1):
            return
        for i in (sel if d < 0 else reversed(sel)):
            self.files[i], self.files[i + d] = self.files[i + d], self.files[i]
        self.refresh([i + d for i in sel])

    def remove(self):
        for i in reversed(self.selected()):
            del self.files[i]
        self.refresh()

    def clear(self):
        self.files.clear()
        self.refresh()

    def refresh(self, select=()):
        self.listbox.delete(0, "end")
        for n, p in enumerate(self.files, 1):
            self.listbox.insert("end", f"  {n:>3}.   {os.path.basename(p)}")
        for i in select:
            self.listbox.selection_set(i)
        # the hint stays placed and only changes stacking: unmapping it left a ghost
        if self.files:
            self.hint.lower(self.listbox)
        else:
            self.hint.lift(self.listbox)
        self.count_lbl.configure(text=T["count"].format(n=len(self.files)))
        self.status.configure(text="", fg=C["fg_muted"])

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
        files = list(self.files)

        def progress(i, total, p):
            self.root.after(0, lambda: self.status.configure(
                text=T["processing"].format(i=i + 1, total=total, name=os.path.basename(p)),
                fg=C["fg_muted"]))

        def work():
            try:
                merge(files, out, progress)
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
        self.status.configure(text=T["saved"].format(path=out), fg=C["accent_hover"])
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
