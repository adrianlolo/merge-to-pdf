"""Merge to PDF — przeciągnij pliki PDF i obrazy, zapisz jako jeden PDF (A4)."""

import io
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import pymupdf as fitz
from PIL import Image, ImageOps
from tkinterdnd2 import DND_FILES, TkinterDnD

# A4 w punktach PDF
A4_W, A4_H = 595.276, 841.890
MARGIN = 0  # margines strony w punktach (0 = treść dopasowana do krawędzi)

PDF_EXT = {".pdf"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}

# Kolorystyka
C = {
    "bg0": "#010403", "bg1": "#080d0a", "bg2": "#0f1612", "bg3": "#161f19",
    "bg4": "#1a3327", "line": "#274b34", "line_strong": "#3d6b4c",
    "fg": "#f0faf3", "fg_muted": "#a7bfae", "green": "#24a63f",
    "green_bright": "#33e657", "green_dim": "#26643b", "on_green": "#00170a",
    "alarm": "#ff3b2f", "warn": "#ffcc00",
}


# ---------------------------------------------------------------- logika PDF

def _a4_rect_for(w, h):
    """Zwraca A4 w orientacji pasującej do treści (pionowa/pozioma)."""
    return fitz.Rect(0, 0, A4_H, A4_W) if w > h else fitz.Rect(0, 0, A4_W, A4_H)


def _fit_rect(page_rect, w, h):
    """Prostokąt o proporcjach w:h wycentrowany i wpasowany w stronę."""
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
            raise ValueError("plik jest zabezpieczony hasłem")
        for i in range(src.page_count):
            r = src[i].rect  # uwzględnia rotację strony
            page_rect = _a4_rect_for(r.width, r.height)
            page = out.new_page(width=page_rect.width, height=page_rect.height)
            page.show_pdf_page(_fit_rect(page_rect, r.width, r.height), src, i)
    finally:
        src.close()


def _add_image(out, path):
    with Image.open(path) as im:
        frames = []
        n = getattr(im, "n_frames", 1)
        # wielostronicowy TIFF -> każda klatka osobno; GIF -> tylko pierwsza klatka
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
        # JPEG wysokiej jakości dla dużych zdjęć, bezstratny PNG dla mniejszych grafik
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

class App:
    def __init__(self, root):
        self.root = root
        self.files = []
        root.title("Merge to PDF")
        root.geometry("640x560")
        root.minsize(480, 400)
        root.configure(bg=C["bg1"])

        # nagłówek
        head = tk.Frame(root, bg=C["bg1"])
        head.pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(head, text="MERGE TO PDF", bg=C["bg1"], fg=C["green_bright"],
                 font=("Segoe UI Semibold", 13)).pack(side="left")
        self.count_lbl = tk.Label(head, text="", bg=C["bg1"], fg=C["fg_muted"],
                                  font=("Segoe UI", 10))
        self.count_lbl.pack(side="right")

        # strefa upuszczania + lista
        zone = tk.Frame(root, bg=C["line"], padx=1, pady=1)
        zone.pack(fill="both", expand=True, padx=16, pady=6)
        inner = tk.Frame(zone, bg=C["bg2"])
        inner.pack(fill="both", expand=True)

        self.listbox = tk.Listbox(
            inner, bg=C["bg2"], fg=C["fg"], selectbackground=C["bg4"],
            selectforeground=C["green_bright"], highlightthickness=0, bd=0,
            activestyle="none", font=("Segoe UI", 10), selectmode="extended")
        sb = tk.Scrollbar(inner, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True, padx=8, pady=8)

        self.hint = tk.Label(
            inner, bg=C["bg2"], fg=C["fg_muted"], font=("Segoe UI", 11),
            text="Przeciągnij tutaj pliki PDF lub obrazy\n"
                 "(JPG, PNG, BMP, GIF, TIFF, WEBP)\n\nlub kliknij „Dodaj pliki”")
        self.hint.place(relx=0.5, rely=0.5, anchor="center")

        for w in (root, self.listbox, self.hint, inner):
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", self.on_drop)
        self.listbox.bind("<Delete>", lambda e: self.remove())

        # przyciski edycji
        bar = tk.Frame(root, bg=C["bg1"])
        bar.pack(fill="x", padx=16, pady=(4, 4))
        self._btn(bar, "Dodaj pliki", self.add_dialog).pack(side="left")
        self._btn(bar, "▲", lambda: self.move(-1), w=3).pack(side="left", padx=(8, 0))
        self._btn(bar, "▼", lambda: self.move(1), w=3).pack(side="left", padx=(4, 0))
        self._btn(bar, "Usuń", self.remove).pack(side="left", padx=(8, 0))
        self._btn(bar, "Wyczyść", self.clear).pack(side="left", padx=(4, 0))

        # zapis
        bottom = tk.Frame(root, bg=C["bg1"])
        bottom.pack(fill="x", padx=16, pady=(6, 14))
        self.status = tk.Label(bottom, text="", bg=C["bg1"], fg=C["fg_muted"],
                               font=("Segoe UI", 9), anchor="w")
        self.status.pack(side="left", fill="x", expand=True)
        self.save_btn = tk.Button(
            bottom, text="Zapisz PDF", command=self.save, bg=C["green"],
            fg=C["on_green"], activebackground=C["green_bright"],
            activeforeground=C["on_green"], relief="flat", bd=0, padx=18, pady=7,
            font=("Segoe UI Semibold", 10), cursor="hand2")
        self.save_btn.pack(side="right")

        self.refresh()

    def _btn(self, parent, text, cmd, w=None):
        return tk.Button(
            parent, text=text, command=cmd, width=w, bg=C["bg3"], fg=C["fg"],
            activebackground=C["bg4"], activeforeground=C["green_bright"],
            relief="flat", bd=0, padx=10, pady=5, font=("Segoe UI", 9),
            highlightthickness=1, highlightbackground=C["line"], cursor="hand2")

    # --- operacje na liście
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
            self.status.configure(text="Pominięto nieobsługiwane: " + ", ".join(skipped),
                                  fg=C["warn"])

    def on_drop(self, event):
        self.add_paths(self.root.tk.splitlist(event.data))

    def add_dialog(self):
        exts = " ".join("*" + e for e in sorted(PDF_EXT | IMG_EXT))
        paths = filedialog.askopenfilenames(
            title="Wybierz pliki",
            filetypes=[("PDF i obrazy", exts), ("Wszystkie pliki", "*.*")])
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
        if self.files:
            self.hint.place_forget()
        else:
            self.hint.place(relx=0.5, rely=0.5, anchor="center")
        self.count_lbl.configure(text=f"Plików: {len(self.files)}")
        self.status.configure(text="", fg=C["fg_muted"])

    # --- zapis
    def save(self):
        if not self.files:
            messagebox.showinfo("Merge to PDF", "Najpierw dodaj pliki.")
            return
        out = filedialog.asksaveasfilename(
            title="Zapisz jako", defaultextension=".pdf", initialfile="polaczone.pdf",
            filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        if os.path.abspath(out).lower() in (os.path.abspath(f).lower() for f in self.files):
            messagebox.showerror("Merge to PDF", "Nie można nadpisać jednego z plików wejściowych.")
            return
        self.save_btn.configure(state="disabled")
        files = list(self.files)

        def progress(i, total, p):
            self.root.after(0, lambda: self.status.configure(
                text=f"Przetwarzanie {i + 1}/{total}: {os.path.basename(p)}", fg=C["fg_muted"]))

        def work():
            try:
                merge(files, out, progress)
                self.root.after(0, lambda: self._done(out, None))
            except Exception as e:  # noqa: BLE001
                self.root.after(0, lambda e=e: self._done(out, e))

        threading.Thread(target=work, daemon=True).start()

    def _done(self, out, err):
        self.save_btn.configure(state="normal")
        if err:
            self.status.configure(text="Błąd zapisu", fg=C["alarm"])
            messagebox.showerror("Merge to PDF", f"Nie udało się utworzyć PDF:\n\n{err}")
            return
        self.status.configure(text=f"Zapisano: {out}", fg=C["green_bright"])
        if messagebox.askyesno("Merge to PDF", "PDF zapisany. Otworzyć plik?"):
            os.startfile(out)


def main():
    root = TkinterDnD.Tk()
    app = App(root)
    # pliki przeciągnięte na ikonę .exe trafiają jako argumenty
    if len(sys.argv) > 1:
        app.add_paths(sys.argv[1:])
    root.mainloop()


if __name__ == "__main__":
    main()
