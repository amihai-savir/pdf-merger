"""
PDF Merger - Desktop application to convert and merge various file types into a single PDF.
Supports: PDF, Images (JPG, PNG, BMP, GIF, TIFF, WEBP), DOCX
Features: thumbnails, drag-to-reorder, double-click to open
"""

import os
import sys
import shutil
import tempfile
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfWriter, PdfReader

# Optional drag-and-drop support via tkinterdnd2
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    class _AppBase(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.TkdndVersion = TkinterDnD._require(self)

    HAS_DND = True
except Exception:
    _AppBase = ctk.CTk
    HAS_DND = False

# Optional DOCX-to-PDF support (requires Microsoft Word on Windows)
try:
    from docx2pdf import convert as _docx_to_pdf
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# Optional PDF thumbnail rendering via PyMuPDF
try:
    import fitz
    HAS_FITZ = True
except ImportError:
    try:
        import pymupdf as fitz
        HAS_FITZ = True
    except ImportError:
        HAS_FITZ = False

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff', '.tif', '.webp'}
DOCX_EXTS = {'.docx'}
PDF_EXTS = {'.pdf'}
ALL_SUPPORTED = IMAGE_EXTS | DOCX_EXTS | PDF_EXTS

THUMB_W, THUMB_H = 44, 56

# ---------------------------------------------------------------------------
# Conversion helpers
# ---------------------------------------------------------------------------

def _type_label(ext: str) -> str:
    ext = ext.lower()
    if ext in PDF_EXTS:
        return "PDF"
    if ext in IMAGE_EXTS:
        return "Image"
    if ext in DOCX_EXTS:
        return "DOCX"
    return "?"


def convert_image_to_pdf(src: str, dst: str) -> None:
    img = Image.open(src)
    if img.mode in ('RGBA', 'LA', 'P'):
        img = img.convert('RGB')
    elif img.mode != 'RGB':
        img = img.convert('RGB')
    img.save(dst, 'PDF', resolution=150)


def convert_docx_to_pdf(src: str, dst: str) -> None:
    if not HAS_DOCX:
        raise RuntimeError("docx2pdf not installed (pip install docx2pdf). Requires MS Word.")
    _docx_to_pdf(src, dst)


# ---------------------------------------------------------------------------
# Thumbnail generation
# ---------------------------------------------------------------------------

def _make_placeholder(label: str, bg: str) -> Image.Image:
    """Create a small colored placeholder image with a text label."""
    img = Image.new("RGB", (THUMB_W, THUMB_H), bg)
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 11)
    except Exception:
        font = ImageFont.load_default()
    bbox = draw.textbbox((0, 0), label, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(((THUMB_W - tw) // 2, (THUMB_H - th) // 2), label, fill="white", font=font)
    return img


def generate_thumbnail(filepath: str) -> Image.Image:
    """Return a PIL thumbnail for the given file."""
    ext = Path(filepath).suffix.lower()
    try:
        if ext in IMAGE_EXTS:
            img = Image.open(filepath)
            img.thumbnail((THUMB_W, THUMB_H), Image.LANCZOS)
            if img.mode in ('RGBA', 'LA', 'P'):
                bg = Image.new("RGB", img.size, (40, 40, 40))
                bg.paste(img, mask=img.split()[-1] if img.mode == 'RGBA' else None)
                img = bg
            elif img.mode != 'RGB':
                img = img.convert('RGB')
            return img
        elif ext in PDF_EXTS and HAS_FITZ:
            doc = fitz.open(filepath)
            page = doc[0]
            scale = min(THUMB_W / page.rect.width, THUMB_H / page.rect.height)
            mat = fitz.Matrix(scale, scale)
            pix = page.get_pixmap(matrix=mat)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            doc.close()
            return img
        elif ext in PDF_EXTS:
            return _make_placeholder("PDF", "#c0392b")
        elif ext in DOCX_EXTS:
            return _make_placeholder("DOC", "#27ae60")
    except Exception:
        pass
    return _make_placeholder("?", "#555555")


# ---------------------------------------------------------------------------
# UI – single file row (with thumbnail, drag handle, double-click)
# ---------------------------------------------------------------------------

class FileRow(ctk.CTkFrame):
    """One row: grip │ thumbnail │ index │ badge │ filename │ ✕ button."""

    _BADGE_COLORS = {"PDF": "#e74c3c", "Image": "#3498db", "DOCX": "#2ecc71"}

    def __init__(self, master, index: int, filepath: str,
                 thumb_ctk, on_remove, **kw):
        super().__init__(master, fg_color=("gray90", "gray17"),
                         corner_radius=6, height=68, **kw)
        self.pack_propagate(False)
        self.index = index
        self.filepath = filepath

        name = os.path.basename(filepath)
        ext = Path(filepath).suffix.lower()
        ftype = _type_label(ext)
        display = (name[:36] + '…') if len(name) > 37 else name

        # drag handle
        self.grip = ctk.CTkLabel(self, text="⠿", width=22,
                                 font=ctk.CTkFont(size=18), cursor="fleur",
                                 text_color=("gray50", "gray60"))
        self.grip.pack(side="left", padx=(6, 2))

        # thumbnail
        if thumb_ctk:
            self.thumb_lbl = ctk.CTkLabel(self, image=thumb_ctk, text="",
                                          width=THUMB_W, height=THUMB_H)
            self.thumb_lbl.pack(side="left", padx=(2, 6))
            self.thumb_lbl.bind("<Double-Button-1>", lambda _: self._open())
        else:
            self.thumb_lbl = None

        # index number
        self.idx_lbl = ctk.CTkLabel(self, text=f"{index + 1}.", width=26,
                                    font=ctk.CTkFont(size=13, weight="bold"))
        self.idx_lbl.pack(side="left", padx=(0, 4))

        # type badge
        ctk.CTkLabel(self, text=ftype, width=50,
                     font=ctk.CTkFont(size=11),
                     fg_color=self._BADGE_COLORS.get(ftype, "#95a5a6"),
                     corner_radius=4, text_color="white").pack(side="left", padx=4)

        # filename – double-click to open
        self.name_lbl = ctk.CTkLabel(self, text=display, anchor="w",
                                     font=ctk.CTkFont(size=13), cursor="hand2")
        self.name_lbl.pack(side="left", padx=8, fill="x", expand=True)
        self.name_lbl.bind("<Double-Button-1>", lambda _: self._open())

        # remove button
        ctk.CTkButton(self, text="✕", width=28, height=28,
                      fg_color="#e74c3c", hover_color="#c0392b",
                      font=ctk.CTkFont(size=12),
                      command=lambda: on_remove(self.index)).pack(side="left", padx=(2, 10))

    def _open(self):
        try:
            os.startfile(self.filepath)
        except Exception as exc:
            messagebox.showerror("Error", f"Cannot open file:\n{exc}")

    def set_highlight(self, on: bool):
        if on:
            self.configure(fg_color=("gray80", "gray25"),
                           border_width=2, border_color="#3498db")
        else:
            self.configure(fg_color=("gray90", "gray17"), border_width=0)


# ---------------------------------------------------------------------------
# Main application window
# ---------------------------------------------------------------------------

class PDFMergerApp(_AppBase):

    def __init__(self):
        super().__init__()

        self.title("PDF Merger")
        self.geometry("760x680")
        self.minsize(660, 520)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.files: list[str] = []
        self._tmp = tempfile.mkdtemp(prefix="pdfmerger_")
        self._thumb_cache: dict[str, ctk.CTkImage | None] = {}
        self._rows: list[FileRow] = []
        self._drag_idx: int | None = None

        self._build_ui()

        if HAS_DND:
            self._setup_dnd()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---- UI construction ---------------------------------------------------

    def _build_ui(self):
        # header
        ctk.CTkLabel(self, text="PDF Merger",
                     font=ctk.CTkFont(size=26, weight="bold")).pack(pady=(15, 2))
        ctk.CTkLabel(self, text="Convert & merge files into a single PDF  ·  drag ⠿ to reorder  ·  double-click to open",
                     font=ctk.CTkFont(size=12),
                     text_color="gray").pack(pady=(0, 8))

        # drop zone
        self._drop = ctk.CTkFrame(self, height=70, corner_radius=10,
                                  fg_color=("gray85", "gray20"),
                                  border_width=2, border_color=("gray70", "gray40"))
        self._drop.pack(padx=20, pady=5, fill="x")
        self._drop.pack_propagate(False)

        hint = "Drop files here" if HAS_DND else "Click  Add Files  to get started"
        self._drop_lbl = ctk.CTkLabel(self._drop, text=hint,
                                      font=ctk.CTkFont(size=14), text_color="gray")
        self._drop_lbl.place(relx=0.5, rely=0.5, anchor="center")

        # list header
        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(padx=20, pady=(10, 2), fill="x")
        ctk.CTkLabel(hdr, text="Files to merge:",
                     font=ctk.CTkFont(size=14, weight="bold")).pack(side="left")
        self._cnt = ctk.CTkLabel(hdr, text="0 files",
                                 font=ctk.CTkFont(size=12), text_color="gray")
        self._cnt.pack(side="right")

        # scrollable file list
        self._list = ctk.CTkScrollableFrame(self, corner_radius=8)
        self._list.pack(padx=20, pady=5, fill="both", expand=True)

        self._empty_lbl = ctk.CTkLabel(self._list, text="No files added yet",
                                       font=ctk.CTkFont(size=13), text_color="gray")
        self._empty_lbl.pack(pady=30)

        # buttons
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(padx=20, pady=5, fill="x")

        self._add_btn = ctk.CTkButton(bar, text="Add Files", width=120,
                                      command=self._add_files)
        self._add_btn.pack(side="left", padx=5)
        self._clr_btn = ctk.CTkButton(bar, text="Clear All", width=100,
                                      fg_color="gray40", hover_color="gray30",
                                      command=self._clear)
        self._clr_btn.pack(side="left", padx=5)

        # progress
        self._prog = ctk.CTkProgressBar(self, mode="determinate")
        self._prog.pack(padx=20, pady=5, fill="x")
        self._prog.set(0)

        self._status = ctk.CTkLabel(self, text="Ready",
                                    font=ctk.CTkFont(size=12), text_color="gray")
        self._status.pack(pady=(0, 5))

        # merge button
        self._merge_btn = ctk.CTkButton(self, text="Merge & Save PDF", height=42,
                                        font=ctk.CTkFont(size=15, weight="bold"),
                                        command=self._start_merge)
        self._merge_btn.pack(padx=20, pady=(5, 15), fill="x")

    # ---- Drag-and-drop (from OS) -------------------------------------------

    def _setup_dnd(self):
        for w in (self._drop, self._drop_lbl):
            w.drop_target_register(DND_FILES)
            w.dnd_bind('<<Drop>>', self._on_drop)
            w.dnd_bind('<<DragEnter>>', self._on_drag_enter)
            w.dnd_bind('<<DragLeave>>', self._on_drag_leave)

    def _on_drag_enter(self, _):
        self._drop.configure(border_color=("#3498db", "#3498db"))
        self._drop_lbl.configure(text="Release to add files")

    def _on_drag_leave(self, _):
        self._drop.configure(border_color=("gray70", "gray40"))
        self._drop_lbl.configure(text="Drop files here")

    def _on_drop(self, event):
        self._drop.configure(border_color=("gray70", "gray40"))
        self._drop_lbl.configure(text="Drop files here")
        self._add_paths(self._parse_dnd(event.data))

    @staticmethod
    def _parse_dnd(data: str) -> list[str]:
        """Parse tkdnd's space-separated / {braced} path format."""
        paths, i = [], 0
        while i < len(data):
            if data[i] == '{':
                end = data.index('}', i)
                paths.append(data[i + 1:end])
                i = end + 2
            elif data[i] == ' ':
                i += 1
            else:
                end = data.find(' ', i)
                if end == -1:
                    end = len(data)
                paths.append(data[i:end])
                i = end + 1
        return paths

    # ---- File management ---------------------------------------------------

    def _add_files(self):
        ft = [
            ("All supported",
             "*.pdf *.jpg *.jpeg *.png *.bmp *.gif *.tiff *.tif *.webp *.docx"),
            ("PDF", "*.pdf"),
            ("Images", "*.jpg *.jpeg *.png *.bmp *.gif *.tiff *.tif *.webp"),
            ("Word", "*.docx"),
            ("All", "*.*"),
        ]
        sel = filedialog.askopenfilenames(title="Select files to merge", filetypes=ft)
        if sel:
            self._add_paths(sel)

    def _add_paths(self, paths):
        skipped = []
        for p in paths:
            p = str(p).strip()
            if not p or not os.path.isfile(p):
                continue
            ext = Path(p).suffix.lower()
            if ext not in ALL_SUPPORTED:
                skipped.append(os.path.basename(p))
                continue
            if ext in DOCX_EXTS and not HAS_DOCX:
                skipped.append(f"{os.path.basename(p)} (docx2pdf missing)")
                continue
            self.files.append(p)

        if skipped:
            messagebox.showwarning("Skipped",
                                   "Unsupported / missing converter:\n" + "\n".join(skipped))
        self._refresh()

    # ---- Thumbnail cache ---------------------------------------------------

    def _get_thumb(self, filepath: str) -> ctk.CTkImage | None:
        if filepath not in self._thumb_cache:
            pil = generate_thumbnail(filepath)
            if pil:
                self._thumb_cache[filepath] = ctk.CTkImage(
                    light_image=pil, dark_image=pil,
                    size=(THUMB_W, THUMB_H))
            else:
                self._thumb_cache[filepath] = None
        return self._thumb_cache[filepath]

    # ---- List rebuild (full) -----------------------------------------------

    def _refresh(self):
        for w in self._list.winfo_children():
            w.destroy()
        self._rows.clear()

        if not self.files:
            ctk.CTkLabel(self._list, text="No files added yet",
                         font=ctk.CTkFont(size=13), text_color="gray").pack(pady=30)
            self._cnt.configure(text="0 files")
            return

        n = len(self.files)
        self._cnt.configure(text=f"{n} file{'s' if n != 1 else ''}")

        for i, fp in enumerate(self.files):
            thumb = self._get_thumb(fp)
            row = FileRow(self._list, i, fp, thumb, on_remove=self._remove)
            row.pack(fill="x", pady=2, padx=2)
            self._rows.append(row)

            # bind drag events on the grip handle
            row.grip.bind("<ButtonPress-1>",
                          lambda e, r=row: self._row_drag_start(e, r))
            row.grip.bind("<B1-Motion>",
                          lambda e, r=row: self._row_drag_motion(e, r))
            row.grip.bind("<ButtonRelease-1>",
                          lambda e, r=row: self._row_drag_end(e, r))

    # ---- Drag-to-reorder (within list) -------------------------------------

    def _row_drag_start(self, event, row: FileRow):
        self._drag_idx = row.index
        row.set_highlight(True)

    def _row_drag_motion(self, event, _source_row: FileRow):
        if self._drag_idx is None:
            return

        y = event.y_root
        target = self._drag_idx

        for i, row in enumerate(self._rows):
            ry = row.winfo_rooty()
            rh = row.winfo_height()
            if ry <= y < ry + rh:
                target = i
                break
        else:
            # cursor above or below all rows
            if self._rows:
                if y < self._rows[0].winfo_rooty():
                    target = 0
                elif y >= self._rows[-1].winfo_rooty():
                    target = len(self._rows) - 1

        if target != self._drag_idx:
            # move item in both self.files and self._rows
            item = self.files.pop(self._drag_idx)
            self.files.insert(target, item)

            row_widget = self._rows.pop(self._drag_idx)
            self._rows.insert(target, row_widget)

            self._drag_idx = target
            self._repack_rows()

    def _row_drag_end(self, event, _source_row: FileRow):
        if self._drag_idx is not None and 0 <= self._drag_idx < len(self._rows):
            self._rows[self._drag_idx].set_highlight(False)
        self._drag_idx = None

    def _repack_rows(self):
        """Re-pack existing row widgets in their new order (no destroy/create)."""
        for row in self._rows:
            row.pack_forget()
        for i, row in enumerate(self._rows):
            row.index = i
            row.idx_lbl.configure(text=f"{i + 1}.")
            row.pack(fill="x", pady=2, padx=2)
            if i == self._drag_idx:
                row.set_highlight(True)
            else:
                row.set_highlight(False)

    # ---- List actions ------------------------------------------------------

    def _remove(self, idx):
        if 0 <= idx < len(self.files):
            self.files.pop(idx)
            self._refresh()

    def _clear(self):
        self.files.clear()
        self._thumb_cache.clear()
        self._refresh()
        self._prog.set(0)
        self._status.configure(text="Ready")

    # ---- Merge logic -------------------------------------------------------

    def _start_merge(self):
        if not self.files:
            messagebox.showwarning("No files", "Add at least one file first.")
            return

        out = filedialog.asksaveasfilename(
            title="Save merged PDF as",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if not out:
            return

        self._set_ui_busy(True)
        threading.Thread(target=self._merge, args=(out,), daemon=True).start()

    def _merge(self, output_path: str):
        try:
            total = len(self.files)
            converted: list[str] = []

            for i, fp in enumerate(self.files):
                ext = Path(fp).suffix.lower()
                name = os.path.basename(fp)
                self._set_status(f"Converting {name}  ({i + 1}/{total})")
                self._set_progress(i / total)

                if ext in PDF_EXTS:
                    converted.append(fp)
                elif ext in IMAGE_EXTS:
                    dst = os.path.join(self._tmp, f"img_{i}.pdf")
                    convert_image_to_pdf(fp, dst)
                    converted.append(dst)
                elif ext in DOCX_EXTS:
                    dst = os.path.join(self._tmp, f"doc_{i}.pdf")
                    convert_docx_to_pdf(fp, dst)
                    converted.append(dst)

            self._set_status("Merging…")
            self._set_progress(0.95)

            writer = PdfWriter()
            for pdf in converted:
                for page in PdfReader(pdf).pages:
                    writer.add_page(page)

            with open(output_path, "wb") as f:
                writer.write(f)

            self._set_progress(1.0)
            self._set_status(f"Saved → {os.path.basename(output_path)}")
            self.after(0, lambda: messagebox.showinfo(
                "Done", f"Merged {total} file(s) into:\n{output_path}"))

        except Exception as exc:
            self._set_status(f"Error: {exc}")
            self.after(0, lambda: messagebox.showerror("Error", str(exc)))
        finally:
            self.after(0, lambda: self._set_ui_busy(False))

    # ---- helpers -----------------------------------------------------------

    def _set_status(self, txt):
        self.after(0, lambda: self._status.configure(text=txt))

    def _set_progress(self, v):
        self.after(0, lambda: self._prog.set(v))

    def _set_ui_busy(self, busy):
        state = "disabled" if busy else "normal"
        label = "Merging…" if busy else "Merge & Save PDF"
        self._merge_btn.configure(state=state, text=label)
        self._add_btn.configure(state=state)
        self._clr_btn.configure(state=state)

    def _on_close(self):
        try:
            shutil.rmtree(self._tmp, ignore_errors=True)
        except Exception:
            pass
        self.destroy()


# ---------------------------------------------------------------------------

if __name__ == "__main__":
    app = PDFMergerApp()
    app.mainloop()
