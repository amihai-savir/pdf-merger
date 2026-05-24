"""
PDF Merger - Desktop application to convert and merge various file types into a single PDF.
Supports: PDF, Images (JPG, PNG, BMP, GIF, TIFF, WEBP), DOCX
"""

import os
import sys
import shutil
import tempfile
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image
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

# ---------------------------------------------------------------------------
# Supported file extensions
# ---------------------------------------------------------------------------
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff', '.tif', '.webp'}
DOCX_EXTS = {'.docx'}
PDF_EXTS = {'.pdf'}
ALL_SUPPORTED = IMAGE_EXTS | DOCX_EXTS | PDF_EXTS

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
# UI – single file row
# ---------------------------------------------------------------------------

class FileRow(ctk.CTkFrame):
    """One row in the file list showing index, type badge, name, and action buttons."""

    _BADGE_COLORS = {"PDF": "#e74c3c", "Image": "#3498db", "DOCX": "#2ecc71"}

    def __init__(self, master, index: int, filepath: str,
                 on_up, on_down, on_remove, **kw):
        super().__init__(master, fg_color=("gray90", "gray17"), corner_radius=6, **kw)
        self.index = index
        self.filepath = filepath

        name = os.path.basename(filepath)
        ext = Path(filepath).suffix.lower()
        ftype = _type_label(ext)

        # index number
        ctk.CTkLabel(self, text=f"{index + 1}.", width=30,
                     font=ctk.CTkFont(size=13, weight="bold")).pack(side="left", padx=(10, 5))

        # type badge
        ctk.CTkLabel(self, text=ftype, width=55,
                     font=ctk.CTkFont(size=11),
                     fg_color=self._BADGE_COLORS.get(ftype, "#95a5a6"),
                     corner_radius=4, text_color="white").pack(side="left", padx=5)

        # filename (truncated if long)
        display = (name[:45] + '…') if len(name) > 46 else name
        ctk.CTkLabel(self, text=display, anchor="w",
                     font=ctk.CTkFont(size=13)).pack(side="left", padx=10, fill="x", expand=True)

        # action buttons
        bs = 28
        ctk.CTkButton(self, text="▲", width=bs, height=bs,
                      font=ctk.CTkFont(size=12),
                      command=lambda: on_up(self.index)).pack(side="left", padx=2)
        ctk.CTkButton(self, text="▼", width=bs, height=bs,
                      font=ctk.CTkFont(size=12),
                      command=lambda: on_down(self.index)).pack(side="left", padx=2)
        ctk.CTkButton(self, text="✕", width=bs, height=bs,
                      fg_color="#e74c3c", hover_color="#c0392b",
                      font=ctk.CTkFont(size=12),
                      command=lambda: on_remove(self.index)).pack(side="left", padx=(2, 10))


# ---------------------------------------------------------------------------
# Main application window
# ---------------------------------------------------------------------------

class PDFMergerApp(_AppBase):

    def __init__(self):
        super().__init__()

        self.title("PDF Merger")
        self.geometry("720x620")
        self.minsize(620, 500)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.files: list[str] = []
        self._tmp = tempfile.mkdtemp(prefix="pdfmerger_")

        self._build_ui()

        if HAS_DND:
            self._setup_dnd()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---- UI construction ---------------------------------------------------

    def _build_ui(self):
        # header
        ctk.CTkLabel(self, text="PDF Merger",
                     font=ctk.CTkFont(size=26, weight="bold")).pack(pady=(15, 2))
        ctk.CTkLabel(self, text="Convert & merge files into a single PDF",
                     font=ctk.CTkFont(size=13),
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

    # ---- Drag-and-drop -----------------------------------------------------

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

    def _refresh(self):
        for w in self._list.winfo_children():
            w.destroy()

        if not self.files:
            ctk.CTkLabel(self._list, text="No files added yet",
                         font=ctk.CTkFont(size=13), text_color="gray").pack(pady=30)
            self._cnt.configure(text="0 files")
            return

        self._cnt.configure(text=f"{len(self.files)} file{'s' if len(self.files) != 1 else ''}")
        for i, fp in enumerate(self.files):
            FileRow(self._list, i, fp,
                    on_up=self._move_up, on_down=self._move_down,
                    on_remove=self._remove).pack(fill="x", pady=2, padx=2)

    def _move_up(self, idx):
        if idx > 0:
            self.files[idx], self.files[idx - 1] = self.files[idx - 1], self.files[idx]
            self._refresh()

    def _move_down(self, idx):
        if idx < len(self.files) - 1:
            self.files[idx], self.files[idx + 1] = self.files[idx + 1], self.files[idx]
            self._refresh()

    def _remove(self, idx):
        if 0 <= idx < len(self.files):
            self.files.pop(idx)
            self._refresh()

    def _clear(self):
        self.files.clear()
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
