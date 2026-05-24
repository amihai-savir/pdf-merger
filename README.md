# PDF Merger

A desktop application that converts and merges various file types (PDFs, images, Word documents) into a single PDF.

## Features

- **Drag & drop** files onto the app (requires `tkinterdnd2`)
- **File picker** dialog as an alternative to drag & drop
- **Reorder** files with ▲ / ▼ buttons before merging
- **Auto-convert** supported formats to PDF before merging
- **Dark-themed** modern UI powered by CustomTkinter

## Supported File Types

| Type | Extensions |
|------|-----------|
| PDF | `.pdf` |
| Images | `.jpg` `.jpeg` `.png` `.bmp` `.gif` `.tiff` `.tif` `.webp` |
| Word | `.docx` (requires Microsoft Word installed) |

## Installation

```bash
pip install -r requirements.txt
```

### Dependencies

| Package | Purpose |
|---------|---------|
| `customtkinter` | Modern dark-themed desktop UI |
| `tkinterdnd2` | Native drag-and-drop support (optional) |
| `Pillow` | Image → PDF conversion |
| `pypdf` | PDF reading & merging |
| `docx2pdf` | DOCX → PDF conversion (needs MS Word) |

## Usage

```bash
python main.py
```

1. **Add files** – drag & drop onto the drop zone, or click **Add Files**
2. **Reorder** – use ▲ ▼ buttons to arrange the merge order
3. **Remove** – click ✕ to remove a file from the list
4. **Merge** – click **Merge & Save PDF**, choose the output location

## Notes

- DOCX conversion relies on `docx2pdf`, which requires **Microsoft Word** on Windows.
- If `tkinterdnd2` is not installed, drag & drop is disabled but the file picker works normally.
- Temporary conversion files are stored in a system temp directory and cleaned up on exit.
