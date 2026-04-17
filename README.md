# Convert & Compress PDF

A Windows desktop tool for batch-converting Office documents (Word, PowerPoint, Excel) to PDF and smartly compressing existing PDF files — all in a modern drag-and-drop GUI.

![Platform](https://img.shields.io/badge/platform-Windows-blue)
![Python](https://img.shields.io/badge/python-3.9%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

---

## Features

- **Batch conversion** — convert entire folder trees or hand-picked files in one click
- **Supported formats**: `.doc`, `.docx`, `.ppt`, `.pptx`, `.xls`, `.xlsx` → PDF
- **Smart PDF compression** — per-image pipeline that chooses the best codec automatically:
  | Image type | Codec |
  |---|---|
  | Pure black & white | JBIG2 lossless (`jbig2enc`) |
  | Grayscale | JPEG grayscale |
  | Light / full color | JPEG RGB (downsampled) |
  | Small color palette | PNG quantized (`pngquant`) |
  | Final pass | PyMuPDF garbage-collect + `qpdf` linearize |
- **Drag-and-drop** file/folder input
- **Parallel workers** — Word, PowerPoint, Excel, and PDF jobs run concurrently
- **White-text fix** — automatically converts white/hidden text to black before exporting Word → PDF
- **Advanced settings** — DPI targets, JPEG quality, linearization, and more
- **Portable `.exe`** — build once, run on any Windows machine without Python installed

---

## System Requirements

| Requirement | Notes |
|---|---|
| Windows 10/11 (64-bit) | COM automation requires Windows |
| Microsoft Word | Required for `.doc` / `.docx` conversion |
| Microsoft PowerPoint | Required for `.ppt` / `.pptx` conversion |
| Microsoft Excel | Required for `.xls` / `.xlsx` conversion |
| Ghostscript (`gswin64c` on PATH) | Required for legacy compression fallback |
| Python 3.9+ | Only needed to run from source |

---

## Quick Start (Portable EXE)

1. Download the latest release from the [Releases](../../releases) page.
2. Unzip and open the `DocxToPdfConverter/` folder.
3. Double-click **`DocxToPdfConverter.exe`**.
4. Drag files or folders onto the window — or use the browse buttons.
5. Choose an output folder and click **Convert**.

> The `tools/` folder (bundled inside the EXE directory) contains `jbig2.exe`, `pngquant.exe`, and `qpdf.exe`. Keep them alongside the executable.

---

## Run from Source

### 1. Clone the repo

```bash
git clone https://github.com/welcomyou/convert-compress-pdf.git
cd convert-compress-pdf
```

### 2. Create a virtual environment (recommended)

```bash
python -m venv .venv
.venv\Scripts\activate
```

### 3. Install Python dependencies

```bash
pip install -r requirements.txt
```

### 4. Place external tools

Download and put the following binaries into the `tools/` folder:

| Binary | Purpose | Download |
|---|---|---|
| `tools/jbig2.exe` | JBIG2 lossless encoder | [jbig2enc releases](https://github.com/agl/jbig2enc) |
| `tools/pngquant.exe` | PNG palette quantizer | [pngquant.org](https://pngquant.org) |
| `tools/qpdf/qpdf.exe` + DLLs | PDF linearizer | [qpdf releases](https://github.com/qpdf/qpdf/releases) |

Also install **Ghostscript** and make sure `gswin64c` is on your system PATH.

### 5. Launch the app

```bash
python convert.py
```

---

## Build Portable EXE

Run the included batch script — it installs dependencies, cleans previous builds, and invokes PyInstaller:

```bat
build_exe.bat
```

Output is placed in `dist\DocxToPdfConverter\`. Copy the whole folder to any Windows machine and run the `.exe`.

---

## Advanced Compression Settings

Click **Advanced Settings** in the app to tune the compression pipeline:

| Setting | Default | Description |
|---|---|---|
| Target DPI (color) | 150 | Downsample color images to this DPI |
| Target DPI (grayscale) | 150 | Downsample grayscale images to this DPI |
| JPEG quality (color) | 78 | JPEG quality for color images (1–95) |
| JPEG quality (grayscale) | 82 | JPEG quality for grayscale images (1–95) |
| Linearize (Fast Web View) | Off | Run `qpdf --linearize` as final pass |

---

## Project Structure

```
convert-compress-pdf/
├── convert.py              # Main GUI app + conversion workers
├── pdf_smart_compress.py   # Per-image PDF compression pipeline
├── DocxToPdfConverter.spec # PyInstaller build spec
├── build_exe.bat           # One-click build script
├── requirements.txt        # Python dependencies
└── tools/                  # External binaries (not committed — add manually)
    ├── jbig2.exe
    ├── pngquant.exe
    └── qpdf/
        └── qpdf.exe + DLLs
```

---

## Dependencies

```
comtypes       # Microsoft Office COM automation
tkinterdnd2    # Drag-and-drop support for tkinter
pymupdf        # PDF read/write (fitz)
Pillow         # Image processing
pywin32        # Windows API
pyinstaller    # Build portable EXE
tqdm           # Progress bars
```

---

## License

MIT
