# Radial File Converter

A lightweight, macOS-style translucent radial pie-menu utility for **Windows 11**. Select one or more files in File Explorer, hold **`Shift`**, and move your mouse or touchpad to summon a smooth 60 FPS Tangerine-accented conversion wheel right around your cursor—release **`Shift`** on any slice to convert, merge, or edit non-destructively in the background.

---

## Features & Supported Conversions

### Single-File Two-Way Conversions
- **Office ↔ PDF / Text / Slides:**
  - `Word (.doc, .docx)` → `PDF`, `TXT`
  - `PowerPoint (.ppt, .pptx)` → `PDF`, `JPG` (slides)
  - `Excel (.xls, .xlsx)` → `PDF`
  - `HTML (.html, .htm)` → `PDF`
- **PDF ↔ Documents / Images / Optimize / Edit:**
  - `PDF` → `DOCX` (Word), `PPTX` (PowerPoint), `XLSX` (Excel), `TXT`, `JPG`, `PDF/A`
  - **Optimize:** `Compress PDF`, `Repair PDF`, `OCR PDF` *(uses Tesseract if installed on `PATH`)*
  - **Organize & Edit (`ALL PDF TOOLS` Studio):** `Split PDF`, `Remove Pages`, `Extract Pages`, `Organize PDF` (reorder/rotate/delete), `Rotate PDF`, `Add Page Numbers`, `Add Watermark`, `Crop PDF` (interactive visual crop), `Edit PDF`, `PDF Forms`
- **Images ↔ Formats / Optimize / Crop:**
  - `PNG / JPG / WEBP / BMP / TIFF` → `PDF`, `PNG`, `JPG`, `WEBP`, `Compress`, `Scan to PDF`, and **Image Crop (`CROP IMG`)** with an interactive rubber-band cropper.

### Multi-File Operations
- **Images → PDF:** Select multiple images to **Merge to PDF**, **Scan to PDF**, batch-convert formats, or batch-compress.
- **PDFs → PDF:** Select multiple PDFs to **Merge PDFs**, batch-export to `JPG`/`TXT`, or batch-compress.

### Silent Background Tray Control
- Runs completely windowless (`pythonw.exe` via `run_silent.vbs`) with a Windows 11 system tray icon offering **Pause / Resume** and **Quit**.

---

## Installation & Setup

### 1. Install Dependencies
```powershell
pip install -r requirements.txt
```
*(Optional: Microsoft Office is used via COM for Word/PowerPoint/Excel conversions, and [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) on `PATH` enables `OCR PDF`.)*

### 2. Launch the App
- **Silent launch (recommended, zero console window):** Double-click `run_silent.vbs`
- **Direct windowless launch:** `pythonw.exe main.pyw`

### 3. Windows 11 Tips
- **Precision Touchpad Sensitivity:** If you use a laptop touchpad, `Shift + Mouse Move` may be ignored while typing/holding modifier keys unless palm rejection sensitivity is adjusted. Go to **Settings → Bluetooth & devices → Touchpad → Taps / Touchpad sensitivity** and set it to **Most sensitive**.
- **Auto-Start on Login (Task Scheduler):**
  1. Open **Task Scheduler** → **Create Basic Task...**
  2. Set trigger to **When I log on**.
  3. Set action to **Start a program** and point **Program/script** to `wscript.exe` with arguments `"<path-to-repo>\run_silent.vbs"`.

---

## Project Structure

```text
Radial Converter/
├── .gitignore
├── README.md
├── requirements.txt        # PyQt6, pynput, pywin32, Pillow, pymupdf, pdf2docx, python-docx, pystray
├── run_silent.vbs          # Hidden VBScript launcher (Scripting.FileSystemObject + window style 0)
├── main.pyw                # Windowless Qt entry point wiring hooks, wheel, and system tray
├── config.py               # Wheel dimensions, Tangerine RGBA palette, and extension-to-slice mappings
├── core/
│   ├── __init__.py
│   ├── hooks.py            # Global pynput listeners (Shift + Move / Release) & win32clipboard CF_HDROP grabber
│   └── converter.py        # Thread-safe conversions, COM Office exports, PDF tools, and image cropping
└── ui/
    ├── __init__.py
    ├── radial_wheel.py     # Frameless, translucent, always-on-top 60 FPS PyQt6 radial pie menu
    ├── dialogs.py          # Interactive CropDialog, OrganizePdfDialog, PdfFormsDialog, and PdfToolsDialog
    └── tray.py             # pystray system tray icon with Pause/Resume toggle and Quit action
```
