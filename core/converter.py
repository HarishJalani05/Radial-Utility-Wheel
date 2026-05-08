"""Thread-safe file conversion, PDF organization/editing, and image cropping engine."""

from __future__ import annotations

import os
import shutil
import tempfile

import fitz  # PyMuPDF
from docx import Document
from pdf2docx import Converter as Pdf2DocxConverter
from PIL import Image, ImageEnhance, ImageOps
import pythoncom
import win32com.client

from config import EXCEL_EXTS, HTML_EXTS, IMAGE_EXTS, PDF_EXTS, PPT_EXTS, WORD_EXTS


def _unique_path(path: str) -> str:
    """Return a non-destructive output path that never overwrites an existing file."""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    idx = 1
    while os.path.exists(f"{base}_{idx}{ext}"):
        idx += 1
    return f"{base}_{idx}{ext}"


def _to_rgb(img: Image.Image) -> Image.Image:
    """Convert RGBA/P/non-RGB images cleanly to RGB."""
    if img.mode == "RGB":
        return img
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return img.convert("RGB")


# ---------------------------------------------------------------------------
# Office & HTML -> PDF / TXT / Slides
# ---------------------------------------------------------------------------

def _word_to_pdf(src: str, dst: str) -> str:
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(src), ReadOnly=True)
        doc.SaveAs(os.path.abspath(dst), FileFormat=17)
        return dst
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _word_to_txt(src: str, dst: str) -> str:
    ext = os.path.splitext(src)[1].lower()
    if ext == ".docx":
        doc = Document(src)
        text = "\n".join(p.text for p in doc.paragraphs)
        with open(dst, "w", encoding="utf-8") as fh:
            fh.write(text)
        return dst

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(src), ReadOnly=True)
        doc.SaveAs(os.path.abspath(dst), FileFormat=2)
        return dst
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _ppt_export(src: str, dst: str, file_format: int) -> str:
    pythoncom.CoInitialize()
    ppt = None
    pres = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        pres = ppt.Presentations.Open(
            os.path.abspath(src), ReadOnly=True, Untitled=False, WithWindow=False
        )
        pres.SaveAs(os.path.abspath(dst), FileFormat=file_format)
        return dst
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _excel_to_pdf(src: str, dst: str) -> str:
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(os.path.abspath(src), ReadOnly=True)
        wb.ExportAsFixedFormat(0, os.path.abspath(dst))
        return dst
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _html_to_pdf(src: str, dst: str) -> str:
    with open(src, "r", encoding="utf-8", errors="replace") as fh:
        html_content = fh.read()
    mediabox = fitz.paper_rect("a4")
    where = mediabox + (36, 36, -36, -36)
    story = fitz.Story(html=html_content)
    writer = fitz.DocumentWriter(dst)
    try:
        more = 1
        while more:
            dev = writer.begin_page(mediabox)
            more, _ = story.place(where)
            story.draw(dev, None)
            writer.end_page()
    finally:
        writer.close()
    return dst


# ---------------------------------------------------------------------------
# PDF -> DOCX / PPTX / XLSX / TXT / JPG / PDF/A / Compress / Repair / OCR
# ---------------------------------------------------------------------------

def _pdf_to_docx(src: str, dst: str) -> str:
    cv = Pdf2DocxConverter(src)
    try:
        cv.convert(dst)
    finally:
        cv.close()
    return dst


def _pdf_to_pptx(src: str, dst: str) -> str:
    tmp_dir = tempfile.mkdtemp(prefix="rc_pptx_")
    slide_imgs: list[str] = []
    doc = fitz.open(src)
    try:
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=150, alpha=False)
            img_path = os.path.join(tmp_dir, f"slide_{idx}.png")
            pix.save(img_path)
            slide_imgs.append(img_path)
    finally:
        doc.close()

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        pres = ppt.Presentations.Add(WithWindow=False)
        sw = pres.PageSetup.SlideWidth
        sh = pres.PageSetup.SlideHeight
        for idx, img_path in enumerate(slide_imgs, start=1):
            slide = pres.Slides.Add(idx, 12)  # ppLayoutBlank = 12
            slide.Shapes.AddPicture(
                os.path.abspath(img_path),
                LinkToFile=False,
                SaveWithDocument=True,
                Left=0,
                Top=0,
                Width=sw,
                Height=sh,
            )
        pres.SaveAs(os.path.abspath(dst))
        return dst
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _pdf_to_xlsx(src: str, dst: str) -> str:
    doc = fitz.open(src)
    sheets_data: list[tuple[str, list[list[str]]]] = []
    try:
        for idx, page in enumerate(doc, start=1):
            rows: list[list[str]] = []
            try:
                tables = page.find_tables()
                for tbl in tables:
                    for row in tbl.extract():
                        rows.append([cell or "" for cell in row])
            except Exception:
                pass
            if not rows:
                for line in page.get_text("text").splitlines():
                    if line.strip():
                        rows.append([line])
            sheets_data.append((f"Page_{idx}", rows))
    finally:
        doc.close()

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Add()
        for s_idx, (title, rows) in enumerate(sheets_data):
            ws = wb.Worksheets(1) if s_idx == 0 else wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            ws.Name = title[:31]
            for r_idx, row in enumerate(rows, start=1):
                for c_idx, val in enumerate(row, start=1):
                    ws.Cells(r_idx, c_idx).Value = val
        wb.SaveAs(os.path.abspath(dst), FileFormat=51)  # xlOpenXMLWorkbook = 51
        return dst
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _pdf_to_txt(src: str, dst: str) -> str:
    doc = fitz.open(src)
    try:
        text = "\n\n".join(page.get_text("text") for page in doc)
    finally:
        doc.close()
    with open(dst, "w", encoding="utf-8") as fh:
        fh.write(text)
    return dst


def _pdf_to_jpg(src: str) -> list[str]:
    base = os.path.splitext(src)[0]
    outputs: list[str] = []
    doc = fitz.open(src)
    try:
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=150, alpha=False)
            out_path = _unique_path(f"{base}_page_{idx}.jpg")
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img.save(out_path, "JPEG", quality=92, optimize=True)
            outputs.append(out_path)
    finally:
        doc.close()
    return outputs


def _compress_pdf(src: str, dst: str) -> str:
    doc = fitz.open(src)
    try:
        doc.save(dst, garbage=4, deflate=True)
    finally:
        doc.close()
    return dst


def _repair_pdf(src: str, dst: str) -> str:
    doc = fitz.open(src)
    try:
        doc.save(dst, garbage=4, clean=True, deflate=True)
    finally:
        doc.close()
    return dst


def _pdf_to_pdfa(src: str, dst: str) -> str:
    doc = fitz.open(src)
    try:
        doc.set_metadata(
            {
                **doc.metadata,
                "title": doc.metadata.get("title") or os.path.basename(src),
                "producer": "Radial Converter PDF/A",
            }
        )
        doc.set_xml_metadata(
            '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>'
            '<x:xmpmeta xmlns:x="adobe:ns:meta/">'
            '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            '<rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">'
            "<pdfaid:part>2</pdfaid:part><pdfaid:conformance>B</pdfaid:conformance>"
            "</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end=\"w\"?>"
        )
        doc.save(dst, garbage=4, clean=True, deflate=True)
    finally:
        doc.close()
    return dst


def _ocr_pdf(src: str, dst: str) -> str:
    if shutil.which("tesseract") is None:
        raise RuntimeError(
            "Tesseract OCR is not installed or not on PATH. Install Tesseract OCR to use OCR PDF."
        )
    doc = fitz.open(src)
    out_pdf = fitz.open()
    try:
        for page in doc:
            pix = page.get_pixmap(dpi=200, alpha=False)
            ocr_bytes = pix.pdfocr_tobytes()
            with fitz.open("pdf", ocr_bytes) as ocr_page_pdf:
                out_pdf.insert_pdf(ocr_page_pdf)
        out_pdf.save(dst, deflate=True)
    finally:
        out_pdf.close()
        doc.close()
    return dst


# ---------------------------------------------------------------------------
# PDF Organization & Editing
# ---------------------------------------------------------------------------

def _split_pdf(src: str) -> list[str]:
    base = os.path.splitext(src)[0]
    outputs: list[str] = []
    doc = fitz.open(src)
    try:
        for idx in range(len(doc)):
            single = fitz.open()
            try:
                single.insert_pdf(doc, from_page=idx, to_page=idx)
                out_path = _unique_path(f"{base}_page_{idx + 1}.pdf")
                single.save(out_path)
                outputs.append(out_path)
            finally:
                single.close()
    finally:
        doc.close()
    return outputs


def remove_pdf_pages(src: str, pages_1based: list[int]) -> str:
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_removed.pdf")
    to_delete = {p - 1 for p in pages_1based}
    doc = fitz.open(src)
    try:
        keep = [i for i in range(len(doc)) if i not in to_delete]
        if not keep:
            raise ValueError("Cannot remove all pages from the PDF.")
        doc.select(keep)
        doc.save(dst)
    finally:
        doc.close()
    return dst


def extract_pdf_pages(src: str, pages_1based: list[int]) -> str:
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_extracted.pdf")
    to_keep = [p - 1 for p in pages_1based]
    doc = fitz.open(src)
    try:
        valid = [i for i in to_keep if 0 <= i < len(doc)]
        if not valid:
            raise ValueError("No valid pages selected for extraction.")
        doc.select(valid)
        doc.save(dst)
    finally:
        doc.close()
    return dst


def organize_pdf_pages(src: str, page_specs: list[tuple[int, int]]) -> str:
    """Reorder and rotate PDF pages. page_specs is list of (0-based page_idx, rotation_deg)."""
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_organized.pdf")
    src_doc = fitz.open(src)
    out_doc = fitz.open()
    try:
        for page_idx, rot in page_specs:
            out_doc.insert_pdf(src_doc, from_page=page_idx, to_page=page_idx)
            if rot % 360 != 0:
                p = out_doc[-1]
                p.set_rotation((p.rotation + rot) % 360)
        out_doc.save(dst)
    finally:
        out_doc.close()
        src_doc.close()
    return dst


def _rotate_pdf(src: str, dst: str, angle: int = 90) -> str:
    doc = fitz.open(src)
    try:
        for page in doc:
            page.set_rotation((page.rotation + angle) % 360)
        doc.save(dst)
    finally:
        doc.close()
    return dst


def _add_page_numbers(src: str, dst: str) -> str:
    doc = fitz.open(src)
    try:
        total = len(doc)
        for idx, page in enumerate(doc, start=1):
            rect = page.rect
            box = fitz.Rect(0, rect.height - 34, rect.width, rect.height - 12)
            page.insert_textbox(
                box,
                f"Page {idx} of {total}",
                fontsize=10,
                fontname="helv",
                color=(0.35, 0.35, 0.35),
                align=fitz.TEXT_ALIGN_CENTER,
            )
        doc.save(dst)
    finally:
        doc.close()
    return dst


def add_pdf_watermark(src: str, text: str) -> str:
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_watermarked.pdf")
    doc = fitz.open(src)
    try:
        for page in doc:
            rect = page.rect
            center = fitz.Point(rect.width / 2, rect.height / 2)
            tw = fitz.TextWriter(rect)
            tw.append(
                fitz.Point(rect.width * 0.15, rect.height * 0.55),
                text,
                fontsize=44,
            )
            tw.write_text(
                page,
                color=(0.55, 0.55, 0.55),
                opacity=0.28,
                morph=(center, fitz.Matrix(-35)),
            )
        doc.save(dst)
    finally:
        doc.close()
    return dst


def crop_pdf_pages(src: str, norm_rect: tuple[float, float, float, float]) -> str:
    """Crop all PDF pages using normalized (x0, y0, x1, y1) coordinates in [0, 1]."""
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_cropped.pdf")
    nx0, ny0, nx1, ny1 = norm_rect
    doc = fitz.open(src)
    try:
        for page in doc:
            r = page.rect
            crop = fitz.Rect(
                r.x0 + nx0 * r.width,
                r.y0 + ny0 * r.height,
                r.x0 + nx1 * r.width,
                r.y0 + ny1 * r.height,
            )
            page.set_cropbox(crop)
        doc.save(dst)
    finally:
        doc.close()
    return dst


def add_pdf_text_annotation(
    src: str, page_1based: int, text: str, norm_x: float, norm_y: float
) -> str:
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_edited.pdf")
    doc = fitz.open(src)
    try:
        idx = max(0, min(len(doc) - 1, page_1based - 1))
        page = doc[idx]
        r = page.rect
        pt = fitz.Point(r.x0 + norm_x * r.width, r.y0 + norm_y * r.height)
        page.insert_text(pt, text, fontsize=14, color=(0.1, 0.1, 0.1))
        doc.save(dst)
    finally:
        doc.close()
    return dst


def get_pdf_form_fields(src: str) -> list[tuple[int, str, str]]:
    """Return list of (page_1based, field_name, current_value) for PDF widgets."""
    fields: list[tuple[int, str, str]] = []
    doc = fitz.open(src)
    try:
        for idx, page in enumerate(doc, start=1):
            for widget in page.widgets():
                name = widget.field_name or f"field_{len(fields) + 1}"
                val = str(widget.field_value or "")
                fields.append((idx, name, val))
    finally:
        doc.close()
    return fields


def fill_pdf_form_fields(src: str, values: dict[str, str]) -> str:
    base = os.path.splitext(src)[0]
    dst = _unique_path(f"{base}_filled.pdf")
    doc = fitz.open(src)
    try:
        for page in doc:
            for widget in page.widgets():
                if widget.field_name in values:
                    widget.field_value = values[widget.field_name]
                    widget.update()
        doc.save(dst)
    finally:
        doc.close()
    return dst


# ---------------------------------------------------------------------------
# Images -> PDF / PNG / JPG / WEBP / Compress / Crop / Scan
# ---------------------------------------------------------------------------

def crop_image_file(src: str, box: tuple[int, int, int, int]) -> str:
    """Crop an image to pixel box (left, top, right, bottom) and save non-destructively."""
    base, ext = os.path.splitext(src)
    ext_l = ext.lower()
    dst = _unique_path(f"{base}_cropped{ext_l}")
    with Image.open(src) as img:
        cropped = img.crop(box)
        if ext_l in (".jpg", ".jpeg"):
            _to_rgb(cropped).save(dst, "JPEG", quality=92, optimize=True)
        elif ext_l == ".webp":
            cropped.save(dst, "WEBP", quality=90, method=6)
        elif ext_l == ".png":
            cropped.save(dst, "PNG", optimize=True)
        else:
            cropped.save(dst)
    return dst


def _enhance_scan(img: Image.Image) -> Image.Image:
    gray = ImageOps.grayscale(_to_rgb(img))
    auto = ImageOps.autocontrast(gray, cutoff=2)
    enhanced = ImageEnhance.Contrast(auto).enhance(1.6)
    return enhanced.convert("RGB")


def _scan_to_pdf(paths: list[str]) -> str:
    first_dir = os.path.dirname(paths[0])
    base = os.path.splitext(os.path.basename(paths[0]))[0]
    name = f"{base}_scanned.pdf" if len(paths) == 1 else "scanned_document.pdf"
    dst = _unique_path(os.path.join(first_dir, name))
    scanned_pages: list[Image.Image] = []
    try:
        for path in paths:
            ext = os.path.splitext(path)[1].lower()
            if ext in PDF_EXTS:
                doc = fitz.open(path)
                try:
                    for page in doc:
                        pix = page.get_pixmap(dpi=150, alpha=False)
                        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        scanned_pages.append(_enhance_scan(im))
                finally:
                    doc.close()
            else:
                with Image.open(path) as im:
                    scanned_pages.append(_enhance_scan(im))
        if not scanned_pages:
            raise ValueError("No pages to scan.")
        scanned_pages[0].save(
            dst, "PDF", resolution=150.0, save_all=True, append_images=scanned_pages[1:]
        )
    finally:
        for p in scanned_pages:
            p.close()
    return dst


def _convert_image(src: str, action: str) -> str:
    base, ext = os.path.splitext(src)
    with Image.open(src) as img:
        if action == "TO PDF":
            dst = _unique_path(f"{base}_converted.pdf")
            _to_rgb(img).save(dst, "PDF", resolution=100.0)
            return dst
        if action == "TO PNG":
            dst = _unique_path(f"{base}_converted.png")
            img.save(dst, "PNG", optimize=True)
            return dst
        if action == "TO JPG":
            dst = _unique_path(f"{base}_converted.jpg")
            _to_rgb(img).save(dst, "JPEG", quality=92, optimize=True)
            return dst
        if action == "TO WEBP":
            dst = _unique_path(f"{base}_converted.webp")
            img.save(dst, "WEBP", quality=90, method=6)
            return dst
        if action == "COMPRESS":
            ext_l = ext.lower()
            if ext_l in (".jpg", ".jpeg", ".bmp", ".tiff", ".tif"):
                dst = _unique_path(f"{base}_compressed.jpg")
                _to_rgb(img).save(dst, "JPEG", quality=60, optimize=True)
            elif ext_l == ".webp":
                dst = _unique_path(f"{base}_compressed.webp")
                img.save(dst, "WEBP", quality=60, method=6)
            else:
                dst = _unique_path(f"{base}_compressed.png")
                img.save(dst, "PNG", optimize=True, compress_level=9)
            return dst
    raise ValueError(f"Unsupported image action: {action}")


def _merge_images_to_pdf(paths: list[str]) -> str:
    src_dir = os.path.dirname(paths[0])
    dst = _unique_path(os.path.join(src_dir, "merged_images.pdf"))
    rgb_pages: list[Image.Image] = []
    try:
        for path in paths:
            with Image.open(path) as img:
                rgb_pages.append(_to_rgb(img).copy())
        if not rgb_pages:
            raise ValueError("No images provided for merging.")
        rgb_pages[0].save(
            dst, "PDF", resolution=100.0, save_all=True, append_images=rgb_pages[1:]
        )
    finally:
        for page in rgb_pages:
            page.close()
    return dst


def _merge_pdfs(paths: list[str]) -> str:
    src_dir = os.path.dirname(paths[0])
    dst = _unique_path(os.path.join(src_dir, "merged_documents.pdf"))
    merged = fitz.open()
    try:
        for path in paths:
            with fitz.open(path) as src_pdf:
                merged.insert_pdf(src_pdf)
        merged.save(dst)
    finally:
        merged.close()
    return dst


# ---------------------------------------------------------------------------
# Unified Dispatch
# ---------------------------------------------------------------------------

def convert_files(file_paths: list[str], action: str) -> list[str]:
    """Execute the selected non-interactive conversion or merge action."""
    if not file_paths:
        return []

    outputs: list[str] = []

    if action == "MERGE TO PDF":
        outputs.append(_merge_images_to_pdf(file_paths))
        return outputs

    if action == "MERGE PDFS":
        outputs.append(_merge_pdfs(file_paths))
        return outputs

    if action == "SCAN TO PDF":
        outputs.append(_scan_to_pdf(file_paths))
        return outputs

    for path in file_paths:
        base, ext = os.path.splitext(path)
        ext = ext.lower()

        if ext in WORD_EXTS:
            if action == "TO PDF":
                outputs.append(_word_to_pdf(path, _unique_path(f"{base}_converted.pdf")))
            elif action == "TO TXT":
                outputs.append(_word_to_txt(path, _unique_path(f"{base}_converted.txt")))

        elif ext in PPT_EXTS:
            if action == "TO PDF":
                outputs.append(_ppt_export(path, _unique_path(f"{base}_converted.pdf"), 32))
            elif action == "TO JPG":
                outputs.append(_ppt_export(path, _unique_path(f"{base}_slides"), 17))

        elif ext in EXCEL_EXTS:
            if action == "TO PDF":
                outputs.append(_excel_to_pdf(path, _unique_path(f"{base}_converted.pdf")))

        elif ext in HTML_EXTS:
            if action == "TO PDF":
                outputs.append(_html_to_pdf(path, _unique_path(f"{base}_converted.pdf")))

        elif ext in PDF_EXTS:
            if action == "TO DOCX":
                outputs.append(_pdf_to_docx(path, _unique_path(f"{base}_converted.docx")))
            elif action == "TO PPTX":
                outputs.append(_pdf_to_pptx(path, _unique_path(f"{base}_converted.pptx")))
            elif action == "TO XLSX":
                outputs.append(_pdf_to_xlsx(path, _unique_path(f"{base}_converted.xlsx")))
            elif action == "TO TXT":
                outputs.append(_pdf_to_txt(path, _unique_path(f"{base}_converted.txt")))
            elif action == "TO JPG":
                outputs.extend(_pdf_to_jpg(path))
            elif action == "TO PDFA":
                outputs.append(_pdf_to_pdfa(path, _unique_path(f"{base}_pdfa.pdf")))
            elif action == "COMPRESS":
                outputs.append(_compress_pdf(path, _unique_path(f"{base}_compressed.pdf")))
            elif action == "REPAIR PDF":
                outputs.append(_repair_pdf(path, _unique_path(f"{base}_repaired.pdf")))
            elif action == "OCR PDF":
                outputs.append(_ocr_pdf(path, _unique_path(f"{base}_ocr.pdf")))
            elif action == "SPLIT PDF":
                outputs.extend(_split_pdf(path))
            elif action == "ROTATE PDF":
                outputs.append(_rotate_pdf(path, _unique_path(f"{base}_rotated.pdf"), 90))
            elif action == "ADD PAGE NUMBERS":
                outputs.append(_add_page_numbers(path, _unique_path(f"{base}_numbered.pdf")))

        elif ext in IMAGE_EXTS:
            outputs.append(_convert_image(path, action))

    return outputs
