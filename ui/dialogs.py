"""Interactive PyQt6 dialogs for Image/PDF cropping, PDF organization, editing, and full PDF tool palette."""

from __future__ import annotations

import os
import threading

import fitz
from PIL import Image
from PyQt6.QtCore import QPoint, QRect, Qt
from PyQt6.QtGui import QColor, QFont, QImage, QPainter, QPen, QPixmap
from PyQt6.QtWidgets import (
    QDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from core.converter import (
    add_pdf_text_annotation,
    add_pdf_watermark,
    convert_files,
    crop_image_file,
    crop_pdf_pages,
    extract_pdf_pages,
    fill_pdf_form_fields,
    get_pdf_form_fields,
    organize_pdf_pages,
    remove_pdf_pages,
)

_DARK_STYLE = """
QDialog {
    background-color: #18181f;
    color: #f0f0f5;
    font-family: "Segoe UI";
}
QGroupBox {
    border: 1px solid rgba(255, 145, 77, 0.35);
    border-radius: 6px;
    margin-top: 10px;
    padding-top: 12px;
    font-weight: bold;
    color: #ff8c42;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 4px;
}
QPushButton {
    background-color: #262630;
    color: #f0f0f5;
    border: 1px solid rgba(255, 145, 77, 0.3);
    border-radius: 5px;
    padding: 6px 12px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #ff731d;
    color: #ffffff;
    border-color: #ff731d;
}
QLineEdit, QListWidget {
    background-color: #20202a;
    color: #f0f0f5;
    border: 1px solid #3a3a4a;
    border-radius: 4px;
    padding: 4px;
}
QLabel {
    color: #e4e4ec;
}
"""


def _parse_page_ranges(spec: str, max_pages: int) -> list[int]:
    """Parse '1, 3-5' into sorted unique 1-based page numbers."""
    pages: list[int] = []
    seen: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a_s, b_s = part.split("-", 1)
            a, b = int(a_s.strip()), int(b_s.strip())
            lo, hi = min(a, b), max(a, b)
            for p in range(max(1, lo), min(max_pages, hi) + 1):
                if p not in seen:
                    seen.add(p)
                    pages.append(p)
        else:
            p = int(part)
            if 1 <= p <= max_pages and p not in seen:
                seen.add(p)
                pages.append(p)
    return pages


class _CropCanvas(QLabel):
    """Interactive rubber-band crop canvas."""

    def __init__(self, pixmap: QPixmap) -> None:
        super().__init__()
        self._base_pixmap = pixmap
        self._dragging = False
        self._origin = QPoint()
        self._selection = QRect()
        self.setFixedSize(pixmap.size())
        self.setCursor(Qt.CursorShape.CrossCursor)

    def selection_rect(self) -> QRect:
        return self._selection.normalized()

    def clear_selection(self) -> None:
        self._selection = QRect()
        self.update()

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self._dragging = True
            self._origin = event.pos()
            self._selection = QRect(self._origin, self._origin)
            self.update()

    def mouseMoveEvent(self, event) -> None:  # noqa: N802
        if self._dragging:
            pt = event.pos()
            clamped = QPoint(
                max(0, min(self.width(), pt.x())),
                max(0, min(self.height(), pt.y())),
            )
            self._selection = QRect(self._origin, clamped).normalized()
            self.update()

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton and self._dragging:
            self._dragging = False
            self.update()

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.drawPixmap(0, 0, self._base_pixmap)

        sel = self.selection_rect()
        if sel.width() > 2 and sel.height() > 2:
            # Dim outside selection
            dim = QColor(0, 0, 0, 140)
            painter.fillRect(0, 0, self.width(), sel.top(), dim)
            painter.fillRect(0, sel.bottom() + 1, self.width(), self.height() - sel.bottom() - 1, dim)
            painter.fillRect(0, sel.top(), sel.left(), sel.height(), dim)
            painter.fillRect(sel.right() + 1, sel.top(), self.width() - sel.right() - 1, sel.height(), dim)

            painter.setPen(QPen(QColor(255, 115, 29, 255), 2))
            painter.drawRect(sel)

            painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
            painter.setPen(QColor(255, 255, 255, 245))
            painter.drawText(
                sel.left() + 4,
                max(14, sel.top() - 4),
                f"{sel.width()} x {sel.height()}",
            )
        painter.end()


class CropDialog(QDialog):
    """Interactive crop dialog for both images (CROP IMG) and PDFs (CROP PDF)."""

    def __init__(self, file_path: str, is_pdf: bool = False, parent=None) -> None:
        super().__init__(parent)
        self._file_path = file_path
        self._is_pdf = is_pdf
        self.setStyleSheet(_DARK_STYLE)
        self.setWindowTitle(f"Crop {'PDF' if is_pdf else 'Image'} — {os.path.basename(file_path)}")

        if is_pdf:
            doc = fitz.open(file_path)
            try:
                pix = doc[0].get_pixmap(dpi=120, alpha=False)
                qimg = QImage(
                    pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888
                ).copy()
                orig_pixmap = QPixmap.fromImage(qimg)
                self._orig_w, self._orig_h = pix.width, pix.height
            finally:
                doc.close()
        else:
            with Image.open(file_path) as im:
                self._orig_w, self._orig_h = im.size
            orig_pixmap = QPixmap(file_path)

        max_w, max_h = 860, 620
        scaled = orig_pixmap.scaled(
            max_w, max_h, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
        )
        self._disp_w = max(1, scaled.width())
        self._disp_h = max(1, scaled.height())

        self._canvas = _CropCanvas(scaled)

        info = QLabel("Drag on the preview to select the crop area, then click Crop & Save.")
        reset_btn = QPushButton("Reset")
        save_btn = QPushButton("Crop && Save")
        cancel_btn = QPushButton("Cancel")

        reset_btn.clicked.connect(self._canvas.clear_selection)
        save_btn.clicked.connect(self._apply_crop)
        cancel_btn.clicked.connect(self.reject)

        btn_row = QHBoxLayout()
        btn_row.addWidget(reset_btn)
        btn_row.addStretch()
        btn_row.addWidget(cancel_btn)
        btn_row.addWidget(save_btn)

        layout = QVBoxLayout(self)
        layout.addWidget(info)
        layout.addWidget(self._canvas, alignment=Qt.AlignmentFlag.AlignCenter)
        layout.addLayout(btn_row)

    def _apply_crop(self) -> None:
        sel = self._canvas.selection_rect()
        if sel.width() < 5 or sel.height() < 5:
            QMessageBox.information(self, "Crop", "Please drag a crop rectangle first.")
            return

        nx0 = max(0.0, sel.left() / self._disp_w)
        ny0 = max(0.0, sel.top() / self._disp_h)
        nx1 = min(1.0, sel.right() / self._disp_w)
        ny1 = min(1.0, sel.bottom() / self._disp_h)

        if self._is_pdf:
            crop_pdf_pages(self._file_path, (nx0, ny0, nx1, ny1))
        else:
            box = (
                int(nx0 * self._orig_w),
                int(ny0 * self._orig_h),
                int(nx1 * self._orig_w),
                int(ny1 * self._orig_h),
            )
            crop_image_file(self._file_path, box)
        self.accept()


class OrganizePdfDialog(QDialog):
    """Interactive PDF page organizer (reorder, rotate, delete)."""

    def __init__(self, pdf_path: str, parent=None) -> None:
        super().__init__(parent)
        self._pdf_path = pdf_path
        self.setStyleSheet(_DARK_STYLE)
        self.setWindowTitle(f"Organize PDF — {os.path.basename(pdf_path)}")
        self.resize(440, 480)

        doc = fitz.open(pdf_path)
        self._pages: list[tuple[int, int]] = [(i, 0) for i in range(len(doc))]
        doc.close()

        self._list = QListWidget()
        self._refresh_list()

        up_btn = QPushButton("Move Up")
        down_btn = QPushButton("Move Down")
        rot_btn = QPushButton("Rotate +90°")
        del_btn = QPushButton("Delete Page")
        save_btn = QPushButton("Save Organized PDF")
        cancel_btn = QPushButton("Cancel")

        up_btn.clicked.connect(lambda: self._move(-1))
        down_btn.clicked.connect(lambda: self._move(1))
        rot_btn.clicked.connect(self._rotate)
        del_btn.clicked.connect(self._delete)
        save_btn.clicked.connect(self._save)
        cancel_btn.clicked.connect(self.reject)

        ctrl = QHBoxLayout()
        ctrl.addWidget(up_btn)
        ctrl.addWidget(down_btn)
        ctrl.addWidget(rot_btn)
        ctrl.addWidget(del_btn)

        bottom = QHBoxLayout()
        bottom.addStretch()
        bottom.addWidget(cancel_btn)
        bottom.addWidget(save_btn)

        layout = QVBoxLayout(self)
        layout.addWidget(self._list)
        layout.addLayout(ctrl)
        layout.addLayout(bottom)

    def _refresh_list(self, select_row: int = 0) -> None:
        self._list.clear()
        for idx, (orig_idx, rot) in enumerate(self._pages):
            suffix = f" (rotated {rot}°)" if rot % 360 else ""
            self._list.addItem(QListWidgetItem(f"Slot {idx + 1}: Original Page {orig_idx + 1}{suffix}"))
        if self._pages:
            self._list.setCurrentRow(max(0, min(len(self._pages) - 1, select_row)))

    def _move(self, delta: int) -> None:
        row = self._list.currentRow()
        target = row + delta
        if 0 <= row < len(self._pages) and 0 <= target < len(self._pages):
            self._pages[row], self._pages[target] = self._pages[target], self._pages[row]
            self._refresh_list(target)

    def _rotate(self) -> None:
        row = self._list.currentRow()
        if 0 <= row < len(self._pages):
            orig_idx, rot = self._pages[row]
            self._pages[row] = (orig_idx, (rot + 90) % 360)
            self._refresh_list(row)

    def _delete(self) -> None:
        row = self._list.currentRow()
        if len(self._pages) <= 1:
            QMessageBox.warning(self, "Organize PDF", "At least one page must remain.")
            return
        if 0 <= row < len(self._pages):
            self._pages.pop(row)
            self._refresh_list(row)

    def _save(self) -> None:
        organize_pdf_pages(self._pdf_path, self._pages)
        self.accept()


class PdfFormsDialog(QDialog):
    """Interactive dialog to fill AcroForm fields inside a PDF."""

    def __init__(self, pdf_path: str, parent=None) -> None:
        super().__init__(parent)
        self._pdf_path = pdf_path
        self.setStyleSheet(_DARK_STYLE)
        self.setWindowTitle(f"PDF Forms — {os.path.basename(pdf_path)}")
        self.resize(460, 420)

        fields = get_pdf_form_fields(pdf_path)
        self._inputs: dict[str, QLineEdit] = {}

        layout = QVBoxLayout(self)
        if not fields:
            layout.addWidget(QLabel("No fillable form fields were found in this PDF."))
            ok_btn = QPushButton("Close")
            ok_btn.clicked.connect(self.reject)
            layout.addWidget(ok_btn)
            return

        container = QWidget()
        form = QFormLayout(container)
        for page_num, name, val in fields:
            edit = QLineEdit(val)
            self._inputs[name] = edit
            form.addRow(f"P{page_num} • {name}:", edit)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(container)
        layout.addWidget(scroll)

        save_btn = QPushButton("Save Filled PDF")
        cancel_btn = QPushButton("Cancel")
        save_btn.clicked.connect(self._save)
        cancel_btn.clicked.connect(self.reject)

        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(cancel_btn)
        row.addWidget(save_btn)
        layout.addLayout(row)

    def _save(self) -> None:
        values = {name: edit.text() for name, edit in self._inputs.items()}
        fill_pdf_form_fields(self._pdf_path, values)
        self.accept()


class PdfToolsDialog(QDialog):
    """All-in-one PDF Studio palette matching Organize, Optimize, Convert, and Edit PDF."""

    def __init__(self, file_paths: list[str], parent=None) -> None:
        super().__init__(parent)
        self._files = list(file_paths)
        self.setStyleSheet(_DARK_STYLE)
        self.setWindowTitle("Radial Converter — PDF Studio")

        grid = QGridLayout(self)
        categories = [
            (
                "ORGANIZE PDF",
                [
                    ("Merge PDF", "MERGE PDFS"),
                    ("Split PDF", "SPLIT PDF"),
                    ("Remove pages", "REMOVE PAGES"),
                    ("Extract pages", "EXTRACT PAGES"),
                    ("Organize PDF", "ORGANIZE PDF"),
                    ("Scan to PDF", "SCAN TO PDF"),
                ],
            ),
            (
                "OPTIMIZE PDF",
                [
                    ("Compress PDF", "COMPRESS"),
                    ("Repair PDF", "REPAIR PDF"),
                    ("OCR PDF", "OCR PDF"),
                ],
            ),
            (
                "CONVERT FROM PDF",
                [
                    ("PDF to JPG", "TO JPG"),
                    ("PDF to WORD", "TO DOCX"),
                    ("PDF to POWERPOINT", "TO PPTX"),
                    ("PDF to EXCEL", "TO XLSX"),
                    ("PDF to TXT", "TO TXT"),
                    ("PDF to PDF/A", "TO PDFA"),
                ],
            ),
            (
                "EDIT PDF",
                [
                    ("Rotate PDF", "ROTATE PDF"),
                    ("Add page numbers", "ADD PAGE NUMBERS"),
                    ("Add watermark", "WATERMARK"),
                    ("Crop PDF", "CROP PDF"),
                    ("Edit PDF (Add Text)", "EDIT PDF"),
                    ("PDF Forms", "PDF FORMS"),
                ],
            ),
        ]

        for col, (title, items) in enumerate(categories):
            box = QGroupBox(title)
            vbox = QVBoxLayout(box)
            for label, action_id in items:
                btn = QPushButton(label)
                btn.clicked.connect(lambda _=False, act=action_id: self._run(act))
                vbox.addWidget(btn)
            vbox.addStretch()
            grid.addWidget(box, 0, col)

    def _run(self, action: str) -> None:
        self.accept()
        launch_action(self._files, action)


def _prompt_pages(pdf_path: str, title: str, prompt: str) -> list[int] | None:
    doc = fitz.open(pdf_path)
    total = len(doc)
    doc.close()
    text, ok = QInputDialog.getText(
        None, title, f"{prompt} (1 to {total}, e.g. 1, 3-5):"
    )
    if not ok or not text.strip():
        return None
    try:
        pages = _parse_page_ranges(text, total)
        if not pages:
            raise ValueError("No valid pages in range.")
        return pages
    except Exception as exc:
        QMessageBox.warning(None, title, str(exc))
        return None


def launch_action(file_paths: list[str], action: str) -> None:
    """Dispatch either an interactive Qt dialog or a background conversion thread."""
    if not file_paths:
        return

    first = file_paths[0]

    if action == "ALL PDF TOOLS":
        PdfToolsDialog(file_paths).exec()
        return

    if action == "CROP IMG":
        CropDialog(first, is_pdf=False).exec()
        return

    if action == "CROP PDF":
        CropDialog(first, is_pdf=True).exec()
        return

    if action == "ORGANIZE PDF":
        OrganizePdfDialog(first).exec()
        return

    if action == "REMOVE PAGES":
        pages = _prompt_pages(first, "Remove Pages", "Enter pages to remove")
        if pages:
            remove_pdf_pages(first, pages)
        return

    if action == "EXTRACT PAGES":
        pages = _prompt_pages(first, "Extract Pages", "Enter pages to extract")
        if pages:
            extract_pdf_pages(first, pages)
        return

    if action == "WATERMARK":
        text, ok = QInputDialog.getText(None, "Add Watermark", "Watermark text:")
        if ok and text.strip():
            add_pdf_watermark(first, text.strip())
        return

    if action == "EDIT PDF":
        text, ok = QInputDialog.getText(None, "Edit PDF", "Text to insert on Page 1:")
        if ok and text.strip():
            add_pdf_text_annotation(first, 1, text.strip(), 0.1, 0.15)
        return

    if action == "PDF FORMS":
        PdfFormsDialog(first).exec()
        return

    # Non-interactive conversions run in a daemon background thread
    threading.Thread(
        target=convert_files,
        args=(file_paths, action),
        daemon=True,
    ).start()
