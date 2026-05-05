"""Configuration constants, Tangerine RGBA theme, and extension-to-slice mappings."""

import os

# Wheel geometry (pixels)
OUTER_RADIUS = 165
INNER_RADIUS = 48
DEADZONE_MAX = 220
MOVE_THRESHOLD = 4

# Tangerine-inspired RGBA color palette
SLICE_IDLE_BG = (28, 28, 34, 225)
SLICE_ACTIVE_BG = (255, 115, 29, 240)
SLICE_BORDER = (255, 145, 77, 110)
TEXT_IDLE = (240, 240, 245, 240)
TEXT_ACTIVE = (255, 255, 255, 255)
TRAY_COLOR = (255, 115, 29, 255)

# Supported file extension sets
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff", ".tif"}
WORD_EXTS = {".doc", ".docx"}
PPT_EXTS = {".ppt", ".pptx"}
EXCEL_EXTS = {".xls", ".xlsx"}
HTML_EXTS = {".html", ".htm"}
PDF_EXTS = {".pdf"}

SUPPORTED_EXTS = (
    IMAGE_EXTS | WORD_EXTS | PPT_EXTS | EXCEL_EXTS | HTML_EXTS | PDF_EXTS
)

# Single-file slice mappings
SINGLE_SLICES = {
    "word": ["TO PDF", "TO TXT"],
    "ppt": ["TO PDF", "TO JPG"],
    "excel": ["TO PDF"],
    "html": ["TO PDF"],
    "pdf": [
        "TO DOCX",
        "TO JPG",
        "COMPRESS",
        "SPLIT PDF",
        "ROTATE PDF",
        "CROP PDF",
        "WATERMARK",
        "ALL PDF TOOLS",
    ],
    "image": [
        "TO PDF",
        "CROP IMG",
        "SCAN TO PDF",
        "TO PNG",
        "TO JPG",
        "TO WEBP",
        "COMPRESS",
    ],
}

# Multi-file slice mappings
MULTI_IMAGE_SLICES = [
    "MERGE TO PDF",
    "SCAN TO PDF",
    "TO PNG",
    "TO JPG",
    "TO WEBP",
    "COMPRESS",
]
MULTI_PDF_SLICES = [
    "MERGE PDFS",
    "COMPRESS",
    "TO JPG",
    "TO TXT",
    "ALL PDF TOOLS",
]
MULTI_PDF_CONVERTIBLE_EXTS = (
    WORD_EXTS | PPT_EXTS | EXCEL_EXTS | HTML_EXTS | IMAGE_EXTS
)


def get_slices_for_files(file_paths: list[str]) -> list[str]:
    """Return radial slice action labels for single or multi-file selections."""
    valid = [
        p
        for p in file_paths
        if p and os.path.isfile(p) and os.path.splitext(p)[1].lower() in SUPPORTED_EXTS
    ]
    if not valid:
        return []

    if len(valid) == 1:
        ext = os.path.splitext(valid[0])[1].lower()
        if ext in WORD_EXTS:
            return list(SINGLE_SLICES["word"])
        if ext in PPT_EXTS:
            return list(SINGLE_SLICES["ppt"])
        if ext in EXCEL_EXTS:
            return list(SINGLE_SLICES["excel"])
        if ext in HTML_EXTS:
            return list(SINGLE_SLICES["html"])
        if ext in PDF_EXTS:
            return list(SINGLE_SLICES["pdf"])
        if ext in IMAGE_EXTS:
            return list(SINGLE_SLICES["image"])
        return []

    exts = {os.path.splitext(p)[1].lower() for p in valid}
    if exts <= IMAGE_EXTS:
        return list(MULTI_IMAGE_SLICES)
    if exts <= PDF_EXTS:
        return list(MULTI_PDF_SLICES)
    if exts <= MULTI_PDF_CONVERTIBLE_EXTS:
        return ["TO PDF"]
    return []
