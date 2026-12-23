"""Helpers shared by the converters: OCR and Markdown building blocks."""
import io
import os
import shutil

from PIL import Image
import pytesseract

TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
]


def _set_tesseract_path():
    if not shutil.which("tesseract"):
        for path in TESSERACT_PATHS:
            if os.path.isfile(path):
                pytesseract.pytesseract.tesseract_cmd = path
                return


_set_tesseract_path()


def ocr_image(img):
    """OCR a PIL image. Returns (text, note); note says why OCR could not run."""
    try:
        return pytesseract.image_to_string(img).strip(), ""
    except pytesseract.TesseractNotFoundError:
        return "", "_(OCR skipped: Tesseract not installed)_"
    except Exception:
        return "", "_(OCR failed)_"


def embedded_image_markdown(path: str, data: bytes) -> str:
    """Describe an image embedded in a document, including its OCR text."""
    ext = path.rsplit(".", 1)[-1] if "." in path else "unknown"
    md = f"**Image:** `{path}` ({len(data):,} bytes, {ext})"
    try:
        with Image.open(io.BytesIO(data)) as img:
            text, note = ocr_image(img)
    except Exception:
        text, note = "", "_(OCR skipped: unreadable image format)_"
    if text:
        md += f"\n\n**OCR Text:**\n\n{text}"
    elif note:
        md += f"\n\n{note}"
    return md


def markdown_table(rows) -> str:
    """Render rows of cell strings; the first row becomes the header."""
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    lines = []
    for i, row in enumerate(rows):
        cells = [" ".join(cell.split()).replace("|", "\\|") for cell in row]
        cells += [""] * (width - len(cells))
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * width) + " |")
    return "\n".join(lines)
