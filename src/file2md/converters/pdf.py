import fitz
from PIL import Image

from .common import ocr_image

OCR_DPI = 200


def _ocr_page(page) -> str:
    pix = page.get_pixmap(dpi=OCR_DPI, colorspace=fitz.csRGB, alpha=False)
    text, note = ocr_image(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    return text or note


def convert_pdf(filepath: str) -> str:
    parts = []
    with fitz.open(filepath) as doc:
        if doc.needs_pass:
            raise ValueError("PDF is password-protected")
        for page_num, page in enumerate(doc, 1):
            text = page.get_text("text").strip()
            # No text layer but visible content: most likely a scan
            if not text and (page.get_images() or page.get_drawings()):
                text = _ocr_page(page)
            if text:
                parts.append(f"## Page {page_num}\n\n{text}")
    return "\n\n---\n\n".join(parts)
