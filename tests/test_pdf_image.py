import fitz
import pytest
from PIL import Image

from file2md.converter import convert


def test_pdf_text_scan_and_blank_pages(tmp_path, png):
    doc = fitz.open()
    doc.new_page().insert_text((50, 50), "hello")
    doc.new_page().insert_image((50, 50, 200, 100), filename=png)
    doc.new_page()
    path = str(tmp_path / "t.pdf")
    doc.save(path)
    assert convert(path) == "## Page 1\n\nhello\n\n---\n\n## Page 2\n\nOCRTEXT"


def test_encrypted_pdf_is_an_error(tmp_path):
    doc = fitz.open()
    doc.new_page()
    path = str(tmp_path / "t.pdf")
    doc.save(path, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="test", owner_pw="test")
    with pytest.raises(ValueError, match="password"):
        convert(path)


def test_image(png):
    md = convert(png)
    assert "40 x 20 px" in md
    assert md.endswith("### Extracted text\n\nOCRTEXT")


def test_image_without_tesseract(png, no_tesseract):
    assert "Tesseract not installed" in convert(png)


def test_multipage_tiff(tmp_path):
    path = str(tmp_path / "t.tiff")
    page = Image.new("RGB", (10, 10))
    page.save(path, save_all=True, append_images=[page])
    assert convert(path).count("OCRTEXT") == 2
