import fitz
import pytest
from PIL import Image

from file2md.converter import convert
from file2md.converters import ocr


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


def test_pdf_headings_and_tables(tmp_path, capsys):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((50, 50), "Big Heading", fontsize=20)
    page.insert_text((50, 80), "body text that is longer than the heading")
    for i in range(3):
        page.draw_line((50, 100 + i * 20), (250, 100 + i * 20))
        page.draw_line((50 + i * 100, 100), (50 + i * 100, 140))
    for r in range(2):
        for c in range(2):
            page.insert_text((55 + c * 100, 115 + r * 20), f"r{r}c{c}")
    page.insert_text((50, 170), "after")
    path = str(tmp_path / "t.pdf")
    doc.save(path)
    assert convert(path) == (
        "## Page 1\n\n### Big Heading\n\nbody text that is longer than the heading\n\n"
        "| r0c0 | r0c1 |\n| --- | --- |\n| r1c0 | r1c1 |\n\nafter"
    )
    assert capsys.readouterr().out == ""


def test_scan_with_page_number_is_still_read(tmp_path, png):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_image(page.rect, filename=png, keep_proportion=False)
    page.insert_text((50, 50), "7")
    path = str(tmp_path / "t.pdf")
    doc.save(path)
    assert convert(path) == "## Page 1\n\nOCRTEXT"


def test_more_images_than_ocr_slots(tmp_path):
    ocr.configure(workers=1)
    path = str(tmp_path / "t.tiff")
    page = Image.new("RGB", (10, 10))
    page.save(path, save_all=True, append_images=[page] * 9)
    assert convert(path).count("OCRTEXT") == 10
