import pytesseract
import pytest
from PIL import Image

from file2md.converters import ocr


@pytest.fixture(autouse=True)
def fake_ocr(monkeypatch):
    """Tests must not depend on Tesseract being installed."""
    monkeypatch.setattr(pytesseract, "image_to_string", lambda img, *a, **k: "OCRTEXT\n")


@pytest.fixture
def no_tesseract(monkeypatch):
    def missing(*args, **kwargs):
        raise pytesseract.TesseractNotFoundError()

    monkeypatch.setattr(pytesseract, "image_to_string", missing)


@pytest.fixture
def png(tmp_path):
    path = tmp_path / "pic.png"
    Image.new("RGB", (40, 20), "white").save(path)
    return str(path)


@pytest.fixture(autouse=True)
def reset_ocr_settings():
    yield
    ocr.configure()
