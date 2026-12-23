"""Maps file extensions to converters, importing each one only when needed."""
import importlib
import os

IMAGE_EXTENSIONS = {
    ".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp", ".gif",
}

# extension -> module in file2md.converters; module "x" provides convert_x(filepath)
HANDLERS = {
    ".pdf": "pdf",
    ".docx": "docx",
    ".pptx": "pptx",
    ".pptm": "pptx",
    ".xlsx": "xlsx",
    ".xlsm": "xlsx",
    **{ext: "image" for ext in IMAGE_EXTENSIONS},
}


def _extension(filepath: str) -> str:
    return os.path.splitext(filepath)[1].lower()


def convert(filepath: str) -> str:
    ext = _extension(filepath)
    name = HANDLERS.get(ext)
    if not name:
        raise ValueError(f"Unsupported file type: {ext or 'no extension'}")
    module = importlib.import_module(f".converters.{name}", __package__)
    return getattr(module, f"convert_{name}")(filepath)


def is_supported(filepath: str) -> bool:
    return _extension(filepath) in HANDLERS
