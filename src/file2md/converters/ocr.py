"""Tesseract OCR, run in the background so several images are read at once."""
import functools
import hashlib
import io
import os
import shutil
import threading
from concurrent.futures import Future, ThreadPoolExecutor

from PIL import Image

TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
]
MIN_SIDE = 10  # pixels; anything smaller cannot hold readable text


class _Pool:
    """Thread pool whose queue is bounded, so waiting images don't fill memory."""

    def __init__(self, workers: int):
        self.executor = ThreadPoolExecutor(workers)
        self.slots = threading.BoundedSemaphore(workers * 2)

    def submit(self, fn, *args) -> Future:
        self.slots.acquire()
        try:
            future = self.executor.submit(fn, *args)
        except BaseException:
            self.slots.release()
            raise
        future.add_done_callback(lambda _: self.slots.release())
        return future


_enabled = True
_lang = None
_workers = min(8, os.cpu_count() or 1)


@functools.lru_cache(maxsize=None)
def _pool() -> _Pool:
    return _Pool(_workers)


def configure(enabled: bool = True, lang=None, workers=None):
    """Set OCR options for this process. Call before converting anything."""
    global _enabled, _lang, _workers
    _enabled = enabled
    _lang = lang
    if workers:
        _workers = workers
    _pool.cache_clear()


@functools.lru_cache(maxsize=None)
def _pytesseract():
    import pytesseract  # slow to import, and many files need no OCR

    if not shutil.which("tesseract"):
        for path in TESSERACT_PATHS:
            if os.path.isfile(path):
                pytesseract.pytesseract.tesseract_cmd = path
                break
    # Images already run in parallel; Tesseract's own threads only compete
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")
    return pytesseract


def ocr_image(img):
    """OCR a PIL image. Returns (text, note); note says why there is no result."""
    if not _enabled:
        return "", "_(OCR disabled)_"
    if min(img.size) < MIN_SIDE:
        return "", ""
    pytesseract = _pytesseract()
    try:
        return pytesseract.image_to_string(img, lang=_lang).strip(), ""
    except pytesseract.TesseractNotFoundError:
        return "", "_(OCR skipped: Tesseract not installed)_"
    except pytesseract.TesseractError as e:
        return "", f"_(OCR failed: {' '.join(str(e.message).split())[:200]})_"
    except Exception as e:
        return "", f"_(OCR failed: {type(e).__name__})_"


def submit_image(img) -> Future:
    """OCR in the background. The caller must not touch img afterwards."""
    return _pool().submit(ocr_image, img)


def _describe(header: str, data: bytes) -> str:
    if not _enabled:
        return header
    try:
        with Image.open(io.BytesIO(data)) as img:
            text, note = ocr_image(img)
    except Exception:
        text, note = "", "_(OCR skipped: unreadable image format)_"
    if text:
        return f"{header}\n\n**OCR Text:**\n\n{text}"
    return f"{header}\n\n{note}" if note else header


class EmbeddedImages:
    """Describes the images of one document, reading each distinct image once."""

    def __init__(self):
        self.seen = set()

    def markdown(self, path: str, data: bytes):
        """Return Markdown for an image, or a Future of it (see join_parts)."""
        ext = path.rsplit(".", 1)[-1] if "." in path else "unknown"
        digest = hashlib.sha1(data).digest()
        if digest in self.seen:  # typically a logo on every page
            return f"**Image:** `{path}` (repeated, see above)"
        self.seen.add(digest)
        header = f"**Image:** `{path}` ({len(data):,} bytes, {ext})"
        return _pool().submit(_describe, header, data)
