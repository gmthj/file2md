import re
from collections import Counter

import fitz
from PIL import Image

from .markdown import markdown_table, one_line
from .ocr import submit_image

if hasattr(fitz, "no_recommend_layout"):
    fitz.no_recommend_layout()  # find_tables() otherwise prints an advert to stdout

OCR_DPI = 200
SCAN_MAX_CHARS = 50  # a page image with less text than this on top is a scan
SCAN_MIN_AREA = 0.5  # share of the page the image must cover
MAX_TABLE_DRAWINGS = 5000  # table detection gets very slow on maps and CAD drawings
HEADING_RATIO = 1.15  # heading size relative to body text
HEADING_MAX_CHARS = 200


def _is_scan(page, text: str) -> bool:
    if not text:
        return bool(page.get_images() or page.get_cdrawings())
    if len(text) >= SCAN_MAX_CHARS:
        return False
    page_area = abs(page.rect)
    return any(
        abs(fitz.Rect(info["bbox"]) & page.rect) > SCAN_MIN_AREA * page_area
        for info in page.get_image_info()
    )


def _submit_page(page):
    pix = page.get_pixmap(dpi=OCR_DPI, colorspace=fitz.csGRAY, alpha=False)
    return submit_image(Image.frombytes("L", (pix.width, pix.height), pix.samples))


def _find_tables(page) -> list:
    """Return [(bbox, markdown)] for ruled tables."""
    if not 3 <= len(page.get_cdrawings()) <= MAX_TABLE_DRAWINGS:
        return []
    try:
        tables = []
        for table in page.find_tables().tables:
            rows = [[cell or "" for cell in row] for row in table.extract()]
            filled = sum(1 for row in rows for cell in row if cell.strip())
            # Boxes around text and chart grids are also reported as tables
            if len(rows) > 1 and len(rows[0]) > 1 and filled * 2 >= len(rows) * len(rows[0]):
                tables.append((fitz.Rect(table.bbox), markdown_table(rows)))
        return tables
    except Exception:
        return []  # the text is still extracted as plain lines


def _page_blocks(page) -> list:
    """Return [(font size, text)] in reading order; size 0 marks finished Markdown."""
    tables = _find_tables(page)
    pending = list(tables)
    blocks = []
    for block in page.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)["blocks"]:
        lines = []
        for line in block.get("lines", ()):
            center = fitz.Point(
                (line["bbox"][0] + line["bbox"][2]) / 2, (line["bbox"][1] + line["bbox"][3]) / 2
            )
            table = next((t for t in tables if center in t[0]), None)
            if table is None:
                text = "".join(span["text"] for span in line["spans"]).rstrip()
                if text.strip():
                    size = max(s["size"] for s in line["spans"] if s["text"].strip())
                    lines.append((round(size, 1), text))
            elif table in pending:  # put the table where its first line was
                pending.remove(table)
                blocks += _merge_lines(lines)
                lines = []
                blocks.append((0, table[1]))
        blocks += _merge_lines(lines)
    return blocks


def _merge_lines(lines) -> list:
    """Group consecutive lines of the same size."""
    merged = []
    for size, text in lines:
        if merged and merged[-1][0] == size:
            merged[-1][1].append(text)
        else:
            merged.append((size, [text]))
    return [(size, "\n".join(texts)) for size, texts in merged]


def _heading_levels(pages) -> dict:
    """Map font sizes clearly larger than the body text to heading prefixes."""
    sizes = Counter()
    for blocks in pages:
        for size, text in blocks:
            if size:
                sizes[size] += len(text)
    if not sizes:
        return {}
    body = sizes.most_common(1)[0][0]
    larger = sorted((s for s in sizes if s >= body * HEADING_RATIO), reverse=True)
    # Pages are "##", so headings start one level below
    return {size: "#" * min(3 + i, 6) for i, size in enumerate(larger)}


def _render(blocks, headings) -> str:
    parts = []
    for size, text in blocks:
        prefix = headings.get(size)
        if prefix and len(text) <= HEADING_MAX_CHARS and re.search(r"[^\W\d_]", text):
            parts.append(f"\n{prefix} {one_line(text)}\n")
        else:
            parts.append(f"\n{text}\n" if not size else text)
    return re.sub(r"\n{3,}", "\n\n", "\n".join(parts)).strip()


def convert_pdf(filepath: str) -> str:
    pages = []
    scans = {}
    with fitz.open(filepath) as doc:
        if doc.needs_pass:
            raise ValueError("PDF is password-protected")
        for index, page in enumerate(doc):
            blocks = _page_blocks(page)
            pages.append(blocks)
            if _is_scan(page, "".join(text for _, text in blocks).strip()):
                scans[index] = _submit_page(page)

    headings = _heading_levels(pages)
    parts = []
    for index, blocks in enumerate(pages):
        text = _render(blocks, headings)
        if index in scans:
            ocr_text, note = scans[index].result()
            # The OCR also reads whatever text was on top of the scan
            if len(ocr_text) > len(text):
                text = ocr_text
            elif note:
                text = f"{text}\n\n{note}".strip()
        if text:
            parts.append(f"## Page {index + 1}\n\n{text}")
    return "\n\n---\n\n".join(parts)
