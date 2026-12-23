import os

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn

from .markdown import join_parts, markdown_link, markdown_table, one_line
from .ocr import EmbeddedImages

A_R, A_BR, A_FLD, A_T, A_P = (qn(t) for t in ("a:r", "a:br", "a:fld", "a:t", "a:p"))
DIAGRAM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"


def _iter_shapes(shapes):
    for shape in shapes:
        if hasattr(shape, "shapes"):
            yield from _iter_shapes(shape.shapes)
        else:
            yield shape


def _paragraph_text(para, part) -> str:
    """Paragraph text including links, which python-pptx leaves out."""
    text = ""
    for child in para._p:
        if child.tag == A_BR:
            text += " "
        elif child.tag in (A_R, A_FLD):
            run = child.findtext(A_T) or ""
            link = child.find(f"{qn('a:rPr')}/{qn('a:hlinkClick')}")
            rel = part.rels.get(link.get(qn("r:id"))) if link is not None else None
            if rel is not None and rel.is_external:
                run = markdown_link(run, rel.target_ref)
            text += run
    return one_line(text)


def _text_markdown(shape) -> str:
    lines = []
    for para in shape.text_frame.paragraphs:
        text = _paragraph_text(para, shape.part)
        if text:
            lines.append(f"{'  ' * para.level}- {text}")
    return "\n".join(lines)


def _table_markdown(table) -> str:
    return markdown_table([
        ["" if cell.is_spanned else cell.text for cell in row.cells] for row in table.rows
    ])


def _chart_markdown(chart) -> str:
    title = ""
    if chart.has_title and chart.chart_title.has_text_frame:
        title = one_line(chart.chart_title.text_frame.text)
    md = f"**Chart:** {title}".rstrip()
    try:
        series = [s for plot in chart.plots for s in plot.series]
        rows = [[""] + [str(s.name) for s in series]]
        columns = [s.values for s in series]
        for i, category in enumerate(chart.plots[0].categories):
            values = [col[i] if i < len(col) else None for col in columns]
            rows.append([str(category)] + ["" if v is None else f"{v:.15g}" for v in values])
        if len(rows) > 1:
            md += "\n\n" + markdown_table(rows)
    except Exception:
        pass  # chart types without categories, or damaged chart data
    return md


def _smartart_markdown(shape) -> str:
    """SmartArt keeps its text in a separate diagram data part."""
    try:
        ids = next(shape._element.iter(f"{DIAGRAM}relIds"), None)
        if ids is None:
            return ""
        root = etree.fromstring(shape.part.related_part(ids.get(qn("r:dm"))).blob)
        texts = (
            one_line("".join(t.text or "" for t in para.iter(A_T)))
            for point in root.iter(f"{DIAGRAM}pt")
            for para in point.iter(A_P)
        )
        return "\n".join(f"- {text}" for text in texts if text)
    except Exception:
        return ""


def _image_markdown(shape, images):
    try:
        image = shape.image
    except (AttributeError, KeyError, ValueError):
        return ""  # not a picture, or a linked picture that is not embedded
    name = image.filename or f"{shape.name}.{image.ext}"
    return images.markdown(os.path.basename(name), image.blob)


def _shape_markdown(shape, images):
    if getattr(shape, "has_table", False):
        return _table_markdown(shape.table)
    if getattr(shape, "has_chart", False):
        return _chart_markdown(shape.chart)
    if shape.has_text_frame:
        return _text_markdown(shape)
    return _image_markdown(shape, images) or _smartart_markdown(shape)


def _is_slide_number(shape) -> bool:
    return shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER


def convert_pptx(filepath: str) -> str:
    parts = []
    images = EmbeddedImages()

    for slide_num, slide in enumerate(Presentation(filepath).slides, 1):
        hidden = " (hidden)" if slide._element.get("show") in ("0", "false") else ""
        parts.append(f"## Slide {slide_num}{hidden}")

        title = slide.shapes.title
        if title is not None and title.text.strip():
            parts.append(f"### {one_line(title.text)}")

        for shape in _iter_shapes(slide.shapes):
            if title is not None and shape._element is title._element:
                continue
            if not _is_slide_number(shape):
                parts.append(_shape_markdown(shape, images))

        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame
            if notes is not None and notes.text.strip():
                parts.append(f"**Notes:** {notes.text.strip()}")

    return join_parts(parts)
