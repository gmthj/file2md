import os

from pptx import Presentation

from .common import embedded_image_markdown, markdown_table


def _iter_shapes(shapes):
    for shape in shapes:
        if hasattr(shape, "shapes"):
            yield from _iter_shapes(shape.shapes)
        else:
            yield shape


def _one_line(text: str) -> str:
    return " ".join(text.split())


def _chart_markdown(chart) -> str:
    title = ""
    if chart.has_title and chart.chart_title.has_text_frame:
        title = _one_line(chart.chart_title.text_frame.text)
    md = f"**Chart:** {title}".rstrip()
    try:
        series = [s for plot in chart.plots for s in plot.series]
        rows = [[""] + [str(s.name) for s in series]]
        for i, category in enumerate(chart.plots[0].categories):
            values = [s.values[i] if i < len(s.values) else None for s in series]
            rows.append([str(category)] + ["" if v is None else str(v) for v in values])
        if len(rows) > 1:
            md += "\n\n" + markdown_table(rows)
    except Exception:
        pass  # chart types without categories, or damaged chart data
    return md


def _image_markdown(shape) -> str:
    try:
        image = shape.image
        name = image.filename or f"{shape.name}.{image.ext}"
        return embedded_image_markdown(os.path.basename(name), image.blob)
    except (AttributeError, KeyError, ValueError):
        return ""  # not a picture, or a linked picture that is not embedded


def _text_markdown(text_frame) -> str:
    return "\n".join(
        f"{'  ' * para.level}- {_one_line(para.text)}"
        for para in text_frame.paragraphs
        if para.text.strip()
    )


def convert_pptx(filepath: str) -> str:
    prs = Presentation(filepath)
    parts = []

    for slide_num, slide in enumerate(prs.slides, 1):
        parts.append(f"## Slide {slide_num}")

        title = slide.shapes.title
        if title is not None and title.text.strip():
            parts.append(f"### {_one_line(title.text)}")

        for shape in _iter_shapes(slide.shapes):
            if title is not None and shape._element is title._element:
                continue
            if getattr(shape, "has_table", False):
                md = markdown_table([[c.text for c in row.cells] for row in shape.table.rows])
            elif getattr(shape, "has_chart", False):
                md = _chart_markdown(shape.chart)
            elif shape.has_text_frame:
                md = _text_markdown(shape.text_frame)
            else:
                md = _image_markdown(shape)
            if md:
                parts.append(md)

        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame
            if notes is not None and notes.text.strip():
                parts.append(f"**Notes:** {notes.text.strip()}")

    return "\n\n".join(parts)
