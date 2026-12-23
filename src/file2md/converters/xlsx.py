import datetime
import warnings

import openpyxl
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet.worksheet import Worksheet

from .markdown import join_parts, markdown_link, markdown_table, one_line
from .ocr import EmbeddedImages
from .xlsx_package import Package


def _format_value(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        return f"{value:.15g}"  # the precision Excel shows; hides 0.30000000000000004
    if isinstance(value, datetime.datetime) and value.time() == datetime.time():
        return value.date().isoformat()
    return str(value)


def _format_cached(cached, number_format: str, epoch) -> str:
    """Format the calculated value of a formula, given as (cell type, raw text)."""
    kind, raw = cached
    if kind == "b":
        return str(raw == "1")
    if kind != "n":
        return raw
    try:
        number = float(raw)
        if is_date_format(number_format):
            is_duration = is_timedelta_format(number_format)
            return _format_value(from_excel(number, epoch, timedelta=is_duration))
        return _format_value(number)
    except (ValueError, OverflowError):
        return raw


def _formula(cell) -> str:
    formula = getattr(cell.value, "text", cell.value)  # ArrayFormula keeps it in .text
    return formula.replace("_xlfn.", "") if isinstance(formula, str) else ""


def _slots(indexes) -> dict:
    """Map used row/column numbers to output positions, shrinking each gap to one."""
    slots = {}
    position = -1
    previous = None
    for index in sorted(indexes):
        position += 1 if previous is None or index == previous + 1 else 2
        slots[index] = position
        previous = index
    return slots


def _sheet_table(ws, package, epoch) -> str:
    # ws._cells holds only cells that exist. ws.iter_rows() would create every cell
    # in between, which takes minutes if someone typed something in a far corner.
    cells = {pos: cell for pos, cell in ws._cells.items() if cell.value is not None}
    formulas = {cell.coordinate for cell in cells.values() if cell.data_type == "f"}
    cached = package.cached_values(ws.title, formulas) if formulas else {}

    texts = {}
    for position, cell in cells.items():
        if cell.data_type == "f":
            # No cached value means the file was never calculated by a spreadsheet app
            value = cached.get(cell.coordinate)
            text = _format_cached(value, cell.number_format, epoch) if value else ""
            formula = _formula(cell)
            if formula:
                text = f"{text} `{formula}`"
        else:
            text = _format_value(cell.value)
        if cell.hyperlink is not None:
            text = markdown_link(text, cell.hyperlink.target)
        text = text.strip()
        if text:
            texts[position] = text
    if not texts:
        return "_(empty sheet)_"

    rows = _slots({row for row, _ in texts})
    columns = _slots({column for _, column in texts})
    table = [[""] * (max(columns.values()) + 1) for _ in range(max(rows.values()) + 1)]
    for (row, column), text in texts.items():
        table[rows[row]][columns[column]] = text
    return markdown_table(table)


def _comments(ws) -> list:
    return [
        f"- `{cell.coordinate}`: {one_line(cell.comment.text)}"
        for _, cell in sorted(ws._cells.items())
        if cell.comment and cell.comment.text
    ]


def _describe_chart(chart) -> str:
    title = ""
    if chart.title is not None and chart.title.tx is not None and chart.title.tx.rich is not None:
        paragraphs = chart.title.tx.rich.p
        title = one_line(" ".join(run.t for p in paragraphs for run in p.r or ()))
    ranges = []
    for series in chart.series:
        source = getattr(series, "val", None) or getattr(series, "yVal", None)
        if source is not None and source.numRef is not None:
            ranges.append(f"`{source.numRef.f}`")
    line = f"- **{type(chart).__name__}** {title}".rstrip()
    return f"{line} — data: {', '.join(ranges)}" if ranges else line


def _charts(ws) -> list:
    try:
        return [_describe_chart(chart) for chart in ws._charts]
    except Exception:
        return []


def _sheet_markdown(ws, package, epoch) -> str:
    hidden = "" if ws.sheet_state == "visible" else " (hidden)"
    parts = [f"## {ws.title}{hidden}"]
    if not isinstance(ws, Worksheet):
        parts.append("_(chartsheet or diagramsheet — no tabular data)_")
        return join_parts(parts)

    parts.append(_sheet_table(ws, package, epoch))
    controls, objects = package.shapes(ws.title)
    for heading, lines in (
        ("Comments", _comments(ws)),
        ("Charts", _charts(ws)),
        ("Shapes & Controls", controls),
        ("Drawing Objects", objects),
    ):
        if lines:
            parts.append(f"### {heading}\n\n" + "\n".join(lines))
    return join_parts(parts)


def convert_xlsx(filepath: str) -> str:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        workbook = openpyxl.load_workbook(filepath, keep_links=False)

    with Package(filepath) as package:
        parts = [_sheet_markdown(ws, package, workbook.epoch) for ws in workbook._sheets]
        images = EmbeddedImages()
        media = join_parts([images.markdown(path, data) for path, data in package.media()])
        if media:
            parts.append(f"## Embedded Images\n\n{media}")
        if package.has_vba:
            from .vba import extract_vba

            macros = extract_vba(filepath)
            if macros:
                parts.append(f"## VBA Macros\n\n{macros}")
    return join_parts(parts, "\n\n---\n\n")
