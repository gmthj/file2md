"""Markdown building blocks shared by the converters."""
from concurrent.futures import Future


def one_line(text: str) -> str:
    return " ".join(text.split())


def markdown_link(text: str, url) -> str:
    """Link text to url, unless there is nothing to show or the text is the url."""
    label = text.strip()
    if not url or not label or label == url:
        return text
    return f"[{label}]({url})"


def markdown_table(rows) -> str:
    """Render rows of cell strings; the first row becomes the header."""
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    lines = []
    for i, row in enumerate(rows):
        cells = [one_line(cell).replace("|", "\\|") for cell in row]
        cells += [""] * (width - len(cells))
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * width) + " |")
    return "\n".join(lines)


def join_parts(parts, separator: str = "\n\n") -> str:
    """Join non-empty parts, waiting for those that are still being OCR'd."""
    resolved = (p.result() if isinstance(p, Future) else p for p in parts)
    return separator.join(p for p in resolved if p)
