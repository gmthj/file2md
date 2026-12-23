from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from .common import embedded_image_markdown, markdown_table

HEADING_MAP = {"Title": "#"}
HEADING_MAP.update({f"Heading {n}": "#" * min(n, 6) for n in range(1, 10)})

ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
VML_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"

# Properties hold no content; del/moveFrom hold text removed by tracked changes
SKIPPED_TAGS = {qn(t) for t in ("w:pPr", "w:rPr", "w:tcPr", "w:tblPr", "w:del", "w:moveFrom")}


def _walk(elem, part):
    """Yield ("text", str) and ("image", relationship id) in document order."""
    for child in elem.iterchildren("*"):
        tag = child.tag
        if tag in SKIPPED_TAGS:
            continue
        if tag == qn("w:t"):
            yield "text", child.text or ""
        elif tag == qn("w:tab"):
            yield "text", "\t"
        elif tag in (qn("w:br"), qn("w:cr")):
            yield "text", "\n"
        elif tag == qn("a:blip"):
            yield "image", child.get(qn("r:embed"))
        elif tag == VML_IMAGEDATA:
            yield "image", child.get(qn("r:id"))
        elif tag == ALTERNATE_CONTENT:
            # Choice and Fallback are two versions of the same content
            if len(child):
                yield from _walk(child[0], part)
        elif tag == qn("w:hyperlink"):
            yield from _walk_hyperlink(child, part)
        else:
            yield from _walk(child, part)
            if tag == qn("w:p"):  # paragraph nested in a text box or table cell
                yield "text", "\n"


def _walk_hyperlink(elem, part):
    items = list(_walk(elem, part))
    text = "".join(value for kind, value in items if kind == "text")
    rel = part.rels.get(elem.get(qn("r:id")))
    if rel is not None and rel.is_external and text.strip() and text.strip() != rel.target_ref:
        yield "text", f"[{text}]({rel.target_ref})"
        yield from (item for item in items if item[0] == "image")
    else:
        yield from items


def _iter_blocks(container):
    """Yield paragraphs and tables, looking inside content controls."""
    for child in container.iterchildren("*"):
        if child.tag in (qn("w:p"), qn("w:tbl")):
            yield child
        elif child.tag == qn("w:sdt"):
            gallery = child.find(f"{qn('w:sdtPr')}/{qn('w:docPartObj')}/{qn('w:docPartGallery')}")
            if gallery is not None and gallery.get(qn("w:val")) == "Table of Contents":
                continue  # repeats the headings
            content = child.find(qn("w:sdtContent"))
            if content is not None:
                yield from _iter_blocks(content)


class _Numbering:
    """Resolves list levels, and the running numbers of numbered lists."""

    def __init__(self, doc):
        self.levels = {}  # (numId, level) -> (numFmt, start)
        self.counters = {}  # numId -> {level: last number}
        root = next(
            (rel.target_part.element for rel in doc.part.rels.values()
             if not rel.is_external and rel.reltype.endswith("/numbering")),
            None,
        )
        if root is None:
            return
        abstract = {a.get(qn("w:abstractNumId")): a for a in root.findall(qn("w:abstractNum"))}
        for num in root.findall(qn("w:num")):
            ref = num.find(qn("w:abstractNumId"))
            definition = abstract.get(ref.get(qn("w:val"))) if ref is not None else None
            if definition is None:
                continue
            for lvl in definition.findall(qn("w:lvl")):
                fmt = lvl.find(qn("w:numFmt"))
                start = lvl.find(qn("w:start"))
                self.levels[int(num.get(qn("w:numId"))), int(lvl.get(qn("w:ilvl")))] = (
                    fmt.get(qn("w:val")) if fmt is not None else "decimal",
                    int(start.get(qn("w:val"))) if start is not None else 1,
                )

    def lookup(self, para):
        """Return (numId, level), or None if the paragraph is not a list item."""
        level = None
        sources = [para._p.pPr]
        style = para.style
        while style is not None:
            sources.append(style.element.pPr)
            style = style.base_style
        for ppr in sources:
            num_pr = ppr.numPr if ppr is not None else None
            if num_pr is None:
                continue
            if level is None and num_pr.ilvl is not None:
                level = num_pr.ilvl.val
            if num_pr.numId is not None:
                num_id = num_pr.numId.val
                return (num_id, level or 0) if num_id else None  # 0 switches numbering off
        return None

    def marker(self, num_id, level):
        fmt, start = self.levels.get((num_id, level), ("bullet", 1))
        if fmt in ("bullet", "none"):
            return "-"
        counts = self.counters.setdefault(num_id, {})
        counts[level] = counts.get(level, start - 1) + 1
        for deeper in [n for n in counts if n > level]:
            del counts[deeper]
        return f"{counts[level]}."


def _style_level(style: str) -> int:
    """Level from built-in names such as "List Bullet 2"."""
    last = style.rsplit(" ", 1)[-1]
    return int(last) - 1 if last.isdigit() else 0


def convert_docx(filepath: str) -> str:
    doc = Document(filepath)
    numbering = _Numbering(doc)
    images = {}
    parts = []
    list_items = []
    list_level = -1

    def flush_list():
        nonlocal list_level
        if list_items:
            parts.append("\n".join(list_items))
            list_items.clear()
        list_level = -1

    def output_image(rid):
        if rid not in images:
            part = doc.part.related_parts.get(rid)
            images[rid] = (
                embedded_image_markdown(str(part.partname).lstrip("/"), part.blob)
                if part is not None else ""
            )
        if images[rid]:
            flush_list()
            parts.append(images[rid])

    def output_text(text, para):
        nonlocal list_level
        text = text.strip()
        if not text:
            return
        style = para.style.name or ""
        if style in HEADING_MAP:
            flush_list()
            parts.append(f"{HEADING_MAP[style]} {' '.join(text.split())}")
            return
        item = numbering.lookup(para)
        if item or style.startswith("List"):
            marker = numbering.marker(*item) if item else "-"
            level = max(item[1] if item else 0, _style_level(style))
            list_level = min(level, list_level + 1)  # deeper would render as a code block
            list_items.append(f"{'    ' * list_level}{marker} {' '.join(text.split())}")
            return
        flush_list()
        runs = [run for run in para.runs if run.text.strip()]
        if runs and all(run.bold for run in runs) and "\n" not in text and "](" not in text:
            text = f"**{text}**"
        parts.append(text)

    def output_paragraph(element):
        para = Paragraph(element, doc)
        text = ""
        for kind, value in _walk(element, doc.part):
            if kind == "text":
                text += value
            elif value:
                output_text(text, para)
                text = ""
                output_image(value)
        output_text(text, para)

    def output_table(element):
        flush_list()
        rows = []
        image_ids = []
        seen = set()
        for row in Table(element, doc).rows:
            cells = []
            for cell in row.cells:
                items = list(_walk(cell._tc, doc.part))
                cells.append("".join(value for kind, value in items if kind == "text"))
                if cell._tc not in seen:  # merged cells are returned repeatedly
                    seen.add(cell._tc)
                    image_ids += [value for kind, value in items if kind == "image" and value]
            rows.append(cells)
        table = markdown_table(rows)
        if table:
            parts.append(table)
        for rid in image_ids:
            output_image(rid)

    for block in _iter_blocks(doc.element.body):
        if block.tag == qn("w:p"):
            output_paragraph(block)
        else:
            output_table(block)

    flush_list()
    return "\n\n".join(parts)
