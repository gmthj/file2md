from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from .docx_math import M, to_latex
from .docx_styles import Numbering, Styles, child_value
from .markdown import join_parts, markdown_link, markdown_table, one_line
from .ocr import EmbeddedImages

(W_P, W_R, W_T, W_TAB, W_BR, W_CR, W_TBL, W_TR, W_TC, W_PPR, W_RPR, W_TCPR, W_TRPR,
 W_SDT, W_SDT_PR, W_SDT_CONTENT, W_HYPERLINK, W_ID, W_VAL, A_BLIP, R_ID, R_EMBED) = (
    qn(tag) for tag in (
        "w:p", "w:r", "w:t", "w:tab", "w:br", "w:cr", "w:tbl", "w:tr", "w:tc", "w:pPr",
        "w:rPr", "w:tcPr", "w:trPr", "w:sdt", "w:sdtPr", "w:sdtContent", "w:hyperlink",
        "w:id", "w:val", "a:blip", "r:id", "r:embed",
    )
)
W_HYPHEN = qn("w:noBreakHyphen")
ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
VML_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"
MATH = f"{M}oMath"

# Properties hold no content; del/moveFrom hold text removed by tracked changes
SKIPPED_TAGS = {
    W_PPR, W_RPR, W_TCPR, W_TRPR, W_SDT_PR,
    qn("w:tblPr"), qn("w:tblGrid"), qn("w:del"), qn("w:moveFrom"),
}

# reference tag -> (relationship type and part root, element, label prefix)
NOTE_KINDS = {
    qn("w:footnoteReference"): ("footnotes", qn("w:footnote"), ""),
    qn("w:endnoteReference"): ("endnotes", qn("w:endnote"), "e"),
    qn("w:commentReference"): ("comments", qn("w:comment"), "c"),
}


def _related_part(part, kind: str):
    for rel in part.rels.values():
        if not rel.is_external and rel.reltype.endswith(f"/{kind}"):
            return rel.target_part
    return None


def _part_root(part):
    if part is None:
        return None
    return part.element if hasattr(part, "element") else parse_xml(part.blob)


def _is_table_of_contents(sdt) -> bool:
    gallery = sdt.find(f"{W_SDT_PR}/{qn('w:docPartObj')}/{qn('w:docPartGallery')}")
    return gallery is not None and gallery.get(W_VAL) == "Table of Contents"


def _iter_children(container, *tags):
    """Yield children with one of the tags, looking inside content controls."""
    for child in container.iterchildren("*"):
        if child.tag in tags:
            yield child
        elif child.tag == W_SDT and not _is_table_of_contents(child):  # repeats the headings
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                yield from _iter_children(content, *tags)


def _all_bold(p) -> bool:
    """True if every run with text is bold; other content never counts as bold."""
    found = False
    for child in p.iterchildren("*"):
        if child.tag == W_R:
            if not any((t.text or "").strip() for t in child.iterchildren(W_T)):
                continue
            rpr = child.find(W_RPR)
            bold = rpr.find(qn("w:b")) if rpr is not None else None
            if bold is None or bold.get(W_VAL) in ("0", "false", "off"):
                return False
            found = True
        elif child.tag == W_HYPERLINK:
            return False
    return found


class _DocxConverter:
    def __init__(self, filepath: str):
        doc = Document(filepath)
        self.body = doc.element.body
        self.part = doc.part
        self.styles = Styles(doc.styles.element)
        self.numbering = Numbering(_part_root(_related_part(doc.part, "numbering")))
        self.images = EmbeddedImages()
        self.parts = []
        self.list_items = []
        self.list_level = -1
        self.notes = {}  # (reference tag, id) -> label, in order of appearance

    def convert(self) -> str:
        for block in _iter_children(self.body, W_P, W_TBL):
            if block.tag == W_P:
                self._paragraph(block)
            else:
                self._table(block)
        self._flush_list()
        self._write_notes()
        return join_parts(self.parts)

    # --- reading -----------------------------------------------------------

    def _walk(self, elem, rels):
        """Yield ("text", str) and ("image", relationship id) in document order."""
        for child in elem.iterchildren("*"):
            tag = child.tag
            if tag == W_T:
                yield "text", child.text or ""
            elif tag in SKIPPED_TAGS:
                continue
            elif tag == W_TAB:
                yield "text", "\t"
            elif tag == W_BR or tag == W_CR:
                yield "text", "\n"
            elif tag == W_HYPHEN:
                yield "text", "-"
            elif tag == A_BLIP:
                yield "image", child.get(R_EMBED)
            elif tag == VML_IMAGEDATA:
                yield "image", child.get(R_ID)
            elif tag == MATH:
                latex = to_latex(child).strip()
                if latex:
                    yield "text", f"${latex}$"
            elif tag in NOTE_KINDS:
                yield "text", self._note_label(tag, child.get(W_ID))
            elif tag == ALTERNATE_CONTENT:
                # Choice and Fallback are two versions of the same content
                if len(child):
                    yield from self._walk(child[0], rels)
            elif tag == W_HYPERLINK:
                yield from self._walk_hyperlink(child, rels)
            else:
                yield from self._walk(child, rels)
                if tag == W_P:  # paragraph nested in a text box or table cell
                    yield "text", "\n"

    def _walk_hyperlink(self, elem, rels):
        items = list(self._walk(elem, rels))
        text = "".join(value for kind, value in items if kind == "text")
        rel = rels.get(elem.get(R_ID))
        if rel is not None and rel.is_external:
            text = markdown_link(text, rel.target_ref)
        yield "text", text
        yield from (item for item in items if item[0] == "image")

    def _note_label(self, tag, note_id) -> str:
        key = tag, note_id
        if key not in self.notes:
            prefix = NOTE_KINDS[tag][2]
            number = sum(1 for other, _ in self.notes if other == tag) + 1
            self.notes[key] = f"[^{prefix}{number}]"
        return self.notes[key]

    # --- writing -----------------------------------------------------------

    def _flush_list(self):
        if self.list_items:
            self.parts.append("\n".join(self.list_items))
            self.list_items = []
        self.list_level = -1

    def _paragraph(self, p):
        text = ""
        for kind, value in self._walk(p, self.part.rels):
            if kind == "text":
                text += value
            elif value:
                self._text(text, p)
                text = ""
                self._image(value)
        self._text(text, p)

    def _text(self, text: str, p):
        text = text.strip()
        if not text:
            return
        ppr = p.find(W_PPR)
        style = self.styles.get(child_value(ppr, qn("w:pStyle")))
        if style.heading:
            self._flush_list()
            self.parts.append(f"{'#' * style.heading} {one_line(text)}")
            return
        item = self.numbering.lookup(ppr, style)
        if item:
            self._list_item(one_line(text), self.numbering.marker(*item), item[1], style)
        elif style.name.startswith("List") and style.name != "List Paragraph":
            self._list_item(one_line(text), "-", 0, style)
        elif style.name == "List Paragraph" and self.list_items:
            # Unnumbered text between list items continues the item above it
            self.list_items.append(f"{'    ' * (self.list_level + 1)}{one_line(text)}")
        else:
            self._flush_list()
            self.parts.append(f"**{text}**" if "\n" not in text and _all_bold(p) else text)

    def _list_item(self, text: str, marker: str, level: int, style):
        last_word = style.name.rsplit(" ", 1)[-1]  # e.g. "List Bullet 2"
        if last_word.isdigit():
            level = max(level, int(last_word) - 1)
        # Skipping a level would render as a code block
        self.list_level = min(level, self.list_level + 1)
        self.list_items.append(f"{'    ' * self.list_level}{marker} {text}")

    def _image(self, rid: str):
        rel = self.part.rels.get(rid)
        if rel is None or rel.is_external:
            return
        image = rel.target_part
        self._flush_list()
        self.parts.append(self.images.markdown(str(image.partname).lstrip("/"), image.blob))

    def _table(self, tbl):
        self._flush_list()
        rows = []
        image_ids = []
        for tr in _iter_children(tbl, W_TR):
            before = child_value(tr.find(W_TRPR), qn("w:gridBefore"))
            row = [""] * int(before or 0)
            for tc in _iter_children(tr, W_TC):
                items = list(self._walk(tc, self.part.rels))
                row.append("".join(value for kind, value in items if kind == "text"))
                image_ids += [value for kind, value in items if kind == "image" and value]
                span = child_value(tc.find(W_TCPR), qn("w:gridSpan"))
                row += [""] * (int(span or 1) - 1)
            rows.append(row)
        self.parts.append(markdown_table(rows))
        for rid in image_ids:
            self._image(rid)

    def _write_notes(self):
        sources = {}
        for tag, (kind, element_tag, _) in NOTE_KINDS.items():
            if any(key[0] == tag for key in self.notes):
                part = _related_part(self.part, kind)
                root = _part_root(part)
                elements = root.findall(element_tag) if root is not None else []
                sources[tag] = part, {e.get(W_ID): e for e in elements}
        lines = []
        for (tag, note_id), label in list(self.notes.items()):
            part, elements = sources[tag]
            note = elements.get(note_id)
            if note is None:
                continue
            text = one_line("".join(v for k, v in self._walk(note, part.rels) if k == "text"))
            author = note.get(qn("w:author"))
            lines.append(f"{label}: " + (f"Comment by {author}: " if author else "") + text)
        self.parts.append("\n".join(lines))


def convert_docx(filepath: str) -> str:
    return _DocxConverter(filepath).convert()
