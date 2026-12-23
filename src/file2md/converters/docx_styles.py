"""Resolves Word paragraph styles and list numbering from the raw XML."""
import re

from docx.oxml.ns import qn

W_VAL = qn("w:val")
W_STYLE_ID = qn("w:styleId")
W_NUM_ID = qn("w:numId")
W_ILVL = qn("w:ilvl")
W_NUM_PR = qn("w:numPr")
W_NUM = qn("w:num")


def child_value(elem, tag: str):
    """The w:val of a direct child, or None."""
    child = elem.find(tag) if elem is not None else None
    return child.get(W_VAL) if child is not None else None


def _to_int(value, default=None):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _numbering_of(ppr):
    """(numId, level) as set on this element; either may be None."""
    num_pr = ppr.find(W_NUM_PR) if ppr is not None else None
    return _to_int(child_value(num_pr, W_NUM_ID)), _to_int(child_value(num_pr, W_ILVL))


class Style:
    """The properties of a paragraph style that matter for Markdown."""

    def __init__(self, name="", heading=0, num_id=None, level=None):
        self.name = name
        self.heading = heading  # 1-6, or 0 for no heading
        self.num_id = num_id
        self.level = level


class Styles:
    def __init__(self, root):
        self._elements = {}
        self._cache = {None: Style()}
        self._default = None
        for style in root.findall(qn("w:style")):
            if style.get(qn("w:type")) == "paragraph":
                self._elements[style.get(W_STYLE_ID)] = style
                if style.get(qn("w:default")) in ("1", "true", "on"):
                    self._default = style.get(W_STYLE_ID)

    def get(self, style_id) -> Style:
        if style_id not in self._elements:
            style_id = self._default
        if style_id not in self._cache:
            self._cache[style_id] = self._resolve(style_id)
        return self._cache[style_id]

    def _resolve(self, style_id) -> Style:
        """Read a style, filling in what it inherits from the styles it is based on."""
        result = Style(child_value(self._elements[style_id], qn("w:name")) or "")
        visited = set()
        while style_id in self._elements and style_id not in visited:
            visited.add(style_id)
            elem = self._elements[style_id]
            ppr = elem.find(qn("w:pPr"))
            if not result.heading:
                result.heading = self._heading(elem, ppr)
            num_id, level = _numbering_of(ppr)
            if result.num_id is None:
                result.num_id = num_id
            if result.level is None:
                result.level = level
            style_id = child_value(elem, qn("w:basedOn"))
        return result

    @staticmethod
    def _heading(elem, ppr) -> int:
        # Built-in names are stored in English whatever the language of Word
        name = (child_value(elem, qn("w:name")) or "").lower()
        if name == "title":
            return 1
        match = re.fullmatch(r"heading (\d)", name)
        outline = _to_int(child_value(ppr, qn("w:outlineLvl")), 9)
        level = int(match.group(1)) if match else outline + 1 if outline < 9 else 0
        return min(level, 6)


class Numbering:
    """Resolves list items, and keeps the running numbers of numbered lists."""

    def __init__(self, root):
        self._levels = {}  # (numId, level) -> (number format, start)
        self._counters = {}  # numId -> {level: last number}
        if root is None:
            return
        abstract = {a.get(qn("w:abstractNumId")): a for a in root.findall(qn("w:abstractNum"))}
        for num in root.findall(W_NUM):
            definition = abstract.get(child_value(num, qn("w:abstractNumId")))
            num_id = _to_int(num.get(W_NUM_ID))
            if definition is None or num_id is None:
                continue
            for lvl in definition.findall(qn("w:lvl")):
                self._levels[num_id, _to_int(lvl.get(W_ILVL), 0)] = (
                    child_value(lvl, qn("w:numFmt")) or "decimal",
                    _to_int(child_value(lvl, qn("w:start")), 1),
                )
            for override in num.findall(qn("w:lvlOverride")):
                key = num_id, _to_int(override.get(W_ILVL), 0)
                start = _to_int(child_value(override, qn("w:startOverride")))
                if start is not None:
                    self._levels[key] = (self._levels.get(key, ("decimal", 1))[0], start)

    @staticmethod
    def lookup(ppr, style: Style):
        """Return (numId, level), or None if the paragraph is not a list item."""
        num_id, level = _numbering_of(ppr)
        if num_id is None:
            num_id = style.num_id
        if level is None:
            level = style.level
        return (num_id, level or 0) if num_id else None  # numId 0 switches numbering off

    def marker(self, num_id: int, level: int) -> str:
        fmt, start = self._levels.get((num_id, level), ("bullet", 1))
        if fmt in ("bullet", "none"):
            return "-"
        counts = self._counters.setdefault(num_id, {})
        counts[level] = counts.get(level, start - 1) + 1
        for deeper in [n for n in counts if n > level]:
            del counts[deeper]
        return f"{counts[level]}."
