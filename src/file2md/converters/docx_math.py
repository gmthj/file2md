"""Converts Word equations (OMML) to LaTeX."""

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
NARY_COMMANDS = {"∑": "\\sum", "∏": "\\prod", "∫": "\\int", "⋃": "\\bigcup", "⋂": "\\bigcap"}


def _property(elem, container: str, name: str, default: str) -> str:
    prop = elem.find(f"{M}{container}/{M}{name}")
    return default if prop is None else prop.get(f"{M}val", "")


def to_latex(elem) -> str:
    return "".join(_convert(child) for child in elem.iterchildren("*"))


def _convert(elem) -> str:
    tag = elem.tag.rsplit("}", 1)[-1]

    def arg(name):
        child = elem.find(M + name)
        return to_latex(child) if child is not None else ""

    if tag == "t":
        return elem.text or ""
    if tag.endswith("Pr"):
        return ""
    if tag == "f":
        return f"\\frac{{{arg('num')}}}{{{arg('den')}}}"
    if tag == "sSup":
        return f"{arg('e')}^{{{arg('sup')}}}"
    if tag == "sSub":
        return f"{arg('e')}_{{{arg('sub')}}}"
    if tag == "sSubSup":
        return f"{arg('e')}_{{{arg('sub')}}}^{{{arg('sup')}}}"
    if tag == "rad":
        degree = arg("deg")
        return f"\\sqrt{f'[{degree}]' if degree else ''}{{{arg('e')}}}"
    if tag == "nary":
        symbol = _property(elem, "naryPr", "chr", "∫")
        md = NARY_COMMANDS.get(symbol, symbol)
        if arg("sub"):
            md += f"_{{{arg('sub')}}}"
        if arg("sup"):
            md += f"^{{{arg('sup')}}}"
        return f"{md} {arg('e')}"
    if tag == "d":
        inner = ", ".join(to_latex(e) for e in elem.findall(M + "e"))
        return _property(elem, "dPr", "begChr", "(") + inner + _property(elem, "dPr", "endChr", ")")
    return to_latex(elem)
