"""Reads the parts of a workbook that openpyxl does not expose, from the raw zip."""
import re
import zipfile
from xml.etree import ElementTree as ET

from openpyxl.packaging.relationship import get_dependents, get_rels_path

from .markdown import one_line

VML = "{urn:schemas-microsoft-com:vml}"
EXCEL = "{urn:schemas-microsoft-com:office:excel}"
XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

WORKBOOK = "xl/workbook.xml"
VBA_PROJECT = "xl/vbaProject.bin"
DRAWING_REF = re.compile(rb"<(?:\w+:)?(drawing|legacyDrawing)\s[^>]*?\w+:id=[\"']([^\"']+)")


def _local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1]


class Package:
    def __init__(self, filepath: str):
        self.zip = zipfile.ZipFile(filepath)
        self.names = set(self.zip.namelist())
        self.sheet_paths = self._read_sheet_paths()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.zip.close()

    @property
    def has_vba(self) -> bool:
        return VBA_PROJECT in self.names

    def media(self):
        """Yield (path, data) for every embedded image."""
        for name in self.zip.namelist():
            if name.startswith("xl/media/"):
                yield name, self.zip.read(name)

    def _targets(self, path: str) -> dict:
        """Map relationship id -> part path for the parts that path links to."""
        rels = get_rels_path(path)
        if rels not in self.names:
            return {}
        return {rel.Id: rel.target for rel in get_dependents(self.zip, rels)}

    def _read_sheet_paths(self) -> dict:
        """Map sheet name -> part path. Part numbers do not follow sheet order."""
        result = {}
        try:
            targets = self._targets(WORKBOOK)
            for elem in ET.fromstring(self.zip.read(WORKBOOK)).iter():
                if _local_name(elem.tag) == "sheet":
                    for attr, value in elem.attrib.items():
                        if attr.startswith("{") and _local_name(attr) == "id":
                            if targets.get(value) in self.names:
                                result[elem.get("name")] = targets[value]
        except Exception:
            pass
        return result

    def cached_values(self, sheet_name: str, wanted) -> dict:
        """Map cell reference -> (type, raw text) of the last calculated values.

        Much cheaper than having openpyxl load the whole workbook a second time.
        """
        values = {}
        path = self.sheet_paths.get(sheet_name)
        if path is None:
            return values
        with self.zip.open(path) as f:
            for _, elem in ET.iterparse(f):
                tag = _local_name(elem.tag)
                if tag == "c":
                    ref = elem.get("r")
                    if ref in wanted:
                        for child in elem:
                            if _local_name(child.tag) == "v" and child.text is not None:
                                values[ref] = elem.get("t", "n"), child.text
                elif tag == "row":
                    elem.clear()
        return values

    def shapes(self, sheet_name: str) -> tuple:
        """Return (form controls, drawing objects) of a sheet as Markdown list lines."""
        path = self.sheet_paths.get(sheet_name)
        if path is None:
            return [], []
        controls, objects = [], []
        try:
            targets = self._targets(path)
            if not targets:
                return [], []
            xml = self.zip.read(path)
            tail = xml[max(xml.rfind(b"sheetData"), 0):]  # drawings come after the cells
            for tag, rel_id in DRAWING_REF.findall(tail):
                target = targets.get(rel_id.decode())
                if target not in self.names:
                    continue
                root = ET.fromstring(self.zip.read(target))
                if tag == b"drawing":
                    objects += [_describe_object(sp) for sp in root.iter(f"{XDR}sp")]
                else:
                    controls += filter(None, map(_describe_control, root.iter(f"{VML}shape")))
        except Exception:
            pass  # shapes are an extra; damaged ones must not lose the cells
        return controls, objects


def _describe_control(shape) -> str:
    data = shape.find(f"{EXCEL}ClientData")
    kind = data.get("ObjectType", "Shape") if data is not None else "Shape"
    if kind == "Note":
        return ""  # cell comments are listed separately
    textbox = shape.find(f"{VML}textbox")
    text = one_line("".join(textbox.itertext())) if textbox is not None else ""
    macro = data.findtext(f"{EXCEL}FmlaMacro") if data is not None else ""
    return _shape_line(f"**{kind}** `{shape.get('id', '')}`", text, macro)


def _describe_object(sp) -> str:
    props = sp.find(f"{XDR}nvSpPr/{XDR}cNvPr")
    name = props.get("name", "") if props is not None else ""
    text = one_line(" ".join(t.text or "" for t in sp.iter(f"{A}t")))
    return _shape_line(f"`{name}`", text, sp.get("macro"))


def _shape_line(label: str, text: str, macro) -> str:
    line = f"- {label}"
    if text:
        line += f' — text: "{text}"'
    if macro:
        line += f" — macro: `{macro}`"
    return line
