import re
import zipfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image

from file2md.converter import convert
from file2md.converters.vba import extract_vba

SHAPE = (
    b'<xdr:absoluteAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    b' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:pos x="0" y="0"/>'
    b'<xdr:ext cx="9" cy="9"/><xdr:sp macro="DoIt"><xdr:nvSpPr><xdr:cNvPr id="9" name="Btn"/>'
    b"<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>"
)


def add_shape(src, dst):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name == "xl/drawings/drawing1.xml":
                data = re.sub(rb"(</(?:\w+:)?wsDr>)", SHAPE + rb"\1", data)
            zout.writestr(name, data)


def test_shape_is_listed_under_its_own_empty_sheet(tmp_path, png):
    wb = openpyxl.Workbook()
    wb.active.title = "First"
    wb.active["A1"] = 1
    wb.create_sheet("Second").add_image(Image(png), "A1")
    wb.save(tmp_path / "raw.xlsx")
    add_shape(tmp_path / "raw.xlsx", tmp_path / "t.xlsx")
    first, second = convert(str(tmp_path / "t.xlsx")).split("## Second")
    assert "Btn" not in first
    assert "`Btn` — macro: `DoIt`" in second
    assert "OCRTEXT" in second


def test_formulas_and_comments(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "a|b\nc", "=1+1"
    ws["A1"].comment = Comment("check this", "me")
    path = str(tmp_path / "t.xlsx")
    wb.save(path)
    md = convert(path)
    assert "| a\\|b c | `=1+1` |" in md
    assert "- `A1`: check this" in md
    assert "Shapes & Controls" not in md


def test_far_apart_cells_stay_small(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["XA900000"] = "x", "far"
    path = str(tmp_path / "t.xlsx")
    wb.save(path)
    assert convert(path) == "## Sheet\n\n| x |  |  |\n| --- | --- | --- |\n|  |  |  |\n|  |  | far |"


def test_calculated_values_and_formats(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "=0.1+0.2", "=TODAY()", "=1=1", 0.1 + 0.2
    ws["B1"].number_format = "yyyy-mm-dd"
    ws["E1"] = "docs"
    ws["E1"].hyperlink = "https://example.com"
    wb.save(tmp_path / "raw.xlsx")
    values = {b"A1": (b"", b"0.30000000000000004"), b"B1": (b"", b"46023"), b"C1": (b' t="b"', b"1")}
    with zipfile.ZipFile(tmp_path / "raw.xlsx") as zin, \
            zipfile.ZipFile(tmp_path / "t.xlsx", "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name == "xl/worksheets/sheet1.xml":
                for ref, (kind, value) in values.items():
                    data = re.sub(
                        rb'<c r="' + ref + rb'"([^>]*)>(<f>.*?</f>)<v ?/?>(</v>)?',
                        rb'<c r="' + ref + rb'"\1' + kind + rb">\2<v>" + value + rb"</v>", data)
            zout.writestr(name, data)
    assert convert(str(tmp_path / "t.xlsx")).splitlines()[2] == (
        "| 0.3 `=0.1+0.2` | 2026-01-01 `=TODAY()` | True `=1=1` | 0.3 "
        "| [docs](https://example.com) |"
    )


def test_vba_modules(monkeypatch):
    class FakeParser:
        def __init__(self, path):
            pass

        def extract_all_macros(self):
            return [("f", "VBA/M", "M.bas", 'Attribute VB_Name = "M"\nSub A()\nEnd Sub')] * 2

        def close(self):
            pass

    monkeypatch.setattr("oletools.olevba.VBA_Parser", FakeParser)
    assert extract_vba("x") == "### `M.bas` (VBA/M)\n\n```vba\nSub A()\nEnd Sub\n```"
