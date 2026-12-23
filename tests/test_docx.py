from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from file2md.converter import convert


def render(doc, tmp_path):
    path = str(tmp_path / "t.docx")
    doc.save(path)
    return convert(path)


def test_image_is_output_in_place(tmp_path, png):
    doc = Document()
    para = doc.add_paragraph("before")
    para.add_run().add_picture(png)
    para.add_run("after")
    md = render(doc, tmp_path)
    assert md.index("before") < md.index("**Image:**") < md.index("OCRTEXT") < md.index("after")


def test_missing_tesseract_is_reported(tmp_path, png, no_tesseract):
    doc = Document()
    doc.add_picture(png)
    assert "Tesseract not installed" in render(doc, tmp_path)


def test_list_stays_before_table(tmp_path):
    doc = Document()
    doc.add_paragraph("item", style="List Bullet")
    doc.add_table(1, 1).cell(0, 0).text = "cell"
    assert render(doc, tmp_path) == "- item\n\n| cell |\n| --- |"


def test_numbered_and_nested_lists(tmp_path):
    doc = Document()
    doc.add_paragraph("one", style="List Number")
    doc.add_paragraph("sub", style="List Bullet 2")
    doc.add_paragraph("two", style="List Number")
    assert render(doc, tmp_path) == "1. one\n    - sub\n2. two"


def test_hyperlink_text_is_kept(tmp_path):
    doc = Document()
    para = doc.add_paragraph("see ")
    link = OxmlElement("w:hyperlink")
    reltype = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
    link.set(qn("r:id"), doc.part.relate_to("https://example.com", reltype, is_external=True))
    run = para.add_run("here")._r
    link.append(run)
    para._p.append(link)
    assert render(doc, tmp_path) == "see [here](https://example.com)"


def test_bold_needs_every_run_bold(tmp_path):
    doc = Document()
    para = doc.add_paragraph()
    para.add_run("Bold").bold = True
    para.add_run(" tail")
    doc.add_paragraph().add_run("All").bold = True
    assert render(doc, tmp_path) == "Bold tail\n\n**All**"


def test_table_cell_newlines_and_images(tmp_path, png):
    doc = Document()
    cells = doc.add_table(1, 2).rows[0].cells
    cells[0].text = "a\nb|c"
    cells[1].paragraphs[0].add_run().add_picture(png)
    md = render(doc, tmp_path)
    assert md.startswith("| a b\\|c |  |\n| --- | --- |\n\n**Image:**")


def test_content_control_kept_and_deleted_text_dropped(tmp_path):
    doc = Document()
    body = doc.element.body
    body.insert(0, parse_xml(
        f"<w:sdt {nsdecls('w')}><w:sdtContent><w:p>"
        "<w:r><w:t>kept</w:t></w:r>"
        "<w:moveFrom><w:r><w:t>moved</w:t></w:r></w:moveFrom>"
        "</w:p></w:sdtContent></w:sdt>"
    ))
    assert render(doc, tmp_path) == "kept"


def body_xml(xml):
    doc = Document()
    math = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
    for elem in reversed(parse_xml(f"<w:body {nsdecls('w')} {math}>{xml}</w:body>")):
        doc.element.body.insert(0, elem)
    return doc


def test_equation_becomes_latex(tmp_path):
    doc = body_xml(
        "<w:p><m:oMath><m:f><m:num><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>"
        "<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:num>"
        "<m:den><m:r><m:t>3</m:t></m:r></m:den></m:f></m:oMath></w:p>"
    )
    assert render(doc, tmp_path) == r"$\frac{x^{2}}{3}$"


def test_merged_cells_keep_columns_aligned(tmp_path):
    doc = Document()
    table = doc.add_table(3, 3)
    for r in range(3):
        for c in range(3):
            table.cell(r, c).text = f"{r}{c}"
    table.cell(0, 1).merge(table.cell(0, 2)).text = "wide"
    table.cell(1, 0).merge(table.cell(2, 0)).text = "tall"
    assert render(doc, tmp_path).splitlines() == [
        "| 00 | wide |  |", "| --- | --- | --- |", "| tall | 11 | 12 |", "|  | 21 | 22 |",
    ]


def test_custom_style_inherits_heading(tmp_path):
    doc = Document()
    style = doc.styles.add_style("Chapter", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Heading 2"]
    doc.add_paragraph("One", style="Chapter")
    assert render(doc, tmp_path) == "## One"


def test_comments(tmp_path):
    doc = Document()
    run = doc.add_paragraph("text").runs[0]
    doc.add_comment(run, text="check", author="Reviewer")
    assert render(doc, tmp_path) == "text[^c1]\n\n[^c1]: Comment by Reviewer: check"
