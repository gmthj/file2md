from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches

from file2md.converter import convert


def test_all_shape_kinds(tmp_path, png):
    size = (0, 0, Inches(1), Inches(1))
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Title"
    slide.shapes.add_table(1, 1, *size).table.cell(0, 0).text = "cell"
    slide.shapes.add_group_shape().shapes.add_textbox(*size).text_frame.text = "grouped"
    slide.shapes.add_picture(png, 0, 0)
    data = CategoryChartData()
    data.categories = ["Q1"]
    data.add_series("Sales", [5])
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *size, data)
    slide.notes_slide.notes_text_frame.text = "speaker"
    path = str(tmp_path / "t.pptx")
    prs.save(path)
    md = convert(path)
    assert md.startswith("## Slide 1\n\n### Title\n\n| cell |")
    assert md.count("Title") == 1
    assert "- grouped" in md
    assert "OCRTEXT" in md
    assert "|  | Sales |\n| --- | --- |\n| Q1 | 5 |" in md
    assert md.endswith("**Notes:** speaker")


def test_repeated_logo_is_read_once_and_links_are_kept(tmp_path, png):
    prs = Presentation()
    for _ in range(3):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(png, 0, 0)
    run = slide.shapes.add_textbox(0, 0, 1, 1).text_frame.paragraphs[0].add_run()
    run.text = "site"
    run.hyperlink.address = "https://example.com"
    slide._element.set("show", "0")
    path = str(tmp_path / "t.pptx")
    prs.save(path)
    md = convert(path)
    assert md.count("OCRTEXT") == 1
    assert md.count("(repeated, see above)") == 2
    assert "- [site](https://example.com)" in md
    assert "## Slide 3 (hidden)" in md


def test_smartart_text(tmp_path):
    dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    data = Part(
        PackURI("/ppt/diagrams/data1.xml"),
        "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
        prs.part.package,
        f'<dgm:dataModel xmlns:dgm="{dgm}" xmlns:a="{a}"><dgm:ptLst><dgm:pt modelId="1"><dgm:t>'
        "<a:bodyPr/><a:p><a:r><a:t>Step one</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst>"
        "</dgm:dataModel>".encode(),
    )
    rid = slide.part.relate_to(data, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData")
    frame = slide.shapes.add_table(1, 1, 0, 0, 1, 1)._element
    graphic = frame.find(f".//{{{a}}}graphicData")
    graphic.set("uri", dgm)
    graphic.remove(graphic[0])
    graphic.append(etree.fromstring(
        f'<dgm:relIds xmlns:dgm="{dgm}" xmlns:r="http://schemas.openxmlformats.org/'
        f'officeDocument/2006/relationships" r:dm="{rid}"/>'
    ))
    path = str(tmp_path / "t.pptx")
    prs.save(path)
    assert convert(path) == "## Slide 1\n\n- Step one"
