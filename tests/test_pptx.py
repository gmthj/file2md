from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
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
    assert "|  | Sales |\n| --- | --- |\n| Q1 | 5.0 |" in md
    assert md.endswith("**Notes:** speaker")
