"""Create a structurally and visually different integration-test PPTX."""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "second_design.pptx"
IMAGE_PATH = ROOT / "second_design_asset.png"


def _make_image(path: Path) -> None:
    image = Image.new("RGB", (720, 480), "#e8f0ea")
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, 720, 125), fill="#253b53")
    draw.ellipse((450, 170, 680, 400), fill="#e56b45", outline="#9f3a2a", width=8)
    draw.polygon([(80, 400), (260, 155), (410, 400)], fill="#61a57b")
    draw.text((40, 35), "SECOND TEST — ASSET", fill="white")
    image.save(path)


def create() -> Path:
    _make_image(IMAGE_PATH)
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Slide 1: new 4:3 canvas, dark/navy title treatment, custom typography and shapes.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = RGBColor(24, 45, 67)
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(5.8), Inches(10), Inches(1.7))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor(43, 91, 102)
    band.line.fill.background()
    title = slide.shapes.add_textbox(Inches(0.8), Inches(1.4), Inches(8.3), Inches(1.2)).text_frame
    title.text = "A DIFFERENT PRESENTATION"
    title.paragraphs[0].font.name = "DejaVu Sans"
    title.paragraphs[0].font.size = Pt(31)
    title.paragraphs[0].font.bold = True
    title.paragraphs[0].font.color.rgb = RGBColor(244, 233, 200)
    subtitle = slide.shapes.add_textbox(Inches(0.85), Inches(2.75), Inches(7.7), Inches(0.7)).text_frame
    subtitle.text = "Three slides • 4:3 canvas • native chart and table"
    subtitle.paragraphs[0].font.name = "Liberation Sans"
    subtitle.paragraphs[0].font.size = Pt(17)
    subtitle.paragraphs[0].font.color.rgb = RGBColor(203, 221, 226)

    # Slide 2: editable table plus a cropped picture and accent callout.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    heading = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(8.7), Inches(0.65)).text_frame
    heading.text = "Native table + picture crop"
    heading.paragraphs[0].font.name = "Liberation Sans"
    heading.paragraphs[0].font.size = Pt(24)
    heading.paragraphs[0].font.color.rgb = RGBColor(37, 59, 83)
    table = slide.shapes.add_table(3, 3, Inches(0.55), Inches(1.25), Inches(5.3), Inches(3.0)).table
    rows = [["Quarter", "Index", "Signal"], ["Q1", "108", "Rising"], ["Q2", "121", "Stable"]]
    for row_i, row in enumerate(rows):
        for col_i, value in enumerate(row):
            cell = table.cell(row_i, col_i)
            cell.text = value
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.name = "Liberation Sans"
                paragraph.font.size = Pt(15 if row_i == 0 else 13)
                paragraph.font.bold = row_i == 0
                paragraph.alignment = PP_ALIGN.CENTER
    picture = slide.shapes.add_picture(str(IMAGE_PATH), Inches(6.1), Inches(1.3), width=Inches(3.35), height=Inches(2.75))
    picture.crop_left = 0.12
    picture.crop_right = 0.08
    accent = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.15), Inches(4.65), Inches(3.1), Inches(0.85))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(229, 107, 69)
    accent.line.color.rgb = RGBColor(159, 58, 42)
    accent.text_frame.text = "Editable content"
    accent.text_frame.paragraphs[0].font.size = Pt(16)
    accent.text_frame.paragraphs[0].font.bold = True

    # Slide 3: native chart, deliberately different color palette and typography.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    chart_title = slide.shapes.add_textbox(Inches(0.55), Inches(0.3), Inches(8.6), Inches(0.7)).text_frame
    chart_title.text = "Quarterly activity — native chart"
    chart_title.paragraphs[0].font.name = "DejaVu Sans"
    chart_title.paragraphs[0].font.size = Pt(23)
    data = CategoryChartData()
    data.categories = ["Q1", "Q2", "Q3", "Q4"]
    data.add_series("Observed", (18, 26, 22, 35))
    data.add_series("Baseline", (15, 18, 20, 24))
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(0.8), Inches(1.25), Inches(8.5), Inches(5.3), data
    ).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.has_title = False
    chart.category_axis.tick_labels.font.name = "Liberation Sans"
    chart.category_axis.tick_labels.font.size = Pt(12)
    chart.value_axis.tick_labels.font.size = Pt(11)

    prs.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    print(create())
