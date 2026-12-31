"""Generate a local PowerPoint test deck. Optional dependency: python-pptx==1.0.2."""

import argparse
import csv
import re
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches as inch, Pt

SOURCE = Path(__file__).resolve().parents[1] / "examples" / "weekly.csv"
INK, MUTED, BLUE, WHITE = "172A49", "576778", "365ACB", "FFFFFF"
USD = '"$"#,##0.00'


def read_data():
    with SOURCE.open(encoding="utf-8", newline="") as stream:
        rows = list(csv.DictReader(stream))
    if [row["week"] for row in rows] != [f"W{i:02}" for i in range(1, 13)]:
        raise ValueError("Expected W01 through W12 in order")
    for row in rows:
        for key in ("paid_usd", "refund_usd", "net_usd"):
            row[key] = Decimal(row[key])
        if row["net_usd"] != row["paid_usd"] - row["refund_usd"]:
            raise ValueError(f"Unbalanced amounts for {row['week']}")
    return rows


def label(slide, name, content, x, y, w, h, size, color=INK, bold=False, right=False):
    shape = slide.shapes.title if name == "ReportTitle" else None
    if shape is None:
        shape = slide.shapes.add_textbox(inch(x), inch(y), inch(w), inch(h))
    else:
        shape.left, shape.top, shape.width, shape.height = map(inch, (x, y, w, h))
    shape.name = name
    frame = shape.text_frame
    frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.auto_size = None
    p = frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT if right else PP_ALIGN.LEFT
    p.space_before = p.space_after = Pt(0)
    run = p.add_run()
    run.text = content
    run.font.name = "Calibri"
    run.font.size, run.font.bold = Pt(size), bold
    run.font.color.rgb = RGBColor.from_string(color)


def line_chart(slide, rows, key, name, width, color):
    # Different series make an accidental style-and-data copy detectable.
    data = CategoryChartData(number_format=USD)
    data.categories = [r["week"] for r in rows]
    data.add_series(key, [r[key] for r in rows])
    frame = slide.shapes.add_chart(XL_CHART_TYPE.LINE, inch(.74), inch(2.04),
                                   inch(11.85), inch(4.54), data)
    frame.name = name
    chart = frame.chart
    chart.has_legend = chart.has_title = False
    series = chart.series[0]
    series.format.line.width = Pt(width)
    series.format.line.color.rgb = RGBColor.from_string(color)
    axis = chart.value_axis
    axis.minimum_scale, axis.maximum_scale, axis.major_unit = 15000, 35000, 5000
    axis.tick_labels.number_format = '"$"#,##0'
    axis.has_major_gridlines = True
    axis.major_gridlines.format.line.color.rgb = RGBColor.from_string("DCE3F0")
    for axis in (chart.category_axis, chart.value_axis):
        font = axis.tick_labels.font
        font.name, font.size = "Calibri", Pt(14)
        font.color.rgb = RGBColor.from_string(MUTED)


def stable_zip(data):
    """Remove the time of execution from both the PPTX and embedded XLSX files."""
    buf = BytesIO()
    with ZipFile(BytesIO(data)) as src, ZipFile(buf, "w") as dst:
        for name in sorted(src.namelist()):
            item = src.read(name)
            if name.endswith(".xlsx"):
                item = stable_zip(item)
            elif name == "docProps/core.xml":
                item = re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"2026-01-01T00:00:00Z", item)
            dst.writestr(ZipInfo(name, (2026, 1, 1, 0, 0, 0)), item, ZIP_DEFLATED)
    return buf.getvalue()


def build():
    rows = read_data()
    doc = Presentation()
    doc.slide_width, doc.slide_height = inch(40 / 3), inch(7.5)
    meta = doc.core_properties
    meta.author = meta.last_modified_by = "Office Sidecar Fixture"
    meta.title, meta.comments = "Weekly sales | All markets", "Synthetic test data"

    def page(title, note):
        slide = doc.slides.add_slide(doc.slide_layouts[5])
        n = len(doc.slides)
        slide.notes_slide.notes_text_frame.text = note
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(INK if n == 1 else WHITE)
        accent = "97BCFF" if n == 1 else BLUE
        label(slide, "Section", "NORTH / WEEKLY REVIEW", .8, .4, 6, .3, 13, accent, True)
        label(slide, "Folio", f"{n:02}  /  05", 10.5, .4, 2, .3, 13, accent, True, True)
        label(slide, "ReportTitle", title, .8, 1.1, 11.8, .72, 34, WHITE if n == 1 else INK, True)
        label(slide, "Source", "Synthetic data   /   All markets   /   W01–W12   /   USD",
              .8, 6.87, 11.8, .32, 13, "AFBFDB" if n == 1 else MUTED)
        return slide

    cover = page("Twelve weeks of sales", "All markets. The amounts are synthetic.")
    label(cover, "NetTotal", f"${sum(r['net_usd'] for r in rows):,.2f}",
          .74, 2.65, 11.8, 1.4, 78, WHITE, True)
    label(cover, "Caption", "Net sales after refunds", .8, 4.16, 11.8, .55, 24, "B4C9F8")

    source = page("Payments before refunds", "Reference chart. Amounts are gross payments.")
    line_chart(source, rows, "paid_usd", "StyleGuide", 1.5, BLUE)

    detail = page("Week 09 reconciliation", "Net sales equal payments less refunds.")
    for i, (title, key) in enumerate([("Payments", "paid_usd"), ("Refunds", "refund_usd"),
                                      ("Net sales", "net_usd")]):
        color = BLUE if i == 2 else INK
        label(detail, key + "Label", title, .8, 2.35 + 1.22*i, 5, .76, 26, color, i == 2)
        label(detail, key, f"${rows[8][key]:,.2f}", 6, 2.35 + 1.22*i, 6.4, .76, 34,
              color, i == 2, True)

    delta = page("Change in net sales", "Week 09 compared with Week 08.")
    change = rows[8]["net_usd"] - rows[7]["net_usd"]
    label(delta, "NetDelta", f"{'−' if change < 0 else '+'}${abs(change):,.2f}",
          .74, 2.55, 11.8, 1.2, 66, BLUE, True)
    label(delta, "Comparison", f"W08   ${rows[7]['net_usd']:,.2f}      →      W09   ${rows[8]['net_usd']:,.2f}",
          .8, 4.11, 11.8, .64, 24)

    target = page("Net sales after refunds", "Preserve this note. Week 09 is net of refunds.")
    line_chart(target, rows, "net_usd", "NetTrend", 1.0, MUTED)
    buf = BytesIO()
    doc.save(buf)
    return stable_zip(buf.getvalue())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", type=Path)
    path = parser.parse_args().destination
    if path.suffix.lower() != ".pptx" or path.name.startswith("~$"):
        parser.error("Choose a new .pptx file")
    try:
        payload = build()
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("xb") as stream:
            stream.write(payload)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    print(f"Created {path}")


if __name__ == "__main__":
    main()
