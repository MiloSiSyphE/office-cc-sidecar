"""Offline contract checks for the optional PowerPoint fixture generator."""

import csv
from io import BytesIO
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree
from zipfile import ZipFile

try:
    from pptx import Presentation
    from pptx.enum.chart import XL_CHART_TYPE
except ImportError:
    Presentation = None

ROOT = Path(__file__).resolve().parents[1]


def generate(path):
    return subprocess.run([sys.executable, str(ROOT / "tools/make_fixture.py"), str(path)],
                          capture_output=True, timeout=30)


@unittest.skipIf(Presentation is None, "Optional dependency python-pptx unavailable")
class FixtureTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        cls.path = Path(temp.name) / "new" / "A.pptx"
        result = generate(cls.path)
        if result.returncode:
            raise AssertionError(result.stderr)

    def test_repeatable_without_overwrite(self):
        second = self.path.with_name("B.pptx")
        result = generate(second)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.path.read_bytes(), second.read_bytes())
        second.write_bytes(b"existing file")
        self.assertNotEqual(generate(second).returncode, 0)
        self.assertEqual(second.read_bytes(), b"existing file")

    def test_editable_charts_title_and_notes(self):
        slides = Presentation(self.path).slides
        self.assertEqual(len(slides), 5)
        self.assertEqual(slides[4].shapes.title.name, "ReportTitle")
        self.assertEqual(slides[4].shapes.title.text, "Net sales after refunds")
        self.assertEqual(slides[4].notes_slide.notes_text_frame.text,
                         "Preserve this note. Week 09 is net of refunds.")
        with (ROOT / "examples/weekly.csv").open(encoding="utf-8", newline="") as stream:
            rows = list(csv.DictReader(stream))
        for page, name, field, width, rgb, week9 in (
            (2, "StyleGuide", "paid_usd", 1.5, "365ACB", 29519.42),
            (5, "NetTrend", "net_usd", 1.0, "576778", 22748.31),
        ):
            with self.subTest(page=page):
                shapes = slides[page - 1].shapes
                self.assertEqual(len({s.name for s in shapes}), len(shapes))
                chart_shape, = [s for s in shapes if s.has_chart]
                self.assertEqual(chart_shape.name, name)
                chart = chart_shape.chart
                self.assertEqual(chart.chart_type, XL_CHART_TYPE.LINE)
                self.assertEqual([c.label for c in chart.plots[0].categories],
                                 [f"W{i:02}" for i in range(1, 13)])
                series, = chart.series
                self.assertEqual(series.name, field)
                self.assertEqual(list(series.values), [float(r[field]) for r in rows])
                self.assertEqual(series.values[8], week9)
                self.assertEqual(series.format.line.width.pt, width)
                self.assertEqual(str(series.format.line.color.rgb), rgb)
                # Verify the editable data workbook as well as the chart cache.
                with ZipFile(BytesIO(chart.part.chart_workbook.xlsx_part.blob)) as book:
                    sheet = ElementTree.fromstring(book.read("xl/worksheets/sheet1.xml"))
                    self.assertEqual(float(sheet.find(".//{*}c[@r='B10']/{*}v").text), week9)


if __name__ == "__main__":
    unittest.main()
