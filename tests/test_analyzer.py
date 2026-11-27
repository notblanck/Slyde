from io import BytesIO
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from analyzer import analyze_deck


PROJECT = Path(__file__).resolve().parents[1]


class AnalyzerTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.path = self.directory / "test.pptx"

    def test_counts_explicit_and_inherited_bullets_and_font_sizes(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[1])
        slide.shapes.title.text = "The pilot cuts delays"
        frame = slide.placeholders[1].text_frame
        frame.text = "First finding"
        frame.paragraphs[0].font.size = Pt(20)
        second = frame.add_paragraph()
        second.text = "Second finding"
        second.runs[0].font.size = Pt(11.5)
        no_bullet = frame.add_paragraph()
        no_bullet.text = "Plain conclusion"
        no_bullet._p.get_or_add_pPr().append(OxmlElement("a:buNone"))
        slide.notes_slide.notes_text_frame.text = "These words are only spoken."
        deck.save(self.path)

        result = analyze_deck(self.path)[0]

        self.assertEqual(result.word_count, 10)
        self.assertEqual(result.bullet_count, 2)
        self.assertEqual(result.font_sizes_pt, [11.5, 20, 32, 44])
        self.assertEqual(result.unknown_font_runs, 0)
        self.assertEqual(result.title_type, "Likely takeaway")
        self.assertIsNone(result.words_per_visual)

    def test_counts_grouped_drawings_pictures_charts_and_tables(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        group = slide.shapes.add_group_shape()
        first = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(1), Inches(1))
        first.text = "Step one"
        group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), 0, Inches(1), Inches(1))
        image = BytesIO()
        Image.new("RGB", (10, 10)).save(image, format="PNG")
        image.seek(0)
        group.shapes.add_picture(image, 0, Inches(2))
        data = CategoryChartData()
        data.categories = ["North"]
        data.add_series("Visits", (1,))
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(2), Inches(1), data)
        table = slide.shapes.add_table(1, 1, 0, Inches(3), Inches(2), Inches(1)).table
        table.cell(0, 0).text = "One result"
        deck.save(self.path)

        result = analyze_deck(self.path)[0]

        self.assertEqual((result.images, result.charts, result.diagrams, result.tables), (1, 1, 1, 1))
        self.assertEqual(result.word_count, 4)
        self.assertEqual(result.words_per_visual, 1)

    def test_counts_smartart_frames(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape = slide.shapes.add_table(1, 1, 0, 0, Inches(1), Inches(1))
        # A SmartArt object is identified by its graphic data URI.
        data = shape.element.find(f"{qn('a:graphic')}/{qn('a:graphicData')}")
        data.remove(data[0])
        data.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/diagram")
        deck.save(self.path)

        result = analyze_deck(self.path)[0]

        self.assertEqual(result.diagrams, 1)
        self.assertEqual(result.tables, 0)

    def test_estimates_custom_title_and_counts_manual_bullets(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        date = slide.shapes.add_textbox(0, 0, Inches(2), Inches(1))
        date.text_frame.text = "November 2026"
        title = slide.shapes.add_textbox(0, Inches(1), Inches(3), Inches(1))
        title.text_frame.text = "Project status"
        title.text_frame.paragraphs[0].font.size = Pt(32)
        body = slide.shapes.add_textbox(0, Inches(3), Inches(3), Inches(2))
        body.text_frame.text = "• Build the sample\v- Ask for feedback"
        deck.save(self.path)

        result = analyze_deck(self.path)[0]

        self.assertEqual(result.title, "Project status")
        self.assertEqual(result.title_type, "Likely label")
        self.assertEqual(result.bullet_count, 2)

    def test_cli_writes_a_report_for_the_small_sample(self):
        output = self.directory / "sample_report.md"
        revised = self.directory / "revised.pptx"
        result = subprocess.run(
            [sys.executable, str(PROJECT / "slyde.py"), str(PROJECT / "samples/small_sample.pptx"),
             "--type", "meeting", "--minutes", "5", "--report", str(output), "--deck-output", str(revised)],
            check=True, capture_output=True, text=True,
        )

        self.assertIn("Analyzed 3 slide(s)", result.stdout)
        report = output.read_text(encoding="utf-8")
        self.assertIn("0.60 slides/min", report)
        self.assertIn("Likely takeaway", report)
        self.assertIn("Words per visual", report)
        self.assertIn("The update has too much detail for a live meeting", report)
        self.assertIn("What changed and why", report)
        self.assertEqual(len(Presentation(revised).slides), 5)

    def test_cli_rejects_invalid_pptx_without_writing_report(self):
        self.path.write_text("Not a PowerPoint file", encoding="utf-8")
        output = self.directory / "report.md"
        result = subprocess.run(
            [sys.executable, str(PROJECT / "slyde.py"), str(self.path), "--report", str(output)],
            capture_output=True, text=True,
        )

        self.assertEqual(result.returncode, 2)
        self.assertIn("could not read", result.stderr)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
