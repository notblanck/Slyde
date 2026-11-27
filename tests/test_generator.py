from io import BytesIO
from pathlib import Path
import unittest

from pptx import Presentation

from analyzer import analyze_presentation
from generator import create_revision
from rubric import load_rubrics, review_slides, rules_for


SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "small_sample.pptx"


def revise(original, presentation_type, minutes=5, goal=""):
    slides = analyze_presentation(original)
    rubrics = load_rubrics()
    rules = rules_for(rubrics, presentation_type)
    findings = review_slides(slides, minutes, rules)
    result = create_revision(original, slides, rules, rubrics[presentation_type]["revision"], findings, goal=goal, minutes=minutes)
    return result, Presentation(BytesIO(result.pptx))


class GeneratorTests(unittest.TestCase):
    def test_rebuilds_with_less_text_notes_editable_visuals_and_original_chart_data(self):
        original = Presentation(SAMPLE)
        output, editable = revise(original, "meeting", goal="Choose a pilot owner")
        revised = analyze_presentation(editable)

        self.assertEqual(output.slide_count, 5)
        self.assertEqual(len(original.slides), 3)
        self.assertTrue(all(slide.word_count < 40 and slide.bullet_count == 0 for slide in revised))
        self.assertTrue(all(min(slide.font_sizes_pt) >= 18 for slide in revised))
        self.assertTrue(all(slide.visual_count >= 1 for slide in revised))
        self.assertTrue(all(slide.notes_slide.notes_text_frame.text.startswith("Say:") for slide in editable.slides))
        self.assertIn("Choose a pilot owner", revised[-1].text)
        self.assertIn("two weeks", " ".join(slide.text for slide in revised))
        self.assertIn("collecting feedback", " ".join(slide.text for slide in revised))
        self.assertIn("who maintains the checklist?", revised[3].text)
        self.assertTrue(any("Moved" in note or "Editing decisions" in note for note in (
            slide.notes_slide.notes_text_frame.text for slide in editable.slides
        )))

        source_chart = next(shape.chart for shape in original.slides[1].shapes if shape.has_chart)
        revised_chart = next(shape.chart for shape in editable.slides[2].shapes if shape.has_chart)
        self.assertEqual(tuple(source_chart.series[0].values), tuple(revised_chart.series[0].values))
        self.assertEqual(
            [item.label for item in source_chart.plots[0].categories],
            [item.label for item in revised_chart.plots[0].categories],
        )

    def test_no_source_ask_uses_explicit_placeholder_and_short_timing_gets_fewer_slides(self):
        original = Presentation()
        source = original.slides.add_slide(original.slide_layouts[1])
        source.shapes.title.text = "Jetpack research"
        source.placeholders[1].text = "The project is in its early stages."
        output, editable = revise(original, "pitch", minutes=1)

        self.assertEqual(output.slide_count, 2)
        self.assertIn("[ADD: amount to raise", analyze_presentation(editable)[-1].text)
        self.assertTrue(any("[ADD:" in line for line in output.changes))
