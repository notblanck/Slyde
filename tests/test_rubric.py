from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import yaml

from analyzer import analyze_deck
from rubric import RubricConfigError, load_rubrics, review_slides, rules_for


SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "small_sample.pptx"


class RubricTests(unittest.TestCase):
    def test_presentation_type_changes_which_findings_apply(self):
        slides = analyze_deck(SAMPLE)
        rubrics = load_rubrics()
        meeting = review_slides(slides, 5, rules_for(rubrics, "meeting"))
        academic = review_slides(slides, 5, rules_for(rubrics, "academic"))

        self.assertEqual(len(rubrics), 9)
        self.assertIn("text-density", {finding.rule_id for finding in meeting})
        self.assertNotIn("text-density", {finding.rule_id for finding in academic})
        self.assertIn("small-type", {finding.rule_id for finding in academic})
        self.assertNotIn("opening", {finding.rule_id for finding in meeting})

    def test_time_limit_is_ranked_first_and_omitted_if_unspecified(self):
        slides = analyze_deck(SAMPLE)
        rules = rules_for(load_rubrics(), "meeting")

        first = review_slides(slides, 1, rules)[0]
        self.assertEqual((first.rule_id, first.slide, first.severity), ("pace", None, "high"))
        self.assertNotIn("pace", {finding.rule_id for finding in review_slides(slides, None, rules)})

    def test_editing_yaml_changes_the_check_and_invalid_values_have_a_message(self):
        slides = analyze_deck(SAMPLE)
        with TemporaryDirectory() as temporary:
            directory = Path(temporary)
            path = directory / "general.yaml"
            rule = {
                "id": "my-word-limit", "severity": "medium", "description": "This slide is dense",
                "why": "Readers may miss the point.", "fix": "Move detail to notes.",
                "check": {"kind": "word_limit", "limit": 40},
            }
            data = {"label": "General", "rules": [rule]}
            path.write_text(yaml.safe_dump(data), encoding="utf-8")
            only = review_slides(slides, None, rules_for(load_rubrics(directory), "general"))
            self.assertEqual([finding.slide for finding in only], [1])

            rule["check"]["limit"] = 50
            path.write_text(yaml.safe_dump(data), encoding="utf-8")
            self.assertEqual(review_slides(slides, None, rules_for(load_rubrics(directory), "general")), [])

            rule["check"]["limit"] = "many"
            path.write_text(yaml.safe_dump(data), encoding="utf-8")
            with self.assertRaisesRegex(RubricConfigError, r"general.yaml, rule my-word-limit"):
                load_rubrics(directory)
