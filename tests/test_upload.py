from base64 import b64decode
from io import BytesIO
from pathlib import Path
import unittest

from pptx import Presentation

from api.analyze import UploadError, analyze_upload


SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "small_sample.pptx"
CONTENT_TYPE = "multipart/form-data; boundary=slyde-form-boundary"


def upload_body(filename="sample.pptx", minutes="5"):
    parts = [
        f'Content-Disposition: form-data; name="deck"; filename="{filename}"\r\n\r\n'.encode()
        + SAMPLE.read_bytes(),
        b'Content-Disposition: form-data; name="presentation_type"\r\n\r\nmeeting',
        b'Content-Disposition: form-data; name="audience"\r\n\r\nTeam leads',
        f'Content-Disposition: form-data; name="minutes"\r\n\r\n{minutes}'.encode(),
    ]
    boundary = b"--slyde-form-boundary"
    return b"".join(boundary + b"\r\n" + part + b"\r\n" for part in parts) + boundary + b"--\r\n"


class UploadTests(unittest.TestCase):
    def test_returns_report_and_measurements_for_browser_upload(self):
        result = analyze_upload(CONTENT_TYPE, upload_body())

        self.assertEqual(len(result["slides"]), 3)
        self.assertEqual(result["slides"][1]["charts"], 1)
        self.assertNotIn("text", result["slides"][0])
        self.assertIn("Presentation type: Business meeting or team update", result["report"])
        self.assertIn("Audience: Team leads", result["report"])
        self.assertIn("0.60 slides/min", result["report"])
        self.assertIn("The update has too much detail for a live meeting", result["report"])
        self.assertEqual(result["findings"][0]["slide"], 1)
        self.assertEqual(result["corrected_slide_count"], 5)
        self.assertEqual(len(Presentation(BytesIO(b64decode(result["corrected_deck"]))).slides), 5)
        self.assertIn("What changed and why", result["report"])

    def test_rejects_upload_with_wrong_extension(self):
        with self.assertRaisesRegex(UploadError, r"ending in .pptx"):
            analyze_upload(CONTENT_TYPE, upload_body(filename="sample.pdf"))

    def test_rejects_nonfinite_time_limit(self):
        with self.assertRaisesRegex(UploadError, r"Enter a time limit"):
            analyze_upload(CONTENT_TYPE, upload_body(minutes="Infinity"))
