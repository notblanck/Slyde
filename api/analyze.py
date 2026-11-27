"""Accept a PowerPoint upload and return the analyzer's report as JSON."""

from dataclasses import asdict
from email import policy
from email.parser import BytesParser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler
from io import BytesIO
import json
import math
from pathlib import Path, PurePath
from zipfile import BadZipFile, ZipFile

from lxml.etree import XMLSyntaxError
from pptx.exc import PackageNotFoundError

from analyzer import analyze_deck
from slyde import format_report


MAX_REQUEST_BYTES = 4_000_000
MAX_UNPACKED_BYTES = 64 * 1024 * 1024
MAX_PACKAGE_FILES = 3_000
MAX_TITLES_CHARS = 300
SAMPLE_PATH = Path(__file__).resolve().parents[1] / "samples" / "small_sample.pptx"


class UploadError(ValueError):
    """An input error that can be shown to the person uploading the deck."""


def _read_form(content_type, body):
    message = BytesParser(policy=policy.default).parsebytes(
        b"Content-Type: " + content_type.encode("ascii") + b"\r\n\r\n" + body
    )
    if message.get_content_type() != "multipart/form-data" or not message.is_multipart():
        raise UploadError("Use the upload form to choose a PowerPoint file.")
    return {
        part.get_param("name", header="content-disposition"): part
        for part in message.iter_parts()
    }


def _form_text(form, name, max_length):
    part = form.get(name)
    if part is None:
        return ""
    payload = part.get_payload(decode=True)
    if payload is None:
        raise UploadError("Use the upload form to enter the presentation details.")
    text = payload.decode("utf-8", errors="replace")
    return " ".join(text.split())[:max_length]


def _read_upload(form):
    upload = form.get("deck")
    filename = (upload.get_filename() or "") if upload else ""
    filename = PurePath(filename.replace("\\", "/")).name
    if not filename.lower().endswith(".pptx") or len(filename) > 255:
        raise UploadError("Choose a PowerPoint file ending in .pptx.")

    # A small compressed upload can expand into a much larger archive.
    payload = upload.get_payload(decode=True)
    if payload is None:
        raise UploadError("Choose a PowerPoint file ending in .pptx.")
    source = BytesIO(payload)
    with ZipFile(source) as package:
        files = package.infolist()
        if len(files) > MAX_PACKAGE_FILES or sum(item.file_size for item in files) > MAX_UNPACKED_BYTES:
            raise UploadError("This deck is too large to analyze online. Try the Slyde command line.")
    source.seek(0)
    return " ".join(filename.split()), source


def analyze_upload(content_type, body):
    form = _read_form(content_type, body)
    filename, source = _read_upload(form)

    time_limit = _form_text(form, "minutes", 30)
    try:
        minutes = float(time_limit) if time_limit else None
        if minutes is not None and (not math.isfinite(minutes) or not 0.1 <= minutes <= 1440):
            raise ValueError
    except ValueError as error:
        raise UploadError("Enter a time limit between 0.1 and 1440 minutes.") from error

    context = {
        "Presentation type": _form_text(form, "presentation_type", 100),
        "Audience": _form_text(form, "audience", 200),
        "Goal": _form_text(form, "goal", 500),
    }
    slides = analyze_deck(source)
    rows = []
    for slide in slides:
        slide.title = slide.title[:MAX_TITLES_CHARS]
        row = asdict(slide)
        del row["text"]
        row["words_per_visual"] = slide.words_per_visual
        rows.append(row)

    return {
        "filename": filename,
        "minutes": minutes,
        "presentation_type": context["Presentation type"],
        "slides": rows,
        "report": format_report(filename, slides, minutes, context),
    }


class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        sample = SAMPLE_PATH.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation")
        self.send_header("Content-Disposition", 'attachment; filename="slyde-sample.pptx"')
        self.send_header("Content-Length", str(len(sample)))
        self.end_headers()
        self.wfile.write(sample)

    def do_POST(self):
        length = self.headers.get("Content-Length", "")
        if not length.isascii() or not length.isdecimal() or len(length) > 12:
            self._json(HTTPStatus.BAD_REQUEST, {"error": "Choose a .pptx file to upload."})
            return
        if int(length) > MAX_REQUEST_BYTES:
            self._json(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, {"error": "The online upload limit is 3.9 MB."})
            return

        try:
            result = analyze_upload(self.headers.get("Content-Type", ""), self.rfile.read(int(length)))
        except UploadError as error:
            self._json(HTTPStatus.BAD_REQUEST, {"error": str(error)})
        except (BadZipFile, KeyError, OSError, PackageNotFoundError, XMLSyntaxError, RuntimeError, ValueError):
            self._json(HTTPStatus.BAD_REQUEST, {"error": "Slyde couldn’t read this PowerPoint file."})
        else:
            self._json(HTTPStatus.OK, result)

    def _json(self, status, data):
        body = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)
