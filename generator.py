"""Rebuild a shorter, editable PowerPoint using material from the original."""

from dataclasses import dataclass
from io import BytesIO
import math
import re

from PIL import Image, ImageOps, UnidentifiedImageError
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from analyzer import MANUAL_BULLET, TAKEAWAY_VERB, WORD, _walk_shapes


WIDTH = 13.333
HEIGHT = 7.5
PAPER = RGBColor.from_string("F3F6F2")
INK = RGBColor.from_string("192E2A")
GREEN = RGBColor.from_string("16644D")
MINT = RGBColor.from_string("DDEDE2")
WHITE = RGBColor.from_string("FFFFFF")
FONT = "Arial"
HEADLINE_CHARS = 88
HEADLINE_WORDS = 15
LINE_CHARS = 132
CHART_TYPES = {
    XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.COLUMN_STACKED,
    XL_CHART_TYPE.BAR_CLUSTERED, XL_CHART_TYPE.BAR_STACKED,
    XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS,
}
ACTION = re.compile(r"\b(approve|decide|choose|vote|please|agree|try|contact|join|raise|raising|next step|call to action)\b", re.I)
SLIDE_REFERENCE = re.compile(r"\b(next|previous|following|this|last) slide\b", re.I)
NON_CONTENT = re.compile(r"^(agenda|contents|table of contents|references|disclaimer|copyright|legal information|thank you|any questions|questions|q&a)[.!?]?$", re.I)
FRONT_MATTER = re.compile(r"^(legal information|general information for (lecturers|presenters|instructors)|copyright notice)$", re.I)
DECK_METADATA = re.compile(r"^(all content from this presentation|this presentation is licensed|last update:)", re.I)
SENTENCE_BREAK = re.compile(r"(?<=[.!?])\s+(?=[A-Z])")
ACTION_VERB = re.compile(r"\b(ask|carry|compare|decide|document|look|meet|open|publish|search|share|tested|used)\b", re.I)
OPEN_POINT = re.compile(r"^(open question|risk|limitation|blocker|unresolved)\b", re.I)
KEY_FIGURE = re.compile(
    r"\b(?:\d+(?:[.,]\d+)?|one|two|three|four|five|six|seven|eight|nine|ten)\s+"
    r"(?:teams?|users?|customers?|people|minutes?|hours?|days?|weeks?|months?|years?)\b",
    re.I,
)
DEFAULT_REVISION = {
    "sections": ["Overview", "Context", "Evidence", "What it means", "Takeaway"],
    "next_step": "[ADD: the one takeaway or next step]",
}


@dataclass(frozen=True)
class Excerpt:
    text: str
    slide: int
    title_type: str = ""


@dataclass(frozen=True)
class Chart:
    kind: XL_CHART_TYPE
    title: str
    value_format: str
    category_axis_title: str
    value_axis_title: str
    categories: tuple
    series: tuple


@dataclass(frozen=True)
class Revision:
    pptx: bytes
    slide_count: int
    changes: list[str]


def _one_line(text):
    return " ".join(text.split())


def _is_content(text):
    return (
        bool(WORD.search(text)) and not NON_CONTENT.fullmatch(text)
        and not DECK_METADATA.search(text) and not SLIDE_REFERENCE.search(text)
        and not text.startswith(("http://", "https://")) and not text.isdigit()
    )


def _collect_excerpts(slides):
    excerpts = []
    seen = set()
    for slide in slides:
        title = _one_line(slide.title)
        lines = [_one_line(MANUAL_BULLET.sub("", line)) for line in slide.text.splitlines()]
        if any(FRONT_MATTER.fullmatch(line) for line in lines[:3]):
            continue
        parts = [Excerpt(title, slide.number, slide.title_type)]
        for line in lines:
            if line and line != title and line.casefold() in title.casefold():
                continue
            sentences = [line] if len(line) <= LINE_CHARS else SENTENCE_BREAK.split(line)
            parts.extend(Excerpt(sentence, slide.number) for sentence in sentences)
        for part in parts:
            key = part.text.rstrip(".!?").casefold()
            if len(part.text) <= LINE_CHARS and _is_content(part.text) and key not in seen:
                excerpts.append(part)
                seen.add(key)
    return excerpts


def _fits_headline(text):
    return len(text) <= HEADLINE_CHARS and len(WORD.findall(text)) <= HEADLINE_WORDS


def _pick_headline(excerpts, anchor, unavailable):
    candidates = [
        item for item in excerpts if item.text not in unavailable and _fits_headline(item.text)
        and item.title_type != "Likely label" and not item.text.endswith(("?", ":", "…", "..."))
        and not item.text.startswith(('"', "“", "(", "[")) and not item.text[0].islower()
        and len(WORD.findall(item.text)) >= (3 if item.title_type == "Likely takeaway" else 4)
    ]
    if not candidates:
        return None

    def rank(item):
        # Prefer a complete source statement and stay close to the source section.
        penalty = 5
        if item.title_type == "Likely takeaway":
            penalty = 0
        elif TAKEAWAY_VERB.search(item.text) or ACTION_VERB.search(item.text) or item.text.endswith("."):
            penalty = 1
        return abs(item.slide - anchor) * 2 + penalty

    return min(candidates, key=rank)


def _read_chart(shape):
    try:
        chart = shape.chart
        if chart.chart_type not in CHART_TYPES or len(chart.plots) != 1:
            return None
        categories = chart.plots[0].categories
        if categories.depth != 1 or not 1 <= len(categories) <= 8 or not 1 <= len(chart.series) <= 3:
            return None
        labels = tuple(str(category.label) for category in categories)
        series = tuple((item.name, tuple(item.values)) for item in chart.series)
        if any(not label or len(label) > 34 for label in labels) or any(
            len(name) > 60 or len(values) != len(labels)
            or any(value is not None and not math.isfinite(value) for value in values)
            for name, values in series
        ):
            return None
        title = chart.chart_title.text_frame.text if chart.has_title else ""
        category_title = chart.category_axis.axis_title.text_frame.text if chart.category_axis.has_title else ""
        value_title = chart.value_axis.axis_title.text_frame.text if chart.value_axis.has_title else ""
        return Chart(
            chart.chart_type, _one_line(title), chart.value_axis.tick_labels.number_format,
            _one_line(category_title), _one_line(value_title), labels, series,
        )
    except (AttributeError, KeyError, NotImplementedError, TypeError, ValueError):
        return None


def _first_chart(original):
    for number, slide in enumerate(original.slides, start=1):
        for shape in _walk_shapes(slide.shapes):
            if shape.has_chart:
                chart = _read_chart(shape)
                if chart is not None:
                    return number, chart
    return None, None


def _image_from(slide):
    pictures = [shape for shape in _walk_shapes(slide.shapes) if shape.element.tag == qn("p:pic")]
    for shape in sorted(pictures, key=lambda item: (item.width or 0) * (item.height or 0), reverse=True):
        try:
            with Image.open(BytesIO(shape.image.blob)) as picture:
                if min(picture.size) < 140 or picture.width * picture.height > 28_000_000:
                    continue
                image = ImageOps.exif_transpose(picture)
                image.thumbnail((1060, 700))
                result = BytesIO()
                rgba = image.convert("RGBA")
                solid = Image.new("RGB", rgba.size, (255, 255, 255))
                solid.paste(rgba, mask=rgba.getchannel("A"))
                solid.save(result, "JPEG", quality=82, optimize=True)
                return result.getvalue(), solid.size
        except (AttributeError, KeyError, OSError, UnidentifiedImageError, Image.DecompressionBombError):
            continue
    return None


def _settings(rules, minutes, evidence_role):
    limits = {rule["check"]["kind"]: rule["check"].get("limit") for rule in rules}
    count = min(5, max(2, int(limits.get("slide_limit", 5))))
    if minutes is not None and "slides_per_minute" in limits:
        timed_count = minutes * limits["slides_per_minute"]
        if timed_count < count:
            count = max(2, math.floor(timed_count))
    roles = {
        2: (0, 4), 3: (0, evidence_role, 4),
        4: (0, 1, evidence_role, 4), 5: (0, 1, 2, 3, 4),
    }[count]
    return roles, limits.get("word_limit", 48)


def _select_content(slides, roles, evidence_role, chart_slide, goal, next_step):
    excerpts = _collect_excerpts(slides)
    last = max((item.slide for item in excerpts), default=len(slides) or 1)
    first = min((item.slide for item in excerpts), default=1)
    span = last - first
    anchors = [first, first + span // 4, first + span // 2, first + (3 * span + 1) // 4, last]
    chosen = {}

    # Reserve the strongest chart headline and the actual closing action first.
    if evidence_role in roles and chart_slide:
        anchors[evidence_role] = chart_slide
        evidence = [item for item in excerpts if item.slide == chart_slide]
        chosen[evidence_role] = _pick_headline(evidence, chart_slide, set())
    closing = [
        item for item in reversed(excerpts) if item.slide == last and _fits_headline(item.text)
        and (item.title_type == "Question" or ACTION.search(item.text))
    ]
    if closing:
        anchors[4] = closing[0].slide
    if goal:
        text = goal if _fits_headline(goal) else "Agree on the next step"
        chosen[4] = Excerpt(text, anchors[4])
    else:
        closing_title = next((item for item in closing if item.title_type == "Question"), None)
        chosen[4] = closing_title or (closing[0] if closing else Excerpt(next_step, anchors[4]))

    used = {item.text for item in chosen.values() if item is not None}
    reserved = {item.text for item in excerpts if last > 1 and item.slide == last and closing}
    for role in roles:
        if role in chosen:
            continue
        keep_chart_text = {item.text for item in excerpts if chart_slide and role != evidence_role and item.slide == chart_slide}
        unavailable = used | reserved | keep_chart_text
        chosen[role] = None
        if role == 0:
            from_cover = [item for item in excerpts if item.slide == first and item.text not in unavailable]
            chosen[role] = _pick_headline(from_cover, first, set()) or next(
                (item for item in from_cover if item.title_type and _fits_headline(item.text)), None,
            )
        if chosen[role] is None:
            chosen[role] = _pick_headline(excerpts, anchors[role], unavailable)
        if chosen[role]:
            used.add(chosen[role].text)

    return excerpts, anchors, chosen, used


def _pick_support(excerpts, source, headline, section, used, word_limit, count, preferred=()):
    remaining = word_limit - len(WORD.findall(headline)) - len(WORD.findall(section))
    chosen = []
    for text in [*preferred, *(item.text for item in excerpts if item.slide == source and not item.title_type)]:
        words = len(WORD.findall(text))
        if text in used or len(text) > LINE_CHARS or not 1 <= words <= remaining:
            continue
        chosen.append(text)
        used.add(text)
        remaining -= words
        if len(chosen) == count:
            break
    return chosen


def _rectangle(slide, x, y, width, height, fill, rounded=False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    if rounded:
        shape.adjustments[0] = 0.10
    return shape


def _text(slide, text, x, y, width, height, size, color=INK, bold=False, centered=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.text = text
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER if centered else PP_ALIGN.LEFT
    paragraph.font.name = FONT
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    return box


def _draw_card(slide, text, x, y, width, height):
    panel = _rectangle(slide, x, y, width, height, WHITE, rounded=True)
    marker = _rectangle(slide, x + 0.28, y + 0.22, 0.45, 0.07, GREEN)
    content = _text(slide, text, x + 0.30, y + 0.34, width - 0.60, height - 0.56, 24 if len(text) < 88 else 20)
    slide.shapes.add_group_shape([panel, marker, content])


def _draw_path(slide, labels):
    # Use source figures or a short navigation diagram when no figure was uploaded.
    shapes = []
    step = 4.0
    for index, label in enumerate(labels):
        x = (WIDTH - (3.5 + (len(labels) - 1) * step)) / 2 + index * step
        shapes.extend([
            _rectangle(slide, x, 3.56, 3.50, 1.18, MINT, rounded=True),
            _text(slide, label, x + 0.12, 3.69, 3.26, 0.92, 20, GREEN, bold=True, centered=True),
        ])
    slide.shapes.add_group_shape(shapes)


def _draw_chart(slide, spec, x, width):
    data = CategoryChartData(number_format=spec.value_format)
    data.categories = spec.categories
    for name, values in spec.series:
        data.add_series(name, values)
    chart = slide.shapes.add_chart(spec.kind, Inches(x), Inches(2.62), Inches(width), Inches(3.94), data).chart
    chart.chart_style = 10
    chart.has_title = bool(spec.title)
    if spec.title:
        frame = chart.chart_title.text_frame
        frame.text = spec.title
        frame.paragraphs[0].font.size = Pt(18)
    chart.has_legend = len(spec.series) > 1
    if chart.has_legend:
        chart.legend.font.size = Pt(18)
    chart.category_axis.tick_labels.font.size = Pt(18)
    chart.value_axis.tick_labels.font.size = Pt(18)
    chart.value_axis.tick_labels.number_format = spec.value_format
    chart.value_axis.tick_labels.number_format_is_linked = False
    for axis, title in ((chart.category_axis, spec.category_axis_title), (chart.value_axis, spec.value_axis_title)):
        if title:
            axis.has_title = True
            axis.axis_title.text_frame.text = title
            axis.axis_title.text_frame.paragraphs[0].font.size = Pt(18)


def _draw_image(slide, picture, x, width):
    data, (image_width, image_height) = picture
    scale = min(width / image_width, 3.94 / image_height)
    scaled_width, scaled_height = image_width * scale, image_height * scale
    slide.shapes.add_picture(
        BytesIO(data), Inches(x + (width - scaled_width) / 2), Inches(2.62 + (3.94 - scaled_height) / 2),
        Inches(scaled_width), Inches(scaled_height),
    )


def _draw_slide(slide, section, headline, support, chart, picture, phases):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER
    _rectangle(slide, 0.82, 0.47, 0.46, 0.08, GREEN)
    _text(slide, section.upper(), 1.44, 0.29, 11.06, 0.44, 18, GREEN, bold=True)
    _text(slide, headline, 0.82, 0.90, 11.66, 1.45, 40 if len(headline) < 61 else 34, bold=True)
    if chart or picture:
        x, width = (5.23, 7.25) if support else (0.82, 11.66)
        _rectangle(slide, x, 2.55, width, 4.10, WHITE, rounded=True)
        if chart:
            _draw_chart(slide, chart, x, width)
        else:
            _draw_image(slide, picture, x, width)
        if support:
            _draw_card(slide, support[0], 0.82, 2.73, 4.15, 3.12)
    elif support:
        width = 5.56 if len(support) == 2 else 8.30
        for index, text in enumerate(support):
            _draw_card(slide, text, 0.82 + index * 6.08, 3.12, width, 2.36)
    else:
        figures = KEY_FIGURE.findall(headline)
        _draw_path(slide, figures[:3] if len(figures) >= 2 else phases)


def _speaker_notes(original, source_number, headline, support, audience, findings):
    notes = [f"Say: {headline}"]
    if audience:
        notes.append(f"Audience: {audience}")
    if support:
        notes.append("Explain: " + " / ".join(support))
    if 1 <= source_number <= len(original.slides):
        source = original.slides[source_number - 1]
        notes.append(f"Original slide: {source_number}")
        if source.has_notes_slide and source.notes_slide.notes_text_frame is not None:
            source_notes = source.notes_slide.notes_text_frame.text.strip()
            if source_notes:
                notes.append("Original speaker notes:\n" + source_notes[:2200])
    slide_fixes = [finding.fix for finding in findings if finding.slide == source_number]
    if slide_fixes:
        notes.append("Editing decisions:\n" + "\n".join(slide_fixes[:4]))
    return notes


def create_revision(original, slides, rules, revision_settings, findings, *, goal="", audience="", minutes=None):
    settings = revision_settings or DEFAULT_REVISION
    labels = settings["sections"]
    next_step = settings["next_step"]
    evidence_role = settings.get("evidence_slot", 3) - 1
    roles, word_limit = _settings(rules, minutes, evidence_role)
    detail_role = 2 if evidence_role == 3 else 3
    phases = [labels[role] for role in roles if role not in (0, 4)]
    if len(phases) < 2:
        phases = [labels[roles[0]], labels[roles[-1]]]
    chart_slide, chart = _first_chart(original) if evidence_role in roles else (None, None)
    goal = _one_line(goal or "")
    audience = _one_line(audience or "")
    excerpts, anchors, chosen, used = _select_content(slides, roles, evidence_role, chart_slide, goal, next_step)

    output = Presentation()
    output.slide_width = Inches(WIDTH)
    output.slide_height = Inches(HEIGHT)
    output.core_properties.title = "Revised presentation"
    output.core_properties.author = "Slyde"
    used_images = set()
    inserted_chart = False
    placeholders = 0
    for role in roles:
        selected = chosen[role]
        source = selected.slide if selected else anchors[role]
        headline = selected.text if selected else f"[ADD: the key point for {labels[role].lower()}]"
        if role == evidence_role and chart and selected is None and chart.title:
            headline = chart.title if _fits_headline(chart.title) else labels[evidence_role]
        picture = None
        slide_chart = chart if role == evidence_role else None
        if not slide_chart and 1 <= source <= len(original.slides) and source not in used_images:
            picture = _image_from(original.slides[source - 1])
            if picture:
                used_images.add(source)
        preferred = (goal,) if role == 4 and goal and goal != headline else ()
        role_excerpts = excerpts
        if role in (0, 1) and detail_role in roles:
            role_excerpts = [item for item in excerpts if not OPEN_POINT.search(item.text)]
        support = _pick_support(
            role_excerpts, source, headline, labels[role], used, word_limit, 1 if slide_chart or picture else 2, preferred,
        )
        if slide_chart:
            inserted_chart = True
        placeholders += headline.startswith("[ADD:")
        slide = output.slides.add_slide(output.slide_layouts[6])
        _draw_slide(slide, labels[role], headline, support, slide_chart, picture, phases)
        notes = _speaker_notes(original, source, headline, support, audience, findings)
        if preferred and goal not in support:
            notes.append(f"Presentation goal: {goal}")
        if 1 <= source <= len(slides) and slides[source - 1].text.strip():
            notes.append("Detail from the original slide:\n" + slides[source - 1].text.strip()[:3200])
        slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)

    result = BytesIO()
    output.save(result)
    changes = [
        f"Rebuilt {len(slides)} source slides into {len(output.slides)} slides for this presentation type.",
        "Used short source statements as headlines and moved selected detail to speaker notes so the audience can follow the presenter.",
        "Applied a consistent widescreen layout with large text and simple visuals for easier reading.",
    ]
    if inserted_chart:
        changes.append(f"Rebuilt the chart from slide {chart_slide} as an editable chart using its original categories and values.")
    if used_images:
        changes.append(f"Reused embedded images from {len(used_images)} selected source slide(s).")
    if placeholders:
        changes.append(f"Marked {placeholders} missing takeaway(s) or next step(s) with [ADD: …] prompts.")
    return Revision(result.getvalue(), len(output.slides), changes)
