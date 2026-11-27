"""Read the visible content and basic formatting of PowerPoint slides."""

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
import re

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn


WORD = re.compile(r"[^\W_]+(?:['’\-][^\W_]+)*")
MANUAL_BULLET = re.compile(r"^\s*(?:[•‣◦▪▫●○]|(?:[-*–]|\d+[.)])\s+)")
TAKEAWAY_VERB = re.compile(
    r"\b(is|are|was|were|has|have|can|will|should|needs?|shows?|found|finds?|"
    r"helps?|reduces?|increases?|cuts?|improves?|works?|outperforms?|"
    r"reached|grew|fell|rose|increased|decreased|reduced|improved)\b",
    re.IGNORECASE,
)

TITLE_PLACEHOLDERS = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
DRAWING_SHAPES = {
    MSO_SHAPE_TYPE.AUTO_SHAPE,
    MSO_SHAPE_TYPE.CALLOUT,
    MSO_SHAPE_TYPE.FREEFORM,
    MSO_SHAPE_TYPE.LINE,
}
BULLET_TAGS = {qn(tag) for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip")}
TEXT_RUN_TAGS = {qn("a:r"), qn("a:fld")}


@dataclass
class SlideAnalysis:
    number: int
    title: str
    title_type: str
    text: str
    word_count: int
    bullet_count: int
    font_sizes_pt: list[float]
    unknown_font_runs: int
    images: int
    charts: int
    diagrams: int
    tables: int

    @property
    def visual_count(self):
        return self.images + self.charts + self.diagrams + self.tables

    @property
    def words_per_visual(self):
        if self.visual_count:
            return self.word_count / self.visual_count
        return None


def _walk_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk_shapes(shape.shapes)


def _is_smart_art(shape):
    # python-pptx does not assign a shape type to SmartArt graphic frames.
    data = shape.element.find(f"{qn('a:graphic')}/{qn('a:graphicData')}")
    return data is not None and data.get("uri", "").endswith("/diagram")


def _visual_counts(shapes):
    counts = dict(images=0, charts=0, diagrams=0, tables=0)
    for shape in shapes:
        kind = shape.shape_type
        if shape.element.tag == qn("p:pic") or kind in {
            MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE
        }:
            counts["images"] += 1
        elif shape.has_chart:
            counts["charts"] += 1
        elif shape.has_table:
            counts["tables"] += 1
        elif kind in {MSO_SHAPE_TYPE.DIAGRAM, MSO_SHAPE_TYPE.IGX_GRAPHIC} or (
            kind is None and _is_smart_art(shape)
        ):
            counts["diagrams"] += 1
        elif kind == MSO_SHAPE_TYPE.GROUP:
            children = _visual_counts(shape.shapes)
            for name, count in children.items():
                counts[name] += count
            # Several grouped drawing shapes can form a native PowerPoint diagram.
            drawings = sum(child.shape_type in DRAWING_SHAPES for child in shape.shapes)
            if drawings >= 2 and not children["diagrams"]:
                counts["diagrams"] += 1
    return counts


def _slide_title(slide, slide_height):
    title_shape = slide.shapes.title
    if title_shape is not None and title_shape.text.strip():
        return " ".join(title_shape.text.split())

    # Custom layouts often use a short, prominent text box as the title.
    candidates = []
    for shape in slide.shapes:
        if shape.shape_type != MSO_SHAPE_TYPE.TEXT_BOX or shape.top is None:
            continue
        title = " ".join(shape.text.split())
        if not 1 <= len(WORD.findall(title)) <= 18:
            continue
        frame = shape.text_frame
        sizes = [
            size for paragraph in frame.paragraphs
            for size in _font_sizes(paragraph, _paragraph_styles(paragraph, frame, []))
            if size is not None
        ]
        size = max(sizes, default=0)
        if 0 <= shape.top <= slide_height / 4 or (
            0 <= shape.top <= slide_height * 0.65 and size >= 24
        ):
            candidates.append((size, -shape.top, title))
    if candidates:
        return max(candidates)[2]
    return ""


def _title_type(title):
    if not title:
        return "Missing"
    if title.endswith("?"):
        return "Question"
    if len(WORD.findall(title)) >= 3 and TAKEAWAY_VERB.search(title):
        return "Likely takeaway"
    return "Likely label"


def _list_style(shape):
    if shape is not None and shape.has_text_frame:
        return shape.text_frame._txBody.find(qn("a:lstStyle"))
    return None


def _inherited_styles(shape, slide, presentation):
    layout = slide.slide_layout
    master = layout.slide_master
    styles = []
    style_name = "otherStyle"
    if shape.is_placeholder:
        placeholder = shape.placeholder_format
        kind = placeholder.type.name
        layout_shape = layout.placeholders.get(idx=placeholder.idx)
        styles.append(_list_style(layout_shape))

        if kind in TITLE_PLACEHOLDERS:
            master_kind = "TITLE"
            style_name = "titleStyle"
        elif kind in {"DATE", "FOOTER", "HEADER", "SLIDE_NUMBER"}:
            master_kind = kind
        else:
            master_kind = "BODY"
            style_name = "bodyStyle"

        master_shape = next(
            (item for item in master.placeholders if item.placeholder_format.type.name == master_kind),
            None,
        )
        styles.append(_list_style(master_shape))

    master_styles = master.element.find(qn("p:txStyles"))
    if master_styles is not None:
        styles.append(master_styles.find(qn(f"p:{style_name}")))
    styles.append(presentation.element.find(qn("p:defaultTextStyle")))
    return styles


def _paragraph_styles(paragraph, text_frame, inherited_styles):
    # Prefer an explicit paragraph setting, then the most local list style.
    styles = [paragraph._p.find(qn("a:pPr"))]
    level_tag = qn(f"a:lvl{paragraph.level + 1}pPr")
    for list_style in [text_frame._txBody.find(qn("a:lstStyle")), *inherited_styles]:
        if list_style is not None:
            styles.extend([list_style.find(level_tag), list_style.find(qn("a:defPPr"))])
    return [style for style in styles if style is not None]


def _bullet_count(paragraph, styles):
    lines = paragraph.text.splitlines()
    if not lines:
        return 0
    bullet = next((child for style in styles for child in style if child.tag in BULLET_TAGS), None)
    automatic = bullet is not None and bullet.tag != qn("a:buNone")
    return int(automatic or bool(MANUAL_BULLET.match(lines[0]))) + sum(
        bool(MANUAL_BULLET.match(line)) for line in lines[1:]
    )


def _font_sizes(paragraph, styles):
    defaults = [style.find(qn("a:defRPr")) for style in styles]
    for item in paragraph._p:
        if item.tag not in TEXT_RUN_TAGS:
            continue
        text = item.findtext(qn("a:t"), "")
        if not text.strip():
            continue
        properties = [item.find(qn("a:rPr")), *defaults]
        size = next((prop.get("sz") for prop in properties if prop is not None and prop.get("sz")), None)
        yield int(size) / 100 if size is not None else None


def _text_frames(shape):
    if shape.has_text_frame:
        yield shape.text_frame
    if shape.has_table:
        for cell in shape.table.iter_cells():
            if not cell.is_spanned:
                yield cell.text_frame


def _analyze_slide(slide, number, presentation):
    title = _slide_title(slide, presentation.slide_height)
    paragraphs = []
    sizes = set()
    bullets = unknown = 0
    for shape in _walk_shapes(slide.shapes):
        for frame in _text_frames(shape):
            inherited = _inherited_styles(shape, slide, presentation)
            for paragraph in frame.paragraphs:
                if not paragraph.text.strip():
                    continue
                paragraphs.append(paragraph.text)
                styles = _paragraph_styles(paragraph, frame, inherited)
                bullets += _bullet_count(paragraph, styles)
                for size in _font_sizes(paragraph, styles):
                    if size is None:
                        unknown += 1
                    else:
                        sizes.add(size)

    text = "\n".join(paragraphs)
    return SlideAnalysis(
        number=number, title=title, title_type=_title_type(title), text=text,
        word_count=len(WORD.findall(text)), bullet_count=bullets,
        font_sizes_pt=sorted(sizes), unknown_font_runs=unknown,
        **_visual_counts(slide.shapes),
    )


def analyze_deck(source: Path | BytesIO) -> list[SlideAnalysis]:
    """Return one analysis per slide, in presentation order."""
    return analyze_presentation(Presentation(source))


def analyze_presentation(presentation) -> list[SlideAnalysis]:
    """Measure an already opened PowerPoint file."""
    return [
        _analyze_slide(slide, number, presentation)
        for number, slide in enumerate(presentation.slides, start=1)
    ]
