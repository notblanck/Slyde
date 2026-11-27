"""Run Slyde from the command line and save its slide measurements."""

import argparse
from html import escape
import math
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.exc import PackageNotFoundError

from analyzer import analyze_presentation
from generator import create_revision
from rubric import RubricConfigError, load_rubrics, review_slides, rules_for


def _positive_minutes(value):
    try:
        minutes = float(value)
    except ValueError as error:
        raise argparse.ArgumentTypeError("enter a positive number of minutes") from error
    if not math.isfinite(minutes) or minutes <= 0:
        raise argparse.ArgumentTypeError("enter a positive number of minutes")
    return minutes


def _markdown_text(value):
    text = escape(value, quote=False).replace("|", "&#124;")
    return re.sub(r"([\\`*_\[\]~])", r"\\\1", text)


def format_report(filename, slides, minutes, context=None, findings=(), changes=()):
    sections = [
        "# Slyde slide analysis",
        "",
        f"- File: {_markdown_text(filename)}",
        f"- Slides: {len(slides)}",
    ]
    for label, value in (context or {}).items():
        if value:
            sections.append(f"- {label}: {_markdown_text(value)}")
    if minutes is not None:
        sections.append(f"- Time limit: {minutes:g} min · {len(slides) / minutes:.2f} slides/min")
    sections.extend(["", "## Suggested fixes", ""])
    if not findings:
        sections.extend(["The measurable checks found no issues for this rubric.", ""])
    for finding in findings:
        location = f"Slide {finding.slide}" if finding.slide is not None else "Whole deck"
        sections.extend([
            f"### {finding.severity.capitalize()} · {location} · {_markdown_text(finding.description)}",
            "",
            _markdown_text(finding.observed),
            "",
            f"**Why it matters** {_markdown_text(finding.why)}",
            "",
            f"**Fix** {_markdown_text(finding.fix)}",
            "",
        ])
        if finding.source:
            sections.extend([f"[Guideline source](<{finding.source}>)", ""])
    if changes:
        sections.extend(["## What changed and why", ""])
        sections.extend(f"- {_markdown_text(change)}" for change in changes)
        sections.append("")
    sections.extend([
        "## Slide measurements",
        "",
        "| Slide | Title | Title style | Words | Bullets | Font sizes (pt) | Images | Charts | Diagrams | Tables | Words per visual |",
        "| ---: | --- | --- | ---: | ---: | --- | ---: | ---: | ---: | ---: | ---: |",
    ])
    for slide in slides:
        fonts = [f"{size:g}" for size in slide.font_sizes_pt]
        if slide.unknown_font_runs:
            fonts.append(f"unknown in {slide.unknown_font_runs} text run(s)")
        ratio = slide.words_per_visual
        cells = [
            slide.number, _markdown_text(slide.title) or "—", slide.title_type,
            slide.word_count, slide.bullet_count, ", ".join(fonts) or "—",
            slide.images, slide.charts, slide.diagrams, slide.tables,
            f"{ratio:.1f}" if ratio is not None else "—",
        ]
        sections.append("| " + " | ".join(map(str, cells)) + " |")
    sections.extend([
        "",
        "Words per visual is the word count divided by the number of images, charts, diagrams, and tables. A dash means the slide has zero counted visuals.",
        "",
        "Title styles are estimates. Font sizes are stored or inherited PowerPoint settings and may differ from the size after autofit.",
    ])
    return "\n".join(sections) + "\n"


def _save_outputs(outputs):
    # Finish writing both files before replacing either previous output.
    staged = []
    try:
        for destination, data in outputs:
            with NamedTemporaryFile(dir=destination.parent, delete=False) as temporary:
                staged.append((Path(temporary.name), destination))
                temporary.write(data)
        for temporary, destination in staged:
            temporary.replace(destination)
    finally:
        for temporary, _ in staged:
            temporary.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description="Review a PowerPoint deck with an editable rubric.")
    parser.add_argument("deck", type=Path, help="PowerPoint file ending in .pptx")
    parser.add_argument("--type", default="general", help="rubric name, such as meeting, pitch, or academic")
    parser.add_argument("--audience", help="who will see the presentation")
    parser.add_argument("--goal", help="what the presentation should achieve")
    parser.add_argument("--minutes", type=_positive_minutes, help="presentation time limit")
    parser.add_argument("--report", type=Path, default=Path("report.md"), help="output Markdown path")
    parser.add_argument("--deck-output", type=Path, default=Path("corrected_deck.pptx"), help="output PowerPoint path")
    args = parser.parse_args()

    if args.deck.suffix.lower() != ".pptx" or not args.deck.is_file():
        parser.error(f"choose an existing .pptx file: {args.deck}")
    if args.report.suffix.lower() != ".md":
        parser.error("the report filename must end in .md")
    if args.deck_output.suffix.lower() != ".pptx":
        parser.error("the revised deck filename must end in .pptx")

    try:
        rubrics = load_rubrics()
    except RubricConfigError as error:
        parser.error(str(error))
    if args.type not in rubrics:
        parser.error(f"unknown presentation type {args.type!r}. Choose from {', '.join(rubrics)}")

    try:
        for destination in (args.report, args.deck_output):
            if destination.exists() and destination.samefile(args.deck):
                parser.error("choose output paths that are different from the source PowerPoint")
        if args.report.resolve() == args.deck_output.resolve() or (
            args.report.exists() and args.deck_output.exists() and args.report.samefile(args.deck_output)
        ):
            parser.error("choose separate output files for the report and revised deck")
        original = Presentation(args.deck)
        slides = analyze_presentation(original)
    except (BadZipFile, KeyError, OSError, PackageNotFoundError, ValueError, XMLSyntaxError):
        parser.error(f"could not read {args.deck} as a PowerPoint presentation")

    rubric = rubrics[args.type]
    context = {"Presentation type": rubric["label"], "Audience": args.audience, "Goal": args.goal}
    rules = rules_for(rubrics, args.type)
    findings = review_slides(slides, args.minutes, rules)
    revision = create_revision(
        original, slides, rules, rubric.get("revision", rubrics["general"].get("revision")), findings,
        goal=args.goal, audience=args.audience, minutes=args.minutes,
    )
    try:
        report = format_report(args.deck.name, slides, args.minutes, context, findings, revision.changes)
        _save_outputs(((args.report, report.encode("utf-8")), (args.deck_output, revision.pptx)))
    except OSError as error:
        parser.error(f"could not save {error.filename}: {error.strerror}")

    print(f"Analyzed {len(slides)} slide(s). Report saved to {args.report}.")
    print(f"Revised deck saved to {args.deck_output} ({revision.slide_count} slides).")


if __name__ == "__main__":
    main()
