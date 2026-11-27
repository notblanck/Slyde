"""Run Slyde from the command line and save its slide measurements."""

import argparse
from html import escape
import math
from pathlib import Path
import re
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from pptx.exc import PackageNotFoundError

from analyzer import analyze_deck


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


def format_report(filename, slides, minutes, context=None):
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
    sections.extend([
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


def main():
    parser = argparse.ArgumentParser(description="Measure the contents of a PowerPoint deck.")
    parser.add_argument("deck", type=Path, help="PowerPoint file ending in .pptx")
    parser.add_argument("--minutes", type=_positive_minutes, help="presentation time limit")
    parser.add_argument("--report", type=Path, default=Path("report.md"), help="output Markdown path")
    args = parser.parse_args()

    if args.deck.suffix.lower() != ".pptx" or not args.deck.is_file():
        parser.error(f"choose an existing .pptx file: {args.deck}")
    if args.report.suffix.lower() != ".md":
        parser.error("the report filename must end in .md")

    try:
        if args.report.exists() and args.report.samefile(args.deck):
            parser.error("the report must be a different file from the presentation")
        slides = analyze_deck(args.deck)
    except (BadZipFile, KeyError, OSError, PackageNotFoundError, ValueError, XMLSyntaxError):
        parser.error(f"could not read {args.deck} as a PowerPoint presentation")

    try:
        args.report.write_text(format_report(args.deck.name, slides, args.minutes), encoding="utf-8")
    except OSError as error:
        parser.error(f"could not save {args.report}: {error.strerror}")

    print(f"Analyzed {len(slides)} slide(s). Report saved to {args.report}.")


if __name__ == "__main__":
    main()
