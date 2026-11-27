"""Load the presentation rubrics and run their measurable checks."""

from dataclasses import dataclass
import math
from pathlib import Path

import yaml


RUBRIC_DIRECTORY = Path(__file__).resolve().parent / "rubrics"
SEVERITY_ORDER = {"high": 0, "medium": 1, "low": 2}
LIMIT_CHECKS = {
    "word_limit", "bullet_limit", "minimum_font", "visual_required",
    "slides_per_minute", "slide_limit",
}


class RubricConfigError(ValueError):
    """An editable rubric contains a missing or invalid setting."""


@dataclass(frozen=True)
class Finding:
    rule_id: str
    severity: str
    slide: int | None
    description: str
    observed: str
    why: str
    fix: str
    source: str | None


def _validate_rule(rule, path):
    if not isinstance(rule, dict):
        raise RubricConfigError(f"{path.name}: each rule must contain named fields")
    for field in ("id", "description", "severity", "why", "fix"):
        if not isinstance(rule.get(field), str) or not rule[field].strip():
            raise RubricConfigError(f"{path.name}: a rule needs a nonempty {field}")

    name = f"{path.name}, rule {rule['id']}"
    if rule["severity"] not in SEVERITY_ORDER:
        raise RubricConfigError(f"{name}: severity must be high, medium, or low")
    check = rule.get("check")
    if not isinstance(check, dict) or not isinstance(check.get("kind"), str):
        raise RubricConfigError(f"{name}: set check.kind")
    kind = check["kind"]
    if kind in LIMIT_CHECKS:
        limit = check.get("limit")
        if type(limit) not in (int, float) or not math.isfinite(limit) or limit < 0:
            raise RubricConfigError(f"{name}: check.limit must be a nonnegative number")
    elif kind == "takeaway_title":
        if check.get("scope", "all") not in ("all", "body"):
            raise RubricConfigError(f"{name}: check.scope must be all or body")
    elif kind == "semantic":
        if not isinstance(check.get("question"), str) or not check["question"].strip():
            raise RubricConfigError(f"{name}: add a question for the qualitative review")
    else:
        raise RubricConfigError(f"{name}: unknown check kind {kind}")
    if "source" in rule and (
        not isinstance(rule["source"], str) or not rule["source"].startswith("https://")
    ):
        raise RubricConfigError(f"{name}: source must be an HTTPS URL")


def load_rubrics(directory=RUBRIC_DIRECTORY):
    """Read general.yaml and each presentation type by its filename."""
    rubrics = {}
    for path in sorted(directory.glob("*.yaml")):
        try:
            rubric = yaml.safe_load(path.read_text(encoding="utf-8"))
        except (OSError, yaml.YAMLError) as error:
            raise RubricConfigError(f"could not read {path.name}: {error}") from error
        if (
            not isinstance(rubric, dict) or not isinstance(rubric.get("label"), str)
            or not rubric["label"].strip() or not isinstance(rubric.get("rules"), list)
        ):
            raise RubricConfigError(f"{path.name}: add a label and a list of rules")
        if "revision" in rubric:
            revision = rubric["revision"]
            if not isinstance(revision, dict):
                raise RubricConfigError(f"{path.name}: revision must contain named fields")
            sections = revision.get("sections")
            if not isinstance(sections, list) or len(sections) != 5 or any(
                not isinstance(label, str) or not label.strip() or len(label) > 38 for label in sections
            ):
                raise RubricConfigError(f"{path.name}: revision needs five short section names")
            next_step = revision.get("next_step")
            if not isinstance(next_step, str) or not next_step.startswith("[ADD:") or not next_step.endswith("]"):
                raise RubricConfigError(f"{path.name}: revision.next_step needs an [ADD: …] placeholder")
            if revision.get("evidence_slot", 3) not in (3, 4):
                raise RubricConfigError(f"{path.name}: revision.evidence_slot must be 3 or 4")
        seen = set()
        for rule in rubric["rules"]:
            _validate_rule(rule, path)
            if rule["id"] in seen:
                raise RubricConfigError(f"{path.name}: duplicate rule id {rule['id']}")
            seen.add(rule["id"])
        rubrics[path.stem] = rubric
    if "general" not in rubrics:
        raise RubricConfigError("add a rubrics/general.yaml file")
    return rubrics


def rules_for(rubrics, presentation_type):
    """Apply general guidance and let a type override rules with the same ID."""
    general = rubrics["general"]["rules"]
    specific = rubrics[presentation_type]["rules"]
    return list({rule["id"]: rule for rule in [*general, *specific]}.values())


def _slide_observation(slide, slide_count, check):
    kind = check["kind"]
    limit = check.get("limit")
    if kind == "word_limit" and slide.word_count > limit:
        return f"{slide.word_count} words on this slide. The rubric target is {limit:g} or fewer."
    if kind == "bullet_limit" and slide.bullet_count > limit:
        return f"{slide.bullet_count} bullets on this slide. The rubric target is {limit:g} or fewer."
    if kind == "minimum_font" and slide.font_sizes_pt and slide.font_sizes_pt[0] < limit:
        return f"Smallest measured text is {slide.font_sizes_pt[0]:g} pt. The rubric target is {limit:g} pt."
    if kind == "visual_required" and slide.visual_count == 0 and slide.word_count >= limit:
        return f"{slide.word_count} words and zero counted visuals."
    if kind == "takeaway_title" and slide.title_type in ("Likely label", "Missing"):
        if check.get("scope") == "body" and slide.number in (1, slide_count):
            return None
        return f'The title reads as a topic label: "{slide.title}".' if slide.title else "No title was detected."
    return None


def _deck_observation(slide_count, minutes, check):
    limit = check["limit"]
    if check["kind"] == "slide_limit" and slide_count > limit:
        return f"{slide_count} slides. The rubric suggests {limit:g} or fewer."
    if check["kind"] == "slides_per_minute" and minutes is not None and slide_count / minutes > limit:
        return f"{slide_count} slides in {minutes:g} minutes. The rubric suggests at most {limit:g} slides per minute."
    return None


def _finding(rule, observation, slide=None):
    return Finding(
        rule_id=rule["id"], severity=rule["severity"], slide=slide,
        description=rule["description"], observed=observation,
        why=rule["why"], fix=rule["fix"], source=rule.get("source"),
    )


def review_slides(slides, minutes, rules):
    """Return concrete findings, with the most important fixes first."""
    findings = []
    for rule in rules:
        check = rule["check"]
        if check["kind"] == "semantic":
            continue
        if check["kind"] in ("slides_per_minute", "slide_limit"):
            observation = _deck_observation(len(slides), minutes, check)
            if observation:
                findings.append(_finding(rule, observation))
            continue
        for slide in slides:
            observation = _slide_observation(slide, len(slides), check)
            if observation:
                findings.append(_finding(rule, observation, slide.number))
    return sorted(findings, key=lambda finding: (SEVERITY_ORDER[finding.severity], finding.slide or 0))
