#!/usr/bin/env python3
"""Validate a structured PPT analysis against extracted slide evidence."""

from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Iterable


ALLOWED_TYPES = {"fact", "inference", "recommendation"}
ALLOWED_CONTENT_STATUS = {
    "substantive",
    "cover",
    "agenda",
    "transition",
    "appendix",
    "visual_only",
    "unreadable",
}
ALLOWED_DECK_TYPES = {
    "report",
    "strategy",
    "research",
    "training",
    "proposal",
    "review",
    "other",
}


def read_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig") as handle:
        value = json.load(handle)
    if not isinstance(value, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    return value


def text_value(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def source_refs(value: dict[str, Any], location: str, errors: list[str]) -> list[int]:
    refs = value.get("source_slides")
    if not isinstance(refs, list) or not refs:
        errors.append(f"{location}.source_slides must be a non-empty list")
        return []
    output: list[int] = []
    for ref in refs:
        if isinstance(ref, bool) or not isinstance(ref, int):
            errors.append(f"{location}.source_slides contains a non-integer: {ref!r}")
            continue
        output.append(ref)
    if len(output) != len(set(output)):
        errors.append(f"{location}.source_slides contains duplicates")
    return output


def check_type(
    value: dict[str, Any],
    location: str,
    errors: list[str],
    *,
    required: bool = True,
) -> None:
    item_type = value.get("type")
    if item_type is None and not required:
        return
    if item_type not in ALLOWED_TYPES:
        errors.append(
            f"{location}.type must be one of {sorted(ALLOWED_TYPES)}, got {item_type!r}"
        )


def check_refs_in_range(
    refs: Iterable[int],
    slide_count: int,
    location: str,
    errors: list[str],
) -> None:
    invalid = sorted({ref for ref in refs if ref < 1 or ref > slide_count})
    if invalid:
        errors.append(
            f"{location} uses slide number(s) outside 1..{slide_count}: {invalid}"
        )


def validate_items(
    items: Any,
    location: str,
    errors: list[str],
    *,
    text_field: str,
    slide_count: int,
    refs: set[int],
    require_type: bool = True,
) -> int:
    if not isinstance(items, list):
        errors.append(f"{location} must be a list")
        return 0
    for index, item in enumerate(items):
        item_location = f"{location}[{index}]"
        if not isinstance(item, dict):
            errors.append(f"{item_location} must be an object")
            continue
        if not text_value(item.get(text_field)):
            errors.append(f"{item_location}.{text_field} must be non-empty")
        if require_type:
            check_type(item, item_location, errors)
        item_refs = source_refs(item, item_location, errors)
        check_refs_in_range(item_refs, slide_count, item_location, errors)
        refs.update(item_refs)
    return len(items)


def validate_mindmap(
    node: Any,
    location: str,
    depth: int,
    errors: list[str],
    refs: set[int],
    slide_count: int,
) -> int:
    if not isinstance(node, dict):
        errors.append(f"{location} must be an object")
        return 0
    label_field = "title" if depth == 0 else "label"
    if not text_value(node.get(label_field)):
        errors.append(f"{location}.{label_field} must be non-empty")
    if depth > 0:
        check_type(node, location, errors)
        node_refs = source_refs(node, location, errors)
        check_refs_in_range(node_refs, slide_count, location, errors)
        refs.update(node_refs)

    children = node.get("children")
    if children is None:
        children = []
    if not isinstance(children, list):
        errors.append(f"{location}.children must be a list")
        return 1
    if depth > 4:
        errors.append(f"{location} exceeds the maximum mind-map depth of 4")
    count = 1
    for index, child in enumerate(children):
        count += validate_mindmap(
            child,
            f"{location}.children[{index}]",
            depth + 1,
            errors,
            refs,
            slide_count,
        )
    return count


def collect_narrative_refs(analysis: dict[str, Any]) -> set[int]:
    refs: set[int] = set()

    def visit(value: Any, location: str) -> None:
        if location.startswith("slide_coverage") or location.startswith(
            "quality_check"
        ):
            return
        if isinstance(value, dict):
            source = value.get("source_slides")
            if isinstance(source, list):
                refs.update(ref for ref in source if isinstance(ref, int))
            for key, child in value.items():
                if key == "source_slides":
                    continue
                visit(child, f"{location}.{key}" if location else key)
        elif isinstance(value, list):
            for index, child in enumerate(value):
                visit(child, f"{location}[{index}]")

    for key in (
        "executive_summary",
        "logic_spine",
        "sections",
        "critical_facts",
        "relationships",
        "risks_and_gaps",
        "recommended_actions",
    ):
        visit(analysis.get(key), key)
    return refs


def validate_analysis(
    analysis: dict[str, Any],
    evidence: dict[str, Any],
    *,
    strict: bool = False,
) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []
    mindmap_refs: set[int] = set()

    evidence_slides = evidence.get("slides")
    if not isinstance(evidence_slides, list) or not evidence_slides:
        errors.append("Evidence contains no slides")
        evidence_slides = []
    slide_count = len(evidence_slides)

    meta = analysis.get("meta")
    if not isinstance(meta, dict):
        errors.append("meta must be an object")
        meta = {}
    if not text_value(meta.get("title")):
        errors.append("meta.title must be non-empty")
    if not text_value(meta.get("one_sentence_thesis")):
        errors.append("meta.one_sentence_thesis must be non-empty")
    if meta.get("deck_type") not in ALLOWED_DECK_TYPES:
        errors.append(
            f"meta.deck_type must be one of {sorted(ALLOWED_DECK_TYPES)}"
        )
    if meta.get("total_slides") != slide_count:
        errors.append(
            f"meta.total_slides={meta.get('total_slides')!r} does not match "
            f"evidence slide count {slide_count}"
        )

    all_analysis_refs: set[int] = set()
    summary_count = validate_items(
        analysis.get("executive_summary"),
        "executive_summary",
        errors,
        text_field="text",
        slide_count=slide_count,
        refs=all_analysis_refs,
    )
    if strict and summary_count < 3:
        errors.append("executive_summary must contain at least 3 items in strict mode")

    spine_count = validate_items(
        analysis.get("logic_spine"),
        "logic_spine",
        errors,
        text_field="message",
        slide_count=slide_count,
        refs=all_analysis_refs,
    )
    if strict and spine_count < 2:
        errors.append("logic_spine must contain at least 2 stages in strict mode")

    sections = analysis.get("sections")
    if not isinstance(sections, list) or not sections:
        errors.append("sections must be a non-empty list")
        sections = []
    if strict and slide_count > 6 and not 3 <= len(sections) <= 7:
        errors.append("A deck with more than 6 slides must use 3-7 logical sections")

    section_titles: list[str] = []
    for section_index, section in enumerate(sections):
        location = f"sections[{section_index}]"
        if not isinstance(section, dict):
            errors.append(f"{location} must be an object")
            continue
        if not text_value(section.get("title")):
            errors.append(f"{location}.title must be non-empty")
        else:
            section_titles.append(section["title"].strip())
        if not text_value(section.get("central_message")):
            errors.append(f"{location}.central_message must be non-empty")
        check_type(section, location, errors)
        refs = source_refs(section, location, errors)
        check_refs_in_range(refs, slide_count, location, errors)
        all_analysis_refs.update(refs)

        subsections = section.get("subsections", [])
        evidence_rows = section.get("evidence", [])
        if not subsections and not evidence_rows:
            errors.append(f"{location} must contain subsections or evidence")
        if not isinstance(subsections, list):
            errors.append(f"{location}.subsections must be a list")
            subsections = []
        for subsection_index, subsection in enumerate(subsections):
            sub_location = f"{location}.subsections[{subsection_index}]"
            if not isinstance(subsection, dict):
                errors.append(f"{sub_location} must be an object")
                continue
            if not text_value(subsection.get("title")):
                errors.append(f"{sub_location}.title must be non-empty")
            if not text_value(subsection.get("summary")):
                errors.append(f"{sub_location}.summary must be non-empty")
            check_type(subsection, sub_location, errors)
            sub_refs = source_refs(subsection, sub_location, errors)
            check_refs_in_range(sub_refs, slide_count, sub_location, errors)
            all_analysis_refs.update(sub_refs)
            points = subsection.get("points", [])
            validate_items(
                points,
                f"{sub_location}.points",
                errors,
                text_field="text",
                slide_count=slide_count,
                refs=all_analysis_refs,
            )

        if not isinstance(evidence_rows, list):
            errors.append(f"{location}.evidence must be a list")
            evidence_rows = []
        for evidence_index, row in enumerate(evidence_rows):
            row_location = f"{location}.evidence[{evidence_index}]"
            if not isinstance(row, dict):
                errors.append(f"{row_location} must be an object")
                continue
            for field in ("label", "value", "meaning"):
                if not text_value(row.get(field)):
                    errors.append(f"{row_location}.{field} must be non-empty")
            row_refs = source_refs(row, row_location, errors)
            check_refs_in_range(row_refs, slide_count, row_location, errors)
            all_analysis_refs.update(row_refs)

    if len(section_titles) != len(set(section_titles)):
        warnings.append("Duplicate section titles detected")

    validate_items(
        analysis.get("critical_facts"),
        "critical_facts",
        errors,
        text_field="value",
        slide_count=slide_count,
        refs=all_analysis_refs,
    )

    relationships = analysis.get("relationships", [])
    if not isinstance(relationships, list):
        errors.append("relationships must be a list")
        relationships = []
    for index, relationship in enumerate(relationships):
        location = f"relationships[{index}]"
        if not isinstance(relationship, dict):
            errors.append(f"{location} must be an object")
            continue
        for field in ("from", "relation", "to", "explanation"):
            if not text_value(relationship.get(field)):
                errors.append(f"{location}.{field} must be non-empty")
        check_type(relationship, location, errors)
        refs = source_refs(relationship, location, errors)
        check_refs_in_range(refs, slide_count, location, errors)
        all_analysis_refs.update(refs)

    risks = analysis.get("risks_and_gaps", [])
    if not isinstance(risks, list):
        errors.append("risks_and_gaps must be a list")
        risks = []
    for index, risk in enumerate(risks):
        location = f"risks_and_gaps[{index}]"
        if not isinstance(risk, dict):
            errors.append(f"{location} must be an object")
            continue
        if not text_value(risk.get("text")):
            errors.append(f"{location}.text must be non-empty")
        check_type(risk, location, errors)
        refs = source_refs(risk, location, errors)
        check_refs_in_range(refs, slide_count, location, errors)
        all_analysis_refs.update(refs)

    actions = analysis.get("recommended_actions", [])
    if not isinstance(actions, list):
        errors.append("recommended_actions must be a list")
        actions = []
    for index, action in enumerate(actions):
        location = f"recommended_actions[{index}]"
        if not isinstance(action, dict):
            errors.append(f"{location} must be an object")
            continue
        if not text_value(action.get("action")):
            errors.append(f"{location}.action must be non-empty")
        if not text_value(action.get("rationale")):
            errors.append(f"{location}.rationale must be non-empty")
        if action.get("type") != "recommendation":
            errors.append(f"{location}.type must be 'recommendation'")
        if action.get("priority") not in {"high", "medium", "low"}:
            errors.append(f"{location}.priority must be high, medium, or low")
        refs = source_refs(action, location, errors)
        check_refs_in_range(refs, slide_count, location, errors)
        all_analysis_refs.update(refs)

    coverage = analysis.get("slide_coverage")
    coverage_numbers: list[int] = []
    if not isinstance(coverage, list):
        errors.append("slide_coverage must be a list")
        coverage = []
    for index, item in enumerate(coverage):
        location = f"slide_coverage[{index}]"
        if not isinstance(item, dict):
            errors.append(f"{location} must be an object")
            continue
        slide_number = item.get("slide")
        if isinstance(slide_number, bool) or not isinstance(slide_number, int):
            errors.append(f"{location}.slide must be an integer")
        else:
            coverage_numbers.append(slide_number)
        if item.get("content_status") not in ALLOWED_CONTENT_STATUS:
            errors.append(
                f"{location}.content_status must be one of "
                f"{sorted(ALLOWED_CONTENT_STATUS)}"
            )
        if not text_value(item.get("role")):
            errors.append(f"{location}.role must be non-empty")
        if not text_value(item.get("handling")):
            errors.append(f"{location}.handling must be non-empty")
        refs = source_refs(item, location, errors)
        check_refs_in_range(refs, slide_count, location, errors)
        if isinstance(slide_number, int) and refs != [slide_number]:
            errors.append(
                f"{location}.source_slides must be [{slide_number}]"
            )

    expected_slides = set(range(1, slide_count + 1))
    coverage_set = set(coverage_numbers)
    missing = sorted(expected_slides - coverage_set)
    duplicates = sorted(
        number for number, count in Counter(coverage_numbers).items() if count > 1
    )
    extra = sorted(coverage_set - expected_slides)
    if missing:
        errors.append(f"slide_coverage is missing slides: {missing}")
    if duplicates:
        errors.append(f"slide_coverage contains duplicate slides: {duplicates}")
    if extra:
        errors.append(f"slide_coverage contains out-of-range slides: {extra}")

    narrative_refs = collect_narrative_refs(analysis)
    substantive_slides = {
        item.get("slide")
        for item in coverage
        if isinstance(item, dict) and item.get("content_status") == "substantive"
    }
    uncited_substantive = sorted(
        slide
        for slide in substantive_slides
        if isinstance(slide, int) and slide not in narrative_refs
    )
    if uncited_substantive:
        message = (
            "Substantive slides absent from the logical narrative: "
            f"{uncited_substantive}"
        )
        if strict:
            errors.append(message)
        else:
            warnings.append(message)

    mindmap = analysis.get("mindmap")
    if not isinstance(mindmap, dict):
        errors.append("mindmap must be an object")
        mindmap_node_count = 0
        mindmap_children: list[Any] = []
    else:
        mindmap_children = mindmap.get("children", [])
        mindmap_node_count = validate_mindmap(
            mindmap,
            "mindmap",
            0,
            errors,
            mindmap_refs,
            slide_count,
        )
        if strict and (
            not isinstance(mindmap_children, list) or len(mindmap_children) < 3
        ):
            errors.append("mindmap must contain at least 3 first-level branches")
        if strict and mindmap_node_count < max(8, len(sections) * 2):
            warnings.append(
                "Mind map has relatively few nodes for the requested detail level"
            )
    all_analysis_refs.update(mindmap_refs)
    check_refs_in_range(
        all_analysis_refs,
        slide_count,
        "analysis",
        errors,
    )

    quality_check = analysis.get("quality_check")
    if not isinstance(quality_check, dict):
        errors.append("quality_check must be an object")
        quality_check = {}
    if not text_value(quality_check.get("method")):
        errors.append("quality_check.method must be non-empty")
    unreadable = quality_check.get("unreadable_slides")
    if not isinstance(unreadable, list):
        errors.append("quality_check.unreadable_slides must be a list")
        unreadable = []
    for index, slide_number in enumerate(unreadable):
        if isinstance(slide_number, bool) or not isinstance(slide_number, int):
            errors.append(
                f"quality_check.unreadable_slides[{index}] must be an integer"
            )
    check_refs_in_range(
        [slide for slide in unreadable if isinstance(slide, int)],
        slide_count,
        "quality_check.unreadable_slides",
        errors,
    )
    if unreadable and strict:
        errors.append(
            "Strict mode blocks delivery while slides remain unreadable: "
            f"{unreadable}"
        )

    assumptions = quality_check.get("assumptions", [])
    if not isinstance(assumptions, list):
        errors.append("quality_check.assumptions must be a list")
        assumptions = []
    for index, assumption in enumerate(assumptions):
        location = f"quality_check.assumptions[{index}]"
        if not isinstance(assumption, dict):
            errors.append(f"{location} must be an object")
            continue
        if not text_value(assumption.get("text")):
            errors.append(f"{location}.text must be non-empty")
        if assumption.get("type") != "inference":
            errors.append(f"{location}.type must be 'inference'")

    visual_flags = {
        slide.get("slide")
        for slide in evidence_slides
        if isinstance(slide, dict) and slide.get("visual_review_required")
    }
    if visual_flags:
        warnings.append(
            "Extractor requested visual review for slides: "
            f"{sorted(visual_flags)}"
        )

    referenced_slides = sorted(all_analysis_refs | narrative_refs)
    report = {
        "valid": not errors,
        "strict": strict,
        "errors": errors,
        "warnings": warnings,
        "stats": {
            "slide_count": slide_count,
            "section_count": len(sections),
            "executive_summary_count": summary_count,
            "logic_spine_steps": spine_count,
            "mindmap_node_count": mindmap_node_count,
            "critical_fact_count": (
                len(analysis.get("critical_facts", []))
                if isinstance(analysis.get("critical_facts"), list)
                else 0
            ),
            "referenced_slides": referenced_slides,
        },
    }
    return report


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Validate analysis.json against extracted PPT evidence."
    )
    parser.add_argument("analysis", type=Path, help="Path to analysis.json")
    parser.add_argument(
        "--evidence",
        type=Path,
        required=True,
        help="Path to the extractor's evidence.json",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Treat coverage, resolution, and minimum-detail problems as errors",
    )
    parser.add_argument(
        "--report",
        type=Path,
        help="Optional path for a JSON validation report",
    )
    args = parser.parse_args()

    try:
        analysis = read_json(args.analysis)
        evidence = read_json(args.evidence)
        report = validate_analysis(analysis, evidence, strict=args.strict)
    except Exception as exc:
        print(f"Validation could not run: {exc}", file=sys.stderr)
        return 2

    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["valid"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
