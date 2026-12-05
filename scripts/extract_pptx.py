#!/usr/bin/env python3
"""从 .ppt/.pptx 中提取逐页证据。旧版 .ppt 会在后台转换为 .pptx。"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn

from prepare_presentation import prepare_presentation


def safe_text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def unique_strings(values: list[str]) -> list[str]:
    output: list[str] = []
    seen: set[str] = set()
    for value in values:
        cleaned = safe_text(value)
        if cleaned and cleaned not in seen:
            output.append(cleaned)
            seen.add(cleaned)
    return output


def shape_type_name(shape: Any) -> str:
    shape_type = shape.shape_type
    if shape_type is None:
        return "SHAPE"
    try:
        return shape_type.name
    except AttributeError:
        return str(shape_type)


def shape_alt_text(shape: Any) -> str:
    descriptions: list[str] = []
    for attr in ("descr", "title"):
        try:
            descriptions.extend(shape._element.xpath(f".//@{attr}"))
        except Exception:
            continue
    return safe_text(" | ".join(descriptions))


def paragraph_texts(text_frame: Any) -> list[dict[str, Any]]:
    paragraphs: list[dict[str, Any]] = []
    for paragraph in text_frame.paragraphs:
        text = safe_text(paragraph.text)
        if not text:
            continue
        paragraphs.append(
            {
                "text": text,
                "level": int(paragraph.level or 0),
                "alignment": (
                    paragraph.alignment.name
                    if paragraph.alignment is not None
                    else None
                ),
            }
        )
    return paragraphs


def table_data(table: Any) -> dict[str, Any]:
    rows: list[list[str]] = []
    for row in table.rows:
        rows.append([safe_text(cell.text) for cell in row.cells])
    return {
        "row_count": len(rows),
        "column_count": table.columns.__len__(),
        "rows": rows,
    }


def chart_value(value: Any) -> float | int | str | None:
    if value is None:
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return safe_text(value)
    if number.is_integer():
        return int(number)
    return round(number, 8)


def chart_data(chart: Any) -> dict[str, Any]:
    title = ""
    try:
        if chart.has_title:
            title = safe_text(chart.chart_title.text_frame.text)
    except Exception:
        title = ""

    categories: list[str] = []
    try:
        categories = [
            safe_text(category)
            for category in chart.plots[0].categories
        ]
    except Exception:
        categories = []

    series: list[dict[str, Any]] = []
    for item in chart.series:
        try:
            values = [chart_value(value) for value in item.values]
        except Exception:
            values = []
        series.append(
            {
                "name": safe_text(item.name),
                "values": values,
            }
        )

    return {
        "chart_type": (
            chart.chart_type.name
            if getattr(chart, "chart_type", None) is not None
            else None
        ),
        "title": title,
        "categories": categories,
        "series": series,
    }


def save_image(image: Any, images_dir: Path, index: int, shape_name: str) -> dict[str, Any]:
    images_dir.mkdir(parents=True, exist_ok=True)
    blob = image.blob
    digest = hashlib.sha256(blob).hexdigest()
    ext = safe_text(image.ext).lower() or "bin"
    ext = re.sub(r"[^a-z0-9]", "", ext) or "bin"
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", shape_name).strip("_")[:40]
    filename = f"image_{index:03d}_{digest[:10]}"
    if stem:
        filename += f"_{stem}"
    path = images_dir / f"{filename}.{ext}"
    if not path.exists():
        path.write_bytes(blob)
    return {
        "sha256": digest,
        "bytes": len(blob),
        "format": ext,
        "path": str(path),
    }


def iter_group_shapes(shapes: Any):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield shape
            yield from iter_group_shapes(shape.shapes)
        else:
            yield shape


def extract_slide(slide: Any, slide_number: int, images_dir: Path) -> dict[str, Any]:
    text_blocks: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    charts: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    other_shapes: list[dict[str, Any]] = []
    title_candidates: list[str] = []
    image_index = 0
    xml_texts: list[str] = []

    for shape in iter_group_shapes(slide.shapes):
        name = safe_text(getattr(shape, "name", ""))
        shape_type = shape_type_name(shape)
        alt_text = shape_alt_text(shape)

        placeholder_type = ""
        try:
            if shape.is_placeholder:
                placeholder_type = shape.placeholder_format.type.name
        except Exception:
            placeholder_type = ""

        if shape.has_text_frame:
            paragraphs = paragraph_texts(shape.text_frame)
            if paragraphs:
                block_text = "\n".join(item["text"] for item in paragraphs)
                text_blocks.append(
                    {
                        "shape_name": name,
                        "shape_type": shape_type,
                        "placeholder_type": placeholder_type,
                        "alt_text": alt_text,
                        "x": int(shape.left or 0),
                        "y": int(shape.top or 0),
                        "width": int(shape.width or 0),
                        "height": int(shape.height or 0),
                        "paragraphs": paragraphs,
                        "text": block_text,
                    }
                )
                if placeholder_type in {
                    PP_PLACEHOLDER.TITLE.name,
                    PP_PLACEHOLDER.CENTER_TITLE.name,
                    PP_PLACEHOLDER.VERTICAL_TITLE.name,
                }:
                    title_candidates.extend(item["text"] for item in paragraphs)

        if getattr(shape, "has_table", False):
            tables.append(
                {
                    "shape_name": name,
                    "alt_text": alt_text,
                    "table": table_data(shape.table),
                }
            )

        if getattr(shape, "has_chart", False):
            charts.append(
                {
                    "shape_name": name,
                    "alt_text": alt_text,
                    "chart": chart_data(shape.chart),
                }
            )

        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
            image_index += 1
            try:
                image_meta = save_image(shape.image, images_dir, image_index, name)
            except Exception as exc:
                image_meta = {"error": str(exc)}
            image_meta.update(
                {
                    "shape_name": name,
                    "alt_text": alt_text,
                    "x": int(shape.left or 0),
                    "y": int(shape.top or 0),
                    "width": int(shape.width or 0),
                    "height": int(shape.height or 0),
                }
            )
            images.append(image_meta)

        if not (
            shape.has_text_frame
            or getattr(shape, "has_table", False)
            or getattr(shape, "has_chart", False)
            or getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE
        ):
            other_shapes.append(
                {
                    "shape_name": name,
                    "shape_type": shape_type,
                    "alt_text": alt_text,
                    "has_media": bool(getattr(shape, "has_media", False)),
                }
            )

        try:
            for text_node in shape._element.iter(qn("a:t")):
                xml_texts.append(safe_text(text_node.text))
        except Exception:
            pass

    text_blocks.sort(key=lambda item: (item["y"], item["x"], item["shape_name"]))
    combined_text = "\n".join(block["text"] for block in text_blocks)
    table_texts = [
        cell
        for table_item in tables
        for row in table_item["table"]["rows"]
        for cell in row
        if cell
    ]
    chart_texts: list[str] = []
    for chart_item in charts:
        chart = chart_item["chart"]
        if chart.get("title"):
            chart_texts.append(chart["title"])
        chart_texts.extend(chart.get("categories", []))
        for series in chart.get("series", []):
            if series.get("name"):
                chart_texts.append(series["name"])
            chart_texts.extend(str(value) for value in series.get("values", []))
    searchable_text = "\n".join([combined_text, *table_texts, *chart_texts])
    all_known_text = set(re.findall(r"[\w\u4e00-\u9fff%.,:;+\-()/]+", searchable_text))
    missing_xml_text: list[str] = []
    for text in unique_strings(xml_texts):
        tokens = set(re.findall(r"[\w\u4e00-\u9fff%.,:;+\-()/]+", text))
        if text not in combined_text and not tokens.issubset(all_known_text):
            missing_xml_text.append(text)

    notes = ""
    try:
        if slide.has_notes_slide:
            notes = safe_text(slide.notes_slide.notes_text_frame.text)
    except Exception:
        notes = ""

    title = next((safe_text(value) for value in title_candidates if safe_text(value)), "")
    if not title and text_blocks:
        title = safe_text(text_blocks[0]["text"].splitlines()[0])

    char_count = len(re.sub(r"\s+", "", searchable_text))
    chart_count = len(charts)
    table_count = len(tables)
    image_count = len(images)
    visual_review_required = (
        chart_count > 0
        or (image_count > 0 and char_count < 60)
        or bool(missing_xml_text)
    )

    review_reasons: list[str] = []
    if visual_review_required:
        if image_count:
            review_reasons.append(f"{image_count} embedded image(s) may contain labels or evidence")
        if chart_count:
            review_reasons.append("chart meaning may depend on axis labels or annotations")
        if missing_xml_text:
            review_reasons.append("text exists only in non-standard XML structures")
        if char_count < 80:
            review_reasons.append(f"only {char_count} extracted text characters")

    return {
        "slide": slide_number,
        "title": title,
        "text_blocks": text_blocks,
        "tables": tables,
        "charts": charts,
        "images": images,
        "other_shapes": other_shapes,
        "xml_only_text": missing_xml_text,
        "notes": notes,
        "stats": {
            "text_characters": char_count,
            "text_block_count": len(text_blocks),
            "table_count": table_count,
            "chart_count": chart_count,
            "image_count": image_count,
        },
        "visual_review_required": visual_review_required,
        "visual_review_reasons": review_reasons,
    }


def markdown_escape(value: str) -> str:
    return value.replace("|", "\\|")


def write_evidence_markdown(evidence: dict[str, Any], path: Path) -> None:
    lines: list[str] = [
        "# PowerPoint evidence",
        "",
        f"- Source: `{evidence['source_file']}`",
        f"- Slides: {evidence['stats']['slide_count']}",
        f"- Extracted: {evidence['extracted_at']}",
        "",
    ]
    conversion = evidence.get("conversion", {})
    if conversion.get("method"):
        lines.append(f"- Conversion: {conversion['method']}")
    if evidence.get("legacy_warning"):
        lines.append(f"> {evidence['legacy_warning']}")
    if conversion or evidence.get("legacy_warning"):
        lines.append("")

    for slide in evidence["slides"]:
        lines.append(f"## Slide {slide['slide']}: {slide['title'] or '(untitled)'}")
        lines.append("")
        if slide["visual_review_required"]:
            reasons = "; ".join(slide["visual_review_reasons"])
            lines.append(f"> Visual review required: {reasons}")
            lines.append("")

        lines.append("### Text")
        if slide["text_blocks"]:
            for block in slide["text_blocks"]:
                label = block["placeholder_type"] or block["shape_type"]
                lines.append(f"- **{label} / {block['shape_name']}**:")
                for paragraph in block["paragraphs"]:
                    indent = "  " * int(paragraph["level"])
                    lines.append(f"  {indent}- {paragraph['text']}")
        else:
            lines.append("- (none)")
        lines.append("")

        if slide["tables"]:
            lines.append("### Tables")
            for table_index, table in enumerate(slide["tables"], start=1):
                table_value = table["table"]
                lines.append(
                    f"**Table {table_index}: {table.get('shape_name') or '(unnamed)'}**"
                )
                lines.append("")
                if table_value["rows"]:
                    lines.append(
                        "| "
                        + " | ".join(markdown_escape(cell) for cell in table_value["rows"][0])
                        + " |"
                    )
                    lines.append(
                        "| " + " | ".join("---" for _ in table_value["rows"][0]) + " |"
                    )
                    for row in table_value["rows"][1:]:
                        lines.append(
                            "| " + " | ".join(markdown_escape(cell) for cell in row) + " |"
                        )
                lines.append("")

        if slide["charts"]:
            lines.append("### Charts")
            for chart_index, chart_item in enumerate(slide["charts"], start=1):
                chart = chart_item["chart"]
                lines.append(
                    f"- Chart {chart_index}: {chart_item.get('shape_name') or '(unnamed)'}; "
                    f"type={chart.get('chart_type')}; title={chart.get('title') or '(none)'}"
                )
                if chart["categories"]:
                    lines.append(f"  Categories: {', '.join(chart['categories'])}")
                for series in chart["series"]:
                    lines.append(
                        f"  Series {series['name'] or '(unnamed)'}: "
                        f"{', '.join(str(value) for value in series['values'])}"
                    )
            lines.append("")

        if slide["notes"]:
            lines.append("### Speaker notes")
            lines.append(slide["notes"])
            lines.append("")

        if slide["xml_only_text"]:
            lines.append("### Text found only in XML")
            for text in slide["xml_only_text"]:
                lines.append(f"- {text}")
            lines.append("")

        if slide["images"]:
            lines.append("### Embedded images")
            for image in slide["images"]:
                lines.append(
                    f"- `{image.get('path', '')}`; alt=`{image.get('alt_text', '')}`; "
                    f"size={image.get('width', 0)}x{image.get('height', 0)}"
                )
            lines.append("")

        if slide["other_shapes"]:
            lines.append("### Other shapes")
            for shape in slide["other_shapes"]:
                lines.append(
                    f"- {shape['shape_type']} / {shape['shape_name']}; "
                    f"alt=`{shape['alt_text']}`; media={shape['has_media']}"
                )
            lines.append("")

    path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def extract(input_path: Path, out_dir: Path) -> dict[str, Any]:
    input_path = input_path.expanduser().resolve()
    if input_path.suffix.lower() not in {".ppt", ".pptx"}:
        raise ValueError("仅支持 .ppt 和 .pptx 文件。")
    if not input_path.is_file():
        raise FileNotFoundError(f"找不到演示文稿：{input_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    images_dir = out_dir / "images"
    legacy_warning = ""
    try:
        prepared = prepare_presentation(input_path, out_dir / "converted")
        working_path = Path(prepared["working_file"])
        presentation = Presentation(str(working_path))
        slides = [
            extract_slide(slide, index, images_dir)
            for index, slide in enumerate(presentation.slides, start=1)
        ]
        core = presentation.core_properties
        metadata = {
            "title": safe_text(core.title),
            "subject": safe_text(core.subject),
            "author": safe_text(core.author),
            "keywords": safe_text(core.keywords),
            "created": core.created.isoformat() if core.created else None,
            "modified": core.modified.isoformat() if core.modified else None,
        }
        conversion = {
            "converted": prepared["converted"],
            "method": prepared["conversion_method"],
            "legacy_mode": False,
        }
    except Exception as conversion_error:
        if input_path.suffix.lower() != ".ppt":
            raise
        from legacy_ppt import extract_legacy_ppt

        legacy = extract_legacy_ppt(input_path)
        slides = legacy["slides"]
        working_path = input_path
        metadata = {
            "title": input_path.stem,
            "subject": "",
            "author": "",
            "keywords": "",
            "created": None,
            "modified": None,
        }
        conversion = {
            "converted": False,
            "method": "旧版 PPT 纯 Python 文本回退",
            "legacy_mode": True,
            "legacy_slide_containers": legacy["legacy_slide_containers"],
            "conversion_error": str(conversion_error).strip()[:1200],
        }
        legacy_warning = (
            "旧版 .ppt 的无界面转换不可用，已使用纯 Python 文本回退。"
            "文本可用于总结，但图片、图表和精确版式仍需原文件复核。"
        )

    evidence: dict[str, Any] = {
        "schema_version": "1.0",
        "source_file": str(input_path),
        "working_file": str(working_path),
        "conversion": conversion,
        "legacy_warning": legacy_warning,
        "extracted_at": datetime.now(timezone.utc).isoformat(),
        "metadata": metadata,
        "stats": {
            "slide_count": len(slides),
            "text_character_count": sum(
                slide["stats"]["text_characters"] for slide in slides
            ),
            "table_count": sum(slide["stats"]["table_count"] for slide in slides),
            "chart_count": sum(slide["stats"]["chart_count"] for slide in slides),
            "image_count": sum(slide["stats"]["image_count"] for slide in slides),
            "visual_review_required_slides": [
                slide["slide"]
                for slide in slides
                if slide["visual_review_required"]
            ],
        },
        "slides": slides,
    }
    return evidence


def main() -> int:
    parser = argparse.ArgumentParser(
        description="从 PPT/PPTX 中提取文字、表格、图表、备注和图片元数据。"
    )
    parser.add_argument("input", type=Path, help=".ppt 或 .pptx 文件路径")
    parser.add_argument(
        "--out-dir",
        type=Path,
        required=True,
        help="用于保存 evidence.json、evidence.md、图片和 manifest.json 的目录",
    )
    args = parser.parse_args()

    try:
        evidence = extract(args.input, args.out_dir)
    except Exception as exc:
        print(f"提取失败：{exc}", file=sys.stderr)
        return 1

    evidence_path = args.out_dir / "evidence.json"
    markdown_path = args.out_dir / "evidence.md"
    manifest_path = args.out_dir / "manifest.json"
    evidence_path.write_text(
        json.dumps(evidence, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    write_evidence_markdown(evidence, markdown_path)
    manifest = {
        "source_file": evidence["source_file"],
        "working_file": evidence["working_file"],
        "conversion": evidence["conversion"],
        "legacy_warning": evidence.get("legacy_warning", ""),
        "extracted_at": evidence["extracted_at"],
        "stats": evidence["stats"],
        "files": {
            "evidence_json": str(evidence_path.resolve()),
            "evidence_markdown": str(markdown_path.resolve()),
            "images_dir": str((args.out_dir / "images").resolve()),
        },
    }
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print(f"已提取 {evidence['stats']['slide_count']} 页幻灯片。")
    print(f"结构化证据：{evidence_path.resolve()}")
    print(f"逐页复核文本：{markdown_path.resolve()}")
    if evidence["stats"]["visual_review_required_slides"]:
        review_slides = evidence["stats"]["visual_review_required_slides"]
        if len(review_slides) <= 12:
            slides = ", ".join(str(number) for number in review_slides)
            print(f"需要视觉复核的页面：{slides}")
        else:
            preview = ", ".join(str(number) for number in review_slides[:8])
            print(
                f"需要视觉复核的页面共 {len(review_slides)} 页："
                f"{preview} 等"
            )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
