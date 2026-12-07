#!/usr/bin/env python3
"""Build a Word summary and mind-map artifacts from validated analysis JSON."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

from mindmap_render import render_mindmap_outputs
from validate_analysis import read_json, validate_analysis


INK = "1D252C"
MUTED = "69737A"
HAIRLINE = "DAD7CF"
SECTION_THEMES = [
    {"accent": "246A61", "soft": "EDF4F2"},
    {"accent": "B45B3E", "soft": "F7ECE8"},
    {"accent": "9A711E", "soft": "F7F1E3"},
    {"accent": "6D526A", "soft": "F2EDF1"},
    {"accent": "4E6C3A", "soft": "EEF3EA"},
]


def safe_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def set_run_font(
    run: Any,
    *,
    name: str = "Aptos",
    east_asia: str = "Microsoft YaHei",
    size: float | None = None,
    bold: bool | None = None,
    color: str | None = None,
) -> None:
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), name)
    r_fonts.set(qn("w:hAnsi"), name)
    r_fonts.set(qn("w:eastAsia"), east_asia)


def set_style_font(style: Any, size: float, color: str, bold: bool = False) -> None:
    style.font.name = "Aptos"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(color)
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), "Aptos")
    r_fonts.set(qn("w:hAnsi"), "Aptos")
    r_fonts.set(qn("w:eastAsia"), "Microsoft YaHei")


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Cm(1.75)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    normal = document.styles["Normal"]
    set_style_font(normal, 11, INK, False)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.32

    title = document.styles["Title"]
    set_style_font(title, 27, "000000", True)
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(10)
    title.paragraph_format.keep_with_next = True

    heading1 = document.styles["Heading 1"]
    set_style_font(heading1, 18, "000000", True)
    heading1.paragraph_format.space_before = Pt(18)
    heading1.paragraph_format.space_after = Pt(9)
    heading1.paragraph_format.keep_with_next = True

    heading2 = document.styles["Heading 2"]
    set_style_font(heading2, 15, "000000", True)
    heading2.paragraph_format.space_before = Pt(15)
    heading2.paragraph_format.space_after = Pt(6)
    heading2.paragraph_format.keep_with_next = True

    heading3 = document.styles["Heading 3"]
    set_style_font(heading3, 11.5, "000000", True)
    heading3.paragraph_format.space_before = Pt(10)
    heading3.paragraph_format.space_after = Pt(4)
    heading3.paragraph_format.keep_with_next = True


def set_cell_shading(cell: Any, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")


def set_cell_margins(cell: Any, top: int = 80, start: int = 100, bottom: int = 80, end: int = 100) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_editorial_table_borders(table: Any) -> None:
    """只保留浅色横线，去掉竖线和外框。"""
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "right", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "nil")
    for edge in ("bottom", "insideH"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), HAIRLINE)


def set_cell_border(
    cell: Any,
    *,
    top: tuple[str, int] | None = None,
    bottom: tuple[str, int] | None = None,
) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge, value in (("top", top), ("bottom", bottom)):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        if value is None:
            node.set(qn("w:val"), "nil")
            continue
        color, size = value
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(size))
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def set_repeat_table_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def prevent_row_split(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def set_cell_text(
    cell: Any,
    text: str,
    *,
    bold: bool = False,
    size: float = 9,
    color: str = "1F2937",
    align: Any = None,
) -> None:
    cell.text = safe_text(text)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(cell)
    paragraph = cell.paragraphs[0]
    if align is not None:
        paragraph.alignment = align
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.1
    for run in paragraph.runs:
        set_run_font(run, size=size, bold=bold, color=color)


def add_heading(document: Document, text: str, level: int) -> Any:
    return document.add_heading(safe_text(text), level=level)


def add_body_paragraph(
    document: Document,
    text: str,
    *,
    bold: bool = False,
    size: float = 11,
    color: str = "000000",
) -> Any:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(safe_text(text))
    set_run_font(run, size=size, bold=bold, color=color)
    return paragraph


def add_table(
    document: Document,
    headers: list[str],
    rows: list[list[str]],
    widths_cm: list[float],
    *,
    font_size: float = 8.8,
    center_columns: set[int] | None = None,
) -> Any:
    table = document.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_editorial_table_borders(table)
    header_row = table.rows[0]
    set_repeat_table_header(header_row)
    center_columns = center_columns or set()
    for index, header in enumerate(headers):
        cell = header_row.cells[index]
        cell.width = Cm(widths_cm[index])
        set_cell_shading(cell, "F0EEE8")
        set_cell_border(cell, top=(INK, "10"), bottom=(INK, "8"))
        set_cell_text(
            cell,
            header,
            bold=True,
            size=8.3,
            color=INK,
            align=WD_ALIGN_PARAGRAPH.LEFT,
        )

    for row_index, row_values in enumerate(rows):
        row = table.add_row()
        prevent_row_split(row)
        for column_index, value in enumerate(row_values):
            cell = row.cells[column_index]
            cell.width = Cm(widths_cm[column_index])
            if row_index % 2 == 1:
                set_cell_shading(cell, "FBFAF7")
            set_cell_text(
                cell,
                value,
                size=font_size,
                align=(
                    WD_ALIGN_PARAGRAPH.CENTER
                    if column_index in center_columns
                    else WD_ALIGN_PARAGRAPH.LEFT
                ),
            )
    document.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def add_kpi_dashboard(document: Document, analysis: dict[str, Any]) -> None:
    facts = analysis.get("critical_facts", [])
    if not facts:
        return
    selected = facts[:4]
    columns = len(selected)
    table = document.add_table(rows=1, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_editorial_table_borders(table)
    card_width = 15.8 / columns
    for index, item in enumerate(selected):
        cell = table.cell(0, index)
        cell.width = Cm(card_width)
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        set_cell_shading(cell, theme["soft"])
        set_cell_border(cell, top=(theme["accent"], "18"), bottom=None)
        set_cell_margins(cell, top=185, bottom=155, start=165, end=165)
        cell.text = ""
        label = cell.paragraphs[0]
        label.paragraph_format.space_after = Pt(5)
        label_run = label.add_run(safe_text(item.get("label")))
        set_run_font(label_run, size=8.2, bold=True, color=theme["accent"])
        value = cell.add_paragraph()
        value.paragraph_format.space_after = Pt(5)
        value_run = value.add_run(safe_text(item.get("value")))
        set_run_font(value_run, size=15.2, bold=True, color=INK)
        meaning = cell.add_paragraph()
        meaning.paragraph_format.space_after = Pt(0)
        meaning_run = meaning.add_run(safe_text(item.get("meaning")))
        set_run_font(meaning_run, size=8.3, color=MUTED)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def add_section_lead(document: Document, number: int, central_message: str) -> None:
    theme = SECTION_THEMES[(number - 1) % len(SECTION_THEMES)]
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(9)
    number_run = paragraph.add_run(f"{number:02d}   ")
    set_run_font(number_run, size=9.5, bold=True, color=theme["accent"])
    message = paragraph.add_run(safe_text(central_message))
    set_run_font(message, size=12.2, bold=True, color=INK)


def add_insight_rows(
    document: Document,
    items: list[dict[str, Any]],
    *,
    text_key: str = "text",
) -> None:
    if not items:
        return
    table = document.add_table(rows=len(items), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_editorial_table_borders(table)
    for index, item in enumerate(items):
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        row = table.rows[index]
        prevent_row_split(row)
        number_cell = row.cells[0]
        number_cell.width = Cm(1.25)
        set_cell_margins(number_cell, top=150, bottom=150, start=0, end=90)
        number_cell.text = ""
        number_paragraph = number_cell.paragraphs[0]
        number_paragraph.paragraph_format.space_after = Pt(0)
        number_run = number_paragraph.add_run(f"{index + 1:02d}")
        set_run_font(number_run, size=10.5, bold=True, color=theme["accent"])

        text_cell = row.cells[1]
        text_cell.width = Cm(14.55)
        set_cell_margins(text_cell, top=150, bottom=150, start=80, end=40)
        text_cell.text = ""
        text_paragraph = text_cell.paragraphs[0]
        text_paragraph.paragraph_format.space_after = Pt(0)
        text_paragraph.paragraph_format.line_spacing = 1.28
        text_run = text_paragraph.add_run(safe_text(item.get(text_key)))
        set_run_font(text_run, size=10.6, color=INK)


def add_logic_sequence(document: Document, steps: list[dict[str, Any]]) -> None:
    if not steps:
        return
    add_heading(document, "内容脉络", 1)
    table = document.add_table(rows=len(steps), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_editorial_table_borders(table)
    for index, item in enumerate(steps):
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        row = table.rows[index]
        prevent_row_split(row)
        index_cell = row.cells[0]
        index_cell.width = Cm(1.25)
        set_cell_margins(index_cell, top=150, bottom=150, start=0, end=90)
        index_cell.text = ""
        index_paragraph = index_cell.paragraphs[0]
        index_paragraph.paragraph_format.space_after = Pt(0)
        index_run = index_paragraph.add_run(f"{index + 1:02d}")
        set_run_font(index_run, size=10.5, bold=True, color=theme["accent"])

        content_cell = row.cells[1]
        content_cell.width = Cm(14.55)
        set_cell_margins(content_cell, top=130, bottom=150, start=80, end=40)
        content_cell.text = ""
        label = content_cell.paragraphs[0]
        label.paragraph_format.space_after = Pt(3)
        label_run = label.add_run(safe_text(item.get("label")))
        set_run_font(label_run, size=10.7, bold=True, color=INK)
        message = content_cell.add_paragraph()
        message.paragraph_format.space_after = Pt(0)
        message.paragraph_format.line_spacing = 1.28
        message_run = message.add_run(safe_text(item.get("message")))
        set_run_font(message_run, size=10.1, color=MUTED)


def add_point_paragraph(document: Document, text: str, accent: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Cm(0.45)
    paragraph.paragraph_format.first_line_indent = Cm(-0.45)
    paragraph.paragraph_format.space_after = Pt(4)
    bullet = paragraph.add_run("•  ")
    set_run_font(bullet, size=10.5, bold=True, color=accent)
    value = paragraph.add_run(safe_text(text))
    set_run_font(value, size=10.4, color=INK)


def add_cover(document: Document, analysis: dict[str, Any]) -> None:
    meta = analysis["meta"]
    title = document.add_paragraph(style="Title")
    run = title.add_run(f"{safe_text(meta.get('title'))} 内容总结")
    set_run_font(run, size=27, bold=True, color="000000")

    thesis = document.add_paragraph()
    thesis.paragraph_format.space_after = Pt(14)
    thesis_run = thesis.add_run(safe_text(meta.get("one_sentence_thesis")))
    set_run_font(thesis_run, size=13.2, bold=True, color=SECTION_THEMES[0]["accent"])


def add_summary(document: Document, analysis: dict[str, Any]) -> None:
    add_heading(document, "核心判断", 1)
    add_insight_rows(document, analysis.get("executive_summary", [])[:4])


def add_logic_spine(document: Document, analysis: dict[str, Any]) -> None:
    steps = analysis.get("logic_spine", [])
    add_logic_sequence(document, steps)


def add_sections(document: Document, analysis: dict[str, Any]) -> None:
    add_heading(document, "详细分析", 1)
    for section_index, section in enumerate(analysis.get("sections", []), start=1):
        number = section.get("number", section_index)
        theme = SECTION_THEMES[(int(number) - 1) % len(SECTION_THEMES)]
        add_heading(document, safe_text(section.get("title")), 2)
        add_section_lead(document, int(number), section.get("central_message", ""))

        for subsection in section.get("subsections", []):
            add_heading(document, safe_text(subsection.get("title")), 3)
            add_body_paragraph(
                document,
                subsection.get("summary", ""),
                size=10.4,
                color=MUTED,
            )
            for point in subsection.get("points", []):
                add_point_paragraph(document, point.get("text", ""), theme["accent"])

        evidence_rows = section.get("evidence", [])
        if evidence_rows:
            rows = [
                [
                    safe_text(row.get("label")),
                    safe_text(row.get("value")),
                    safe_text(row.get("meaning")),
                ]
                for row in evidence_rows
            ]
            add_table(
                document,
                ["项目", "数值或事实", "说明"],
                rows,
                [3.2, 4.3, 8.3],
                font_size=9.2,
                center_columns=set(),
            )


def add_relationships(document: Document, analysis: dict[str, Any]) -> None:
    relationships = analysis.get("relationships", [])
    if not relationships:
        return
    add_heading(document, "关键联系", 1)
    relation_labels = {
        "causes": "带来",
        "enables": "支撑",
        "blocks": "限制",
        "depends_on": "依赖",
        "supports": "支撑",
        "contrasts_with": "对比",
    }
    for index, item in enumerate(relationships):
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(2)
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.paragraph_format.keep_with_next = True
        index_run = paragraph.add_run(f"{index + 1:02d}  ")
        set_run_font(index_run, size=9.2, bold=True, color=theme["accent"])
        from_run = paragraph.add_run(safe_text(item.get("from")))
        set_run_font(from_run, size=10.6, bold=True, color=INK)
        connector = relation_labels.get(item.get("relation"), safe_text(item.get("relation")))
        connector_run = paragraph.add_run(f"  {connector}  ")
        set_run_font(connector_run, size=9.6, color=MUTED)
        to_run = paragraph.add_run(safe_text(item.get("to")))
        set_run_font(to_run, size=10.6, bold=True, color=INK)
        explanation = document.add_paragraph()
        explanation.paragraph_format.left_indent = Cm(0.72)
        explanation.paragraph_format.space_after = Pt(8)
        explanation_run = explanation.add_run(safe_text(item.get("explanation")))
        set_run_font(explanation_run, size=9.8, color=MUTED)


def add_risks(document: Document, analysis: dict[str, Any]) -> None:
    risks = analysis.get("risks_and_gaps", [])
    if not risks:
        return
    add_heading(document, "需要留意", 1)
    for item in risks:
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.left_indent = Cm(0.45)
        paragraph.paragraph_format.first_line_indent = Cm(-0.45)
        paragraph.paragraph_format.space_after = Pt(3)
        bullet = paragraph.add_run("•  ")
        set_run_font(bullet, size=10.5, bold=True, color=SECTION_THEMES[1]["accent"])
        risk_run = paragraph.add_run(safe_text(item.get("text")))
        set_run_font(risk_run, size=10.4, bold=True, color=INK)
        impact = document.add_paragraph()
        impact.paragraph_format.left_indent = Cm(0.45)
        impact.paragraph_format.space_after = Pt(8)
        impact_run = impact.add_run(safe_text(item.get("impact")))
        set_run_font(impact_run, size=9.8, color=MUTED)


def add_actions(document: Document, analysis: dict[str, Any]) -> None:
    actions = analysis.get("recommended_actions", [])
    if not actions:
        return
    add_heading(document, "接下来怎么做", 1)
    priority_labels = {"high": "优先", "medium": "推进", "low": "留意"}
    rows = [
        [
            safe_text(item.get("action")),
            safe_text(item.get("rationale")),
            priority_labels.get(item.get("priority"), safe_text(item.get("priority"))),
        ]
        for item in actions
    ]
    add_table(
        document,
        ["行动", "理由", "节奏"],
        rows,
        [7.2, 7.3, 1.8],
        font_size=9.2,
        center_columns={2},
    )


def create_word_document(
    analysis: dict[str, Any],
    output_path: Path,
) -> None:
    document = Document()
    configure_document(document)
    document.core_properties.title = safe_text(analysis["meta"].get("title"))
    document.core_properties.subject = "PPT 逻辑总结"
    document.core_properties.author = "ppt-summary-mindmap"
    document.core_properties.comments = "Source-grounded summary generated from presentation evidence."

    add_cover(document, analysis)
    if analysis.get("critical_facts"):
        add_kpi_dashboard(document, analysis)
    add_summary(document, analysis)

    document.add_page_break()
    add_logic_spine(document, analysis)
    add_sections(document, analysis)
    add_relationships(document, analysis)
    add_risks(document, analysis)
    add_actions(document, analysis)
    document.save(output_path)


def document_text(document: Document) -> str:
    parts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def sanitize_basename(value: str) -> str:
    value = re.sub(r'[\\/:*?"<>|]+', "_", safe_text(value))
    value = value.strip(" ._")
    return value[:100] or "PPT总结"


def write_manifest(
    out_dir: Path,
    analysis_path: Path,
    evidence_path: Path,
    artifacts: dict[str, Any],
    render_validation: dict[str, Any],
) -> Path:
    manifest = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "source_analysis": str(analysis_path.resolve()),
        "source_evidence": str(evidence_path.resolve()),
        "artifacts": artifacts,
        "validation": render_validation,
    }
    manifest_path = out_dir / "manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return manifest_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description="根据 analysis.json 生成 Word 总结和可编辑思维导图。"
    )
    parser.add_argument("analysis", type=Path, help="analysis.json 路径")
    parser.add_argument(
        "--evidence",
        type=Path,
        required=True,
        help="提取器生成的 evidence.json 路径",
    )
    parser.add_argument("--out-dir", type=Path, required=True, help="成品输出目录")
    parser.add_argument(
        "--basename",
        help="输出文件名前缀；默认使用分析标题",
    )
    args = parser.parse_args()

    try:
        analysis = read_json(args.analysis)
        evidence = read_json(args.evidence)
        validation = validate_analysis(analysis, evidence, strict=True)
    except Exception as exc:
        print(f"无法读取或校验输入：{exc}", file=sys.stderr)
        return 2

    if not validation["valid"]:
        print("严格校验未通过，未生成成品。", file=sys.stderr)
        for error in validation["errors"]:
            print(f"- {error}", file=sys.stderr)
        return 1

    args.out_dir.mkdir(parents=True, exist_ok=True)
    basename = sanitize_basename(
        args.basename or safe_text(analysis["meta"].get("title")) or "PPT总结"
    )
    docx_path = args.out_dir / f"{basename}_总结.docx"
    analysis_copy_path = args.out_dir / f"{basename}_分析数据.json"

    create_word_document(analysis, docx_path)
    shutil.copyfile(args.analysis, analysis_copy_path)
    mindmap_result = render_mindmap_outputs(analysis, args.out_dir, basename)

    reopened = Document(docx_path)
    word_text = document_text(reopened)
    critical_values = [
        safe_text(item.get("value"))
        for item in analysis.get("critical_facts", [])[:4]
        if safe_text(item.get("value"))
    ]
    missing_values = [value for value in critical_values if value not in word_text]
    forbidden_terms = {
        "受众：",
        "决策摘要",
        "附录：逐页覆盖清单",
        "分析质量说明",
        "来源：",
    }
    forbidden_found = sorted(term for term in forbidden_terms if term in word_text)
    visible_page_refs = re.findall(r"第\s*\d[\d、,\-\s]*页", word_text)
    text_lint_issues: list[str] = []
    for pattern, label in (
        (r"[，。；：]{2,}", "重复中文标点"),
        (r"[ \t]+[，。；：！？]", "标点前空格"),
        (r"\b(?:TODO|FIXME|undefined|None)\b", "未完成占位内容"),
        (r"来源未标注", "来源占位内容"),
    ):
        if re.search(pattern, word_text):
            text_lint_issues.append(label)
    italic_runs = sum(
        1
        for paragraph in reopened.paragraphs
        for run in paragraph.runs
        if run.italic
    )
    svg_path = Path(mindmap_result["files"]["svg"])
    drawio_path = Path(mindmap_result["files"]["drawio"])
    html_path = Path(mindmap_result["files"]["html"])
    markdown_path = Path(mindmap_result["files"]["mermaid"])
    ET.parse(svg_path)
    ET.parse(drawio_path)
    html_text = html_path.read_text(encoding="utf-8")
    markdown_text = markdown_path.read_text(encoding="utf-8")

    checks = {
        "docx_reopened": True,
        "docx_paragraph_count": len(reopened.paragraphs),
        "docx_table_count": len(reopened.tables),
        "docx_has_visual_summary": all(
            marker in word_text
            for marker in ("核心判断", "内容脉络", "详细分析")
        ),
        "critical_values_missing_from_docx": missing_values,
        "forbidden_terms_found": forbidden_found,
        "visible_source_page_refs": visible_page_refs,
        "text_lint_issues": text_lint_issues,
        "italic_runs": italic_runs,
        "svg_parsed": svg_path.stat().st_size > 0,
        "drawio_parsed": drawio_path.stat().st_size > 0,
        "html_has_svg": "<svg" in html_text and "__mindmapReady" in html_text,
        "html_has_interactions": all(
            marker in html_text
            for marker in (
                "collapse-control",
                "显示全部",
                "实际大小",
                "is-muted",
                "pointermove",
            )
        ),
        "mermaid_present": "```mermaid" in markdown_text and "mindmap" in markdown_text,
    }
    valid_render = (
        checks["docx_paragraph_count"] > 10
        and checks["docx_table_count"] >= 2
        and checks["docx_has_visual_summary"]
        and not missing_values
        and not forbidden_found
        and not visible_page_refs
        and not text_lint_issues
        and italic_runs == 0
        and checks["svg_parsed"]
        and checks["drawio_parsed"]
        and checks["html_has_svg"]
        and checks["html_has_interactions"]
        and checks["mermaid_present"]
    )
    render_validation = {
        "valid": valid_render,
        "checks": checks,
        "analysis_validation": validation,
    }
    render_validation_path = args.out_dir / "render-validation.json"
    render_validation_path.write_text(
        json.dumps(render_validation, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    artifacts = {
        "word": str(docx_path.resolve()),
        "mindmap_drawio": mindmap_result["files"]["drawio"],
        "mindmap_svg": mindmap_result["files"]["svg"],
        "mindmap_html": mindmap_result["files"]["html"],
        "mindmap_mermaid": mindmap_result["files"]["mermaid"],
        "analysis_copy": str(analysis_copy_path.resolve()),
        "render_validation": str(render_validation_path.resolve()),
    }
    manifest_path = write_manifest(
        args.out_dir,
        args.analysis,
        args.evidence,
        artifacts,
        render_validation,
    )

    print(f"Word 总结：{docx_path.resolve()}")
    print(f"交互式思维导图：{html_path.resolve()}")
    print(f"可编辑 draw.io 思维导图：{drawio_path.resolve()}")
    print(f"SVG 思维导图：{svg_path.resolve()}")
    print(f"Mermaid 思维导图：{markdown_path.resolve()}")
    print(f"输出清单：{manifest_path.resolve()}")
    if not valid_render:
        print("成品文件校验未通过。", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
