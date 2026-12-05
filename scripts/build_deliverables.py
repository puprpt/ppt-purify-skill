#!/usr/bin/env python3
"""Build a Word summary and mind-map artifacts from validated analysis JSON."""

from __future__ import annotations

import argparse
import html
import json
import re
import shutil
import sys
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

from mindmap_render import format_source_pages, render_mindmap_outputs
from validate_analysis import read_json, validate_analysis


TYPE_LABELS = {
    "fact": "事实",
    "inference": "推断",
    "recommendation": "建议",
}
ROLE_LABELS = {
    "cover": "封面",
    "agenda": "目录",
    "context": "背景",
    "evidence": "证据",
    "analysis": "分析",
    "process": "流程",
    "decision": "决策",
    "transition": "过渡",
    "appendix": "附录",
}
STATUS_LABELS = {
    "substantive": "实质内容",
    "cover": "封面",
    "agenda": "目录",
    "transition": "过渡",
    "appendix": "附录",
    "visual_only": "视觉内容",
    "unreadable": "未能读取",
}
BLUE = "2563EB"
DARK_BLUE = "1E3A8A"
SLATE = "475569"
LIGHT_BLUE = "EAF2FF"
LIGHT_GRAY = "F1F5F9"
BORDER = "CBD5E1"
SECTION_THEMES = [
    {"accent": "2563EB", "soft": "EFF6FF", "tint": "DBEAFE"},
    {"accent": "0F766E", "soft": "F0FDFA", "tint": "CCFBF1"},
    {"accent": "B45309", "soft": "FFF7ED", "tint": "FFEDD5"},
    {"accent": "BE123C", "soft": "FFF1F2", "tint": "FFE4E6"},
    {"accent": "6D28D9", "soft": "F5F3FF", "tint": "EDE9FE"},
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
    section.top_margin = Cm(1.9)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(2.1)
    section.right_margin = Cm(2.1)

    normal = document.styles["Normal"]
    set_style_font(normal, 11, "000000", False)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.25

    title = document.styles["Title"]
    set_style_font(title, 24, "000000", True)
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(8)
    title.paragraph_format.keep_with_next = True

    heading1 = document.styles["Heading 1"]
    set_style_font(heading1, 16, "000000", True)
    heading1.paragraph_format.space_before = Pt(14)
    heading1.paragraph_format.space_after = Pt(7)
    heading1.paragraph_format.keep_with_next = True

    heading2 = document.styles["Heading 2"]
    set_style_font(heading2, 12.5, "000000", True)
    heading2.paragraph_format.space_before = Pt(10)
    heading2.paragraph_format.space_after = Pt(4)
    heading2.paragraph_format.keep_with_next = True

    heading3 = document.styles["Heading 3"]
    set_style_font(heading3, 11, "000000", True)
    heading3.paragraph_format.space_before = Pt(7)
    heading3.paragraph_format.space_after = Pt(3)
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


def set_table_borders(table: Any, color: str = BORDER, size: str = "6") -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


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
    italic: bool = False,
    size: float = 11,
    color: str = "000000",
) -> Any:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(safe_text(text))
    set_run_font(run, size=size, bold=bold, color=color)
    run.italic = italic
    return paragraph


def add_source_run(paragraph: Any, refs: Any) -> None:
    source = format_source_pages(refs)
    if not source:
        return
    run = paragraph.add_run(f"  [{source}]")
    set_run_font(run, size=8.2, bold=False, color=BLUE)


def add_type_run(paragraph: Any, item_type: Any) -> None:
    label = TYPE_LABELS.get(item_type)
    if not label:
        return
    if item_type == "fact":
        return
    run = paragraph.add_run(f"[{label}] ")
    set_run_font(run, size=9.5, bold=True, color="B45309" if item_type == "inference" else "047857")


def add_bullet(document: Document, text: str, refs: Any, item_type: Any = None) -> Any:
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.space_after = Pt(3)
    add_type_run(paragraph, item_type)
    run = paragraph.add_run(safe_text(text))
    set_run_font(run, size=10.6, color="000000")
    add_source_run(paragraph, refs)
    return paragraph


def add_labeled_paragraph(document: Document, label: str, value: str) -> Any:
    paragraph = document.add_paragraph()
    label_run = paragraph.add_run(f"{label}：")
    set_run_font(label_run, size=10.5, bold=True, color="000000")
    value_run = paragraph.add_run(safe_text(value))
    set_run_font(value_run, size=10.5, color="000000")
    return paragraph


def add_callout(document: Document, label: str, text: str, refs: Any = None) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(7)
    label_run = paragraph.add_run(f"{label}  ")
    set_run_font(label_run, size=9.2, bold=True, color=BLUE)
    value_run = paragraph.add_run(safe_text(text))
    set_run_font(value_run, size=11, bold=True, color="000000")
    add_source_run(paragraph, refs)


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
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    header_row = table.rows[0]
    set_repeat_table_header(header_row)
    center_columns = center_columns or set()
    for index, header in enumerate(headers):
        cell = header_row.cells[index]
        cell.width = Cm(widths_cm[index])
        set_cell_shading(cell, DARK_BLUE)
        set_cell_text(
            cell,
            header,
            bold=True,
            size=8.8,
            color="FFFFFF",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

    for row_index, row_values in enumerate(rows):
        row = table.add_row()
        prevent_row_split(row)
        for column_index, value in enumerate(row_values):
            cell = row.cells[column_index]
            cell.width = Cm(widths_cm[column_index])
            if row_index % 2 == 1:
                set_cell_shading(cell, "F8FAFC")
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
    selected = facts[:8]
    if len(selected) <= 4:
        columns = len(selected)
    elif len(selected) <= 6:
        columns = 3
    else:
        columns = 4
    row_count = (len(selected) + columns - 1) // columns
    table = document.add_table(rows=row_count, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table, color="D9E2EC", size="5")
    card_width = 16.0 / columns
    for index, item in enumerate(selected):
        row_index, column_index = divmod(index, columns)
        cell = table.cell(row_index, column_index)
        cell.width = Cm(card_width)
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        set_cell_shading(cell, theme["soft"])
        set_cell_margins(cell, top=145, bottom=145, start=150, end=150)
        cell.text = ""
        label = cell.paragraphs[0]
        label.paragraph_format.space_after = Pt(4)
        label_run = label.add_run(safe_text(item.get("label")))
        set_run_font(label_run, size=7.8, bold=True, color=theme["accent"])
        value = cell.add_paragraph()
        value.paragraph_format.space_after = Pt(4)
        value_run = value.add_run(safe_text(item.get("value")))
        set_run_font(value_run, size=13.2, bold=True, color="0F172A")
        source = cell.add_paragraph()
        source.paragraph_format.space_after = Pt(0)
        source_run = source.add_run(format_source_pages(item.get("source_slides")) or "来源未标注")
        set_run_font(source_run, size=7.2, color=theme["accent"])

    for index in range(len(selected), row_count * columns):
        _, column_index = divmod(index, columns)
        row_index = index // columns
        cell = table.cell(row_index, column_index)
        cell.text = ""
        set_cell_shading(cell, "FFFFFF")
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def add_section_band(
    document: Document,
    number: int,
    central_message: str,
    refs: Any,
) -> None:
    theme = SECTION_THEMES[(number - 1) % len(SECTION_THEMES)]
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_borders(table, color=theme["tint"], size="10")
    cell = table.cell(0, 0)
    set_cell_shading(cell, theme["soft"])
    set_cell_margins(cell, top=135, bottom=135, start=165, end=165)
    cell.text = ""
    kicker = cell.paragraphs[0]
    kicker.paragraph_format.space_after = Pt(3)
    kicker_run = kicker.add_run(f"SECTION {number:02d}")
    set_run_font(kicker_run, size=7.5, bold=True, color=theme["accent"])
    message = cell.add_paragraph()
    message.paragraph_format.space_after = Pt(0)
    message_run = message.add_run(safe_text(central_message))
    set_run_font(message_run, size=11.2, bold=True, color="0F172A")
    add_source_run(message, refs)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def add_logic_flow(document: Document, steps: list[dict[str, Any]]) -> bool:
    if not 2 <= len(steps) <= 4:
        return False
    columns = len(steps) * 2 - 1
    widths: list[float] = []
    for index in range(columns):
        widths.append(0.5 if index % 2 == 1 else (15.8 - 0.5 * (len(steps) - 1)) / len(steps))
    table = document.add_table(rows=1, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table, color="FFFFFF", size="0")
    for index, item in enumerate(steps):
        theme = SECTION_THEMES[index % len(SECTION_THEMES)]
        cell = table.cell(0, index * 2)
        cell.width = Cm(widths[index * 2])
        set_cell_shading(cell, theme["soft"])
        set_cell_margins(cell, top=120, bottom=120, start=120, end=120)
        cell.text = ""
        kicker = cell.paragraphs[0]
        kicker.paragraph_format.space_after = Pt(2)
        kicker_run = kicker.add_run(f"STEP {item.get('step', index + 1)}")
        set_run_font(kicker_run, size=7.3, bold=True, color=theme["accent"])
        title = cell.add_paragraph()
        title.paragraph_format.space_after = Pt(3)
        title_run = title.add_run(safe_text(item.get("label")))
        set_run_font(title_run, size=11.2, bold=True, color="0F172A")
        body = cell.add_paragraph()
        body.paragraph_format.space_after = Pt(2)
        body_run = body.add_run(safe_text(item.get("message")))
        set_run_font(body_run, size=8.3, color="334155")
        source = cell.add_paragraph()
        source.paragraph_format.space_after = Pt(0)
        source_run = source.add_run(format_source_pages(item.get("source_slides")))
        set_run_font(source_run, size=7.1, bold=True, color=theme["accent"])
        if index < len(steps) - 1:
            arrow = table.cell(0, index * 2 + 1)
            arrow.width = Cm(widths[index * 2 + 1])
            arrow.text = ""
            arrow.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            arrow_paragraph = arrow.paragraphs[0]
            arrow_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            arrow_run = arrow_paragraph.add_run("→")
            set_run_font(arrow_run, size=15, bold=True, color=theme["accent"])
    document.add_paragraph().paragraph_format.space_after = Pt(0)
    return True


def add_cover(document: Document, analysis: dict[str, Any]) -> None:
    meta = analysis["meta"]
    deck_type = {
        "review": "经营复盘",
        "strategy": "战略分析",
        "research": "研究简报",
        "training": "培训材料",
        "proposal": "方案建议",
        "report": "分析报告",
    }.get(meta.get("deck_type"), "演示文稿")
    kicker = document.add_paragraph()
    kicker.paragraph_format.space_after = Pt(5)
    kicker_run = kicker.add_run(f"{deck_type}  /  决策摘要")
    set_run_font(kicker_run, size=8.5, bold=True, color=BLUE)

    title = document.add_paragraph(style="Title")
    run = title.add_run(f"{safe_text(meta.get('title'))} 逻辑总结")
    set_run_font(run, size=24, bold=True, color="000000")

    details = document.add_paragraph()
    details.paragraph_format.space_after = Pt(12)
    run = details.add_run(
        f"来源：{safe_text(meta.get('source_file'))}  |  "
        f"页数：{meta.get('total_slides')}  |  "
        f"类型：{safe_text(meta.get('deck_type'))}"
    )
    set_run_font(run, size=8.5, color="64748B")

    purpose_parts: list[str] = []
    if safe_text(meta.get("audience")):
        purpose_parts.append(f"受众：{safe_text(meta.get('audience'))}")
    if safe_text(meta.get("purpose")):
        purpose_parts.append(f"目的：{safe_text(meta.get('purpose'))}")
    if purpose_parts:
        add_body_paragraph(
            document,
            "  |  ".join(purpose_parts),
            size=9.2,
            color=SLATE,
        )

    add_callout(document, "中心论点", meta.get("one_sentence_thesis", ""))


def add_summary(document: Document, analysis: dict[str, Any]) -> None:
    add_heading(document, "核心结论", 1)
    for item in analysis.get("executive_summary", []):
        add_bullet(document, item.get("text", ""), item.get("source_slides"), item.get("type"))


def add_logic_spine(document: Document, analysis: dict[str, Any]) -> None:
    steps = analysis.get("logic_spine", [])
    if not steps:
        return
    add_heading(document, "逻辑主线", 1)
    if add_logic_flow(document, steps):
        return
    rows = []
    for item in steps:
        rows.append(
            [
                str(item.get("step", "")),
                safe_text(item.get("label")),
                safe_text(item.get("message")),
                TYPE_LABELS.get(item.get("type"), ""),
                format_source_pages(item.get("source_slides")),
            ]
        )
    add_table(
        document,
        ["步骤", "阶段", "核心内容与衔接", "性质", "来源"],
        rows,
        [1.0, 2.4, 8.1, 1.3, 3.0],
        font_size=8.8,
        center_columns={0, 3},
    )


def add_sections(document: Document, analysis: dict[str, Any]) -> None:
    add_heading(document, "详细总结", 1)
    for section_index, section in enumerate(analysis.get("sections", []), start=1):
        number = section.get("number", section_index)
        add_heading(document, f"{number}. {safe_text(section.get('title'))}", 2)
        add_section_band(
            document,
            int(number),
            section.get("central_message", ""),
            section.get("source_slides"),
        )

        for subsection in section.get("subsections", []):
            add_heading(document, safe_text(subsection.get("title")), 3)
            summary_paragraph = add_body_paragraph(
                document,
                subsection.get("summary", ""),
                italic=True,
                size=9.7,
                color="334155",
            )
            add_source_run(summary_paragraph, subsection.get("source_slides"))
            for point in subsection.get("points", []):
                add_bullet(
                    document,
                    point.get("text", ""),
                    point.get("source_slides"),
                    point.get("type"),
                )

        evidence_rows = section.get("evidence", [])
        if evidence_rows:
            rows = [
                [
                    safe_text(row.get("label")),
                    safe_text(row.get("value")),
                    safe_text(row.get("meaning")),
                    format_source_pages(row.get("source_slides")),
                ]
                for row in evidence_rows
            ]
            add_table(
                document,
                ["指标/论点", "原始值或事实", "解释", "来源"],
                rows,
                [3.0, 4.3, 5.6, 2.9],
                font_size=8.6,
                center_columns={3},
            )


def add_facts(document: Document, analysis: dict[str, Any]) -> None:
    facts = analysis.get("critical_facts", [])
    if not facts:
        return
    add_heading(document, "关键事实与数据", 1)
    rows = [
        [
            safe_text(item.get("label")),
            safe_text(item.get("value")),
            safe_text(item.get("meaning")),
            TYPE_LABELS.get(item.get("type"), ""),
            format_source_pages(item.get("source_slides")),
        ]
        for item in facts
    ]
    add_table(
        document,
        ["项目", "原始值 / 事实", "含义", "性质", "来源"],
        rows,
        [3.0, 4.2, 5.1, 1.3, 2.4],
        font_size=8.5,
        center_columns={3, 4},
    )


def add_relationships(document: Document, analysis: dict[str, Any]) -> None:
    relationships = analysis.get("relationships", [])
    if not relationships:
        return
    add_heading(document, "关键关系与因果链", 1)
    rows = [
        [
            safe_text(item.get("from")),
            safe_text(item.get("relation")),
            safe_text(item.get("to")),
            safe_text(item.get("explanation")),
            TYPE_LABELS.get(item.get("type"), ""),
            format_source_pages(item.get("source_slides")),
        ]
        for item in relationships
    ]
    add_table(
        document,
        ["起点", "关系", "终点", "解释", "性质", "来源"],
        rows,
        [2.3, 1.7, 2.3, 5.4, 1.2, 2.8],
        font_size=8.3,
        center_columns={1, 4, 5},
    )


def add_risks(document: Document, analysis: dict[str, Any]) -> None:
    risks = analysis.get("risks_and_gaps", [])
    if not risks:
        return
    add_heading(document, "风险、缺口与待确认事项", 1)
    rows = [
        [
            safe_text(item.get("text")),
            safe_text(item.get("impact")),
            TYPE_LABELS.get(item.get("type"), ""),
            format_source_pages(item.get("source_slides")),
        ]
        for item in risks
    ]
    add_table(
        document,
        ["风险 / 缺口", "影响", "性质", "来源"],
        rows,
        [6.5, 5.6, 1.3, 2.7],
        font_size=8.6,
        center_columns={2, 3},
    )


def add_actions(document: Document, analysis: dict[str, Any]) -> None:
    actions = analysis.get("recommended_actions", [])
    if not actions:
        return
    add_heading(document, "建议行动", 1)
    priority_labels = {"high": "高", "medium": "中", "low": "低"}
    rows = [
        [
            safe_text(item.get("action")),
            safe_text(item.get("rationale")),
            priority_labels.get(item.get("priority"), safe_text(item.get("priority"))),
            format_source_pages(item.get("source_slides")),
        ]
        for item in actions
    ]
    add_table(
        document,
        ["行动", "依据", "优先级", "来源"],
        rows,
        [5.3, 7.0, 1.4, 2.4],
        font_size=8.6,
        center_columns={2, 3},
    )


def add_quality_note(document: Document, analysis: dict[str, Any]) -> None:
    quality = analysis.get("quality_check", {})
    add_heading(document, "分析质量说明", 1)
    add_labeled_paragraph(document, "方法与复核", quality.get("method", ""))
    assumptions = quality.get("assumptions", [])
    if assumptions:
        add_body_paragraph(document, "使用的推断性假设：", bold=True, size=9.5)
        for assumption in assumptions:
            add_bullet(document, assumption.get("text", ""), None, "inference")
    if quality.get("unreadable_slides"):
        add_body_paragraph(
            document,
            f"未能读取的幻灯片：{', '.join(str(x) for x in quality['unreadable_slides'])}",
            bold=True,
            color="B91C1C",
        )


def add_coverage_appendix(document: Document, analysis: dict[str, Any]) -> None:
    add_heading(document, "附录：逐页覆盖清单", 1)
    rows = [
        [
            str(item.get("slide")),
            ROLE_LABELS.get(item.get("role"), safe_text(item.get("role"))),
            STATUS_LABELS.get(
                item.get("content_status"), safe_text(item.get("content_status"))
            ),
            safe_text(item.get("handling")),
        ]
        for item in analysis.get("slide_coverage", [])
    ]
    add_table(
        document,
        ["页码", "作用", "内容状态", "提取与使用说明"],
        rows,
        [1.1, 1.9, 2.2, 10.8],
        font_size=8.2,
        center_columns={0, 1, 2},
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
        add_heading(document, "关键数据速览", 1)
        add_kpi_dashboard(document, analysis)
    add_summary(document, analysis)
    add_logic_spine(document, analysis)
    add_sections(document, analysis)
    add_facts(document, analysis)
    add_relationships(document, analysis)
    add_risks(document, analysis)
    add_actions(document, analysis)
    add_quality_note(document, analysis)

    document.add_page_break()
    add_coverage_appendix(document, analysis)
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
        for item in analysis.get("critical_facts", [])
        if safe_text(item.get("value"))
    ]
    missing_values = [value for value in critical_values if value not in word_text]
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
            for marker in ("关键数据速览", "逻辑主线", "SECTION 01")
        ),
        "critical_values_missing_from_docx": missing_values,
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
