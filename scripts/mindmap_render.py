"""把结构化思维导图数据渲染为 SVG、HTML、draw.io 和 Mermaid。"""

from __future__ import annotations

import html
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


ROOT_STYLE = {
    "base": "#0F172A",
    "fill": "#0F172A",
    "tint": "#F8FAFC",
    "text": "#FFFFFF",
    "note": "#CBD5E1",
    "accent": "#60A5FA",
    "panel": "#F8FAFC",
}

BRANCH_PALETTES = [
    {
        "base": "#2563EB",
        "fill": "#DBEAFE",
        "tint": "#EFF6FF",
        "text": "#0F172A",
        "note": "#475569",
        "accent": "#2563EB",
        "panel": "#F7FAFF",
    },
    {
        "base": "#0F766E",
        "fill": "#CCFBF1",
        "tint": "#F0FDFA",
        "text": "#0F172A",
        "note": "#475569",
        "accent": "#0F766E",
        "panel": "#F5FCFA",
    },
    {
        "base": "#B45309",
        "fill": "#FFEDD5",
        "tint": "#FFF7ED",
        "text": "#0F172A",
        "note": "#57534E",
        "accent": "#B45309",
        "panel": "#FFFBF5",
    },
    {
        "base": "#BE123C",
        "fill": "#FFE4E6",
        "tint": "#FFF1F2",
        "text": "#0F172A",
        "note": "#52525B",
        "accent": "#BE123C",
        "panel": "#FFF7F8",
    },
    {
        "base": "#6D28D9",
        "fill": "#EDE9FE",
        "tint": "#F5F3FF",
        "text": "#0F172A",
        "note": "#52525B",
        "accent": "#6D28D9",
        "panel": "#FAF8FF",
    },
]


def safe_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def format_source_pages(refs: Any) -> str:
    """将页码列表压缩为便于阅读的中文页码表达。"""
    if not isinstance(refs, list):
        return ""
    numbers = sorted(
        {ref for ref in refs if isinstance(ref, int) and not isinstance(ref, bool)}
    )
    if not numbers:
        return ""
    groups: list[list[int]] = []
    for number in numbers:
        if not groups or number != groups[-1][-1] + 1:
            groups.append([number])
        else:
            groups[-1].append(number)
    parts: list[str] = []
    for group in groups:
        if len(group) == 1:
            parts.append(str(group[0]))
        elif len(group) == 2:
            parts.append(f"{group[0]}、{group[1]}")
        else:
            parts.append(f"{group[0]}-{group[-1]}")
    return f"第{'、'.join(parts)}页"


def char_units(char: str) -> int:
    if char == "\t":
        return 4
    width_type = unicodedata.east_asian_width(char)
    return 2 if width_type in {"W", "F", "A"} else 1


def wrap_text(text: str, max_units: int) -> list[str]:
    text = safe_text(text)
    if not text:
        return []
    lines: list[str] = []
    current = ""
    units = 0
    for char in text:
        width = char_units(char)
        if units + width > max_units and current:
            lines.append(current.rstrip())
            current = char.lstrip()
            units = char_units(current[-1]) if current else 0
        else:
            current += char
            units += width
    if current.strip():
        lines.append(current.strip())
    return lines


def clipped_lines(text: str, max_units: int, max_lines: int) -> list[str]:
    lines = wrap_text(text, max_units)
    if len(lines) <= max_lines:
        return lines
    lines = lines[:max_lines]
    last = lines[-1]
    while last and sum(char_units(char) for char in last + "...") > max_units:
        last = last[:-1]
    lines[-1] = last.rstrip() + "..."
    return lines


@dataclass
class NodeBox:
    node_id: str
    data: dict[str, Any]
    depth: int
    branch_index: int | None
    side: str
    parent_id: str | None
    ancestor_ids: list[str]
    label_lines: list[str]
    note_lines: list[str]
    source_text: str
    width: float
    height: float
    children: list["NodeBox"] = field(default_factory=list)
    child_offsets: list[float] = field(default_factory=list)
    subtree_height: float = 0.0
    local_center: float = 0.0
    x: float = 0.0
    y: float = 0.0

    @property
    def center_y(self) -> float:
        return self.y + self.height / 2


def make_node(
    data: dict[str, Any],
    depth: int,
    counter: list[int],
    *,
    branch_index: int | None = None,
    side: str = "root",
    parent_id: str | None = None,
    ancestor_ids: list[str] | None = None,
) -> NodeBox:
    counter[0] += 1
    node_id = f"n{counter[0]}"
    if depth == 1:
        branch_index = counter[1]
        counter[1] += 1
    if branch_index is not None:
        branch_index %= len(BRANCH_PALETTES)

    label = safe_text(data.get("title") if depth == 0 else data.get("label"))
    note = safe_text(data.get("note")) if depth > 0 else ""
    source_text = format_source_pages(data.get("source_slides"))

    if depth == 0:
        label_lines = clipped_lines(label, 21, 3)
        width = 330.0
    elif depth == 1:
        label_lines = clipped_lines(label, 18, 2)
        width = 290.0
    else:
        label_lines = clipped_lines(label, 18, 3)
        width = 315.0
    note_lines = clipped_lines(note, 34, 2) if note else []

    label_line_height = 26 if depth == 0 else 23 if depth == 1 else 21
    content_height = 18 + len(label_lines) * label_line_height
    if note_lines:
        content_height += 5 + len(note_lines) * 17
    if source_text:
        content_height += 17
    content_height += 14
    height = max(78.0, min(202.0, content_height))

    node = NodeBox(
        node_id=node_id,
        data=data,
        depth=depth,
        branch_index=branch_index,
        side=side,
        parent_id=parent_id,
        ancestor_ids=list(ancestor_ids or []),
        label_lines=label_lines,
        note_lines=note_lines,
        source_text=source_text,
        width=width,
        height=height,
    )
    children = data.get("children", [])
    if isinstance(children, list):
        node.children = [
            make_node(
                child,
                depth + 1,
                counter,
                branch_index=branch_index,
                side=side,
                parent_id=node_id,
                ancestor_ids=node.ancestor_ids + [node_id],
            )
            for child in children
            if isinstance(child, dict)
        ]
    return node


def node_style(node: NodeBox) -> dict[str, str]:
    if node.depth == 0:
        return ROOT_STYLE
    palette = BRANCH_PALETTES[
        (node.branch_index if node.branch_index is not None else 0)
        % len(BRANCH_PALETTES)
    ]
    if node.depth == 1:
        return {
            **palette,
            "fill": palette["base"],
            "text": "#FFFFFF",
            "note": "#E2E8F0",
            "accent": "#FFFFFF",
        }
    return {
        **palette,
        "fill": palette["tint"],
        "text": palette["text"],
        "note": palette["note"],
        "accent": palette["base"],
    }


def compute_subtree(node: NodeBox, vertical_gap: float = 22.0) -> float:
    if not node.children:
        node.subtree_height = node.height
        node.local_center = node.height / 2
        return node.subtree_height

    child_heights = [compute_subtree(child, vertical_gap) for child in node.children]
    child_total = sum(child_heights) + vertical_gap * (len(child_heights) - 1)
    subtree_height = max(node.height, child_total)
    start = (subtree_height - child_total) / 2
    offset = start
    node.child_offsets = []
    for child, child_height in zip(node.children, child_heights):
        node.child_offsets.append(offset)
        offset += child_height + vertical_gap
    node.subtree_height = subtree_height
    node.local_center = subtree_height / 2
    return subtree_height


def leaf_count(node: NodeBox) -> int:
    if not node.children:
        return 1
    return sum(leaf_count(child) for child in node.children)


def assign_side(node: NodeBox, side: str) -> None:
    node.side = side
    for child in node.children:
        assign_side(child, side)


def place_subtree(
    node: NodeBox,
    x: float,
    subtree_top: float,
    horizontal_gap: float,
    direction: int,
) -> list[NodeBox]:
    node.x = x
    node.y = subtree_top + node.local_center - node.height / 2
    boxes = [node]
    for child, child_offset in zip(node.children, node.child_offsets):
        child_x = (
            x + node.width + horizontal_gap
            if direction > 0
            else x - horizontal_gap - child.width
        )
        boxes.extend(
            place_subtree(
                child,
                child_x,
                subtree_top + child_offset,
                horizontal_gap,
                direction,
            )
        )
    return boxes


def build_layout(analysis: dict[str, Any]) -> tuple[NodeBox, list[NodeBox], float, float]:
    mindmap = analysis.get("mindmap", {})
    root = make_node(mindmap, 0, [0, 0])
    horizontal_gap = 70.0
    vertical_gap = 20.0
    padding = 46.0

    sides: dict[str, list[NodeBox]] = {"right": [], "left": []}
    side_weights = {"right": 0, "left": 0}
    for branch in sorted(root.children, key=leaf_count, reverse=True):
        chosen = "right" if side_weights["right"] <= side_weights["left"] else "left"
        assign_side(branch, chosen)
        sides[chosen].append(branch)
        side_weights[chosen] += leaf_count(branch)

    for branch in root.children:
        compute_subtree(branch, vertical_gap)

    totals = {
        side: sum(branch.subtree_height for branch in branches)
        + vertical_gap * max(0, len(branches) - 1)
        for side, branches in sides.items()
    }
    max_span = max(root.height, totals["right"], totals["left"])
    root_center_y = padding + max_span / 2
    root.x = 0.0
    root.y = root_center_y - root.height / 2

    boxes = [root]
    for side, direction in (("right", 1), ("left", -1)):
        branches = sides[side]
        top = root_center_y - totals[side] / 2
        offset = 0.0
        for branch in branches:
            branch_x = (
                root.x + root.width + horizontal_gap
                if direction > 0
                else root.x - horizontal_gap - branch.width
            )
            boxes.extend(
                place_subtree(
                    branch,
                    branch_x,
                    top + offset,
                    horizontal_gap,
                    direction,
                )
            )
            offset += branch.subtree_height + vertical_gap

    min_x = min(box.x for box in boxes)
    shift_x = padding - min_x
    for box in boxes:
        box.x += shift_x
    max_x = max(box.x + box.width for box in boxes)
    max_y = max(box.y + box.height for box in boxes)
    return root, boxes, max_x + padding, max_y + padding


def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def svg_text(
    x: float,
    y: float,
    text: str,
    css: str,
    *,
    fill: str,
    weight: int,
) -> str:
    return (
        f'<text x="{x:.1f}" y="{y:.1f}" class="{css}" '
        f'fill="{fill}" font-weight="{weight}">{esc(text)}</text>'
    )


def branch_panels(boxes: list[NodeBox]) -> str:
    panels: list[str] = []
    for branch_index in sorted(
        {box.branch_index for box in boxes if box.depth == 1 and box.branch_index is not None}
    ):
        branch_boxes = [box for box in boxes if box.branch_index == branch_index]
        if not branch_boxes:
            continue
        palette = BRANCH_PALETTES[branch_index % len(BRANCH_PALETTES)]
        branch_root = next(
            box
            for box in branch_boxes
            if box.depth == 1 and box.branch_index == branch_index
        )
        x1 = min(box.x for box in branch_boxes) - 18
        y1 = min(box.y for box in branch_boxes) - 11
        x2 = max(box.x + box.width for box in branch_boxes) + 18
        y2 = max(box.y + box.height for box in branch_boxes) + 11
        panels.append(
            f'<rect class="branch-panel" x="{x1:.1f}" y="{y1:.1f}" '
            f'width="{x2 - x1:.1f}" height="{y2 - y1:.1f}" rx="10" '
            f'data-branch="{branch_index}" '
            f'data-ancestors="{esc(" ".join(branch_root.ancestor_ids + [branch_root.node_id]))}" '
            f'fill="{palette["panel"]}" stroke="{palette["fill"]}" stroke-width="1" />'
        )
    return "".join(panels)


def render_svg(root: NodeBox, boxes: list[NodeBox], width: float, height: float) -> str:
    edge_parts: list[str] = []
    for parent in boxes:
        for child in parent.children:
            palette = node_style(child)
            goes_left = child.x < parent.x
            x1 = parent.x if goes_left else parent.x + parent.width
            y1 = parent.center_y
            x2 = child.x + child.width if goes_left else child.x
            y2 = child.center_y
            control = max(38.0, abs(x2 - x1) * 0.48)
            control_offset = -control if goes_left else control
            edge_parts.append(
                f'<path class="edge branch-{child.branch_index}" '
                f'data-source="{parent.node_id}" data-target="{child.node_id}" '
                f'data-ancestors="{esc(" ".join(child.ancestor_ids))}" '
                f'd="M {x1:.1f} {y1:.1f} C {x1 + control_offset:.1f} {y1:.1f}, '
                f'{x2 - control_offset:.1f} {y2:.1f}, {x2:.1f} {y2:.1f}" '
                f'stroke="{palette["accent"]}" />'
            )

    node_parts: list[str] = []
    for box in boxes:
        style = node_style(box)
        tooltip = safe_text(box.data.get("label") or box.data.get("title"))
        note = safe_text(box.data.get("note"))
        if note:
            tooltip += f" - {note}"
        if box.source_text:
            tooltip += f" - {box.source_text}"
        shadow = ' filter="url(#soft-shadow)"' if box.depth <= 1 else ""
        node_parts.append(
            f'<g class="node depth-{box.depth}" data-node-id="{box.node_id}" '
            f'data-parent-id="{esc(box.parent_id or "")}" '
            f'data-ancestors="{esc(" ".join(box.ancestor_ids))}" '
            f'data-branch="{box.branch_index if box.branch_index is not None else "root"}" '
            f'data-side="{box.side}" '
            f'data-depth="{box.depth}" data-x="{box.x:.1f}" data-y="{box.y:.1f}" '
            f'data-width="{box.width:.1f}" data-height="{box.height:.1f}">'
            f"<title>{esc(tooltip)}</title>"
            f'<rect class="node-card" x="{box.x:.1f}" y="{box.y:.1f}" '
            f'width="{box.width:.1f}" height="{box.height:.1f}" rx="7" '
            f'fill="{style["fill"]}" stroke="{style["base"]}" stroke-width="1.4"{shadow} />'
        )
        if box.depth >= 2:
            node_parts.append(
                f'<rect class="accent-bar" x="{box.x + 1:.1f}" y="{box.y + 8:.1f}" '
                f'width="5" height="{box.height - 16:.1f}" rx="2.5" '
                f'fill="{style["accent"]}" />'
            )

        text_x = box.x + 17
        text_y = box.y + (25 if box.depth == 0 else 23)
        label_size = 20 if box.depth == 0 else 16 if box.depth == 1 else 14.5
        label_height = 26 if box.depth == 0 else 23 if box.depth == 1 else 21
        for index, line in enumerate(box.label_lines):
            node_parts.append(
                svg_text(
                    text_x,
                    text_y + index * label_height,
                    line,
                    "node-title",
                    fill=style["text"],
                    weight=700 if box.depth <= 1 else 600,
                ).replace(
                    'class="node-title"',
                    f'class="node-title" font-size="{label_size}"',
                )
            )
        text_y += len(box.label_lines) * label_height + 3
        for index, line in enumerate(box.note_lines):
            node_parts.append(
                svg_text(
                    text_x,
                    text_y + index * 17,
                    line,
                    "node-note",
                    fill=style["note"],
                    weight=400,
                )
            )
        if box.source_text:
            text_y += len(box.note_lines) * 17 + 4
            node_parts.append(
                svg_text(
                    text_x,
                    text_y + 11,
                    box.source_text,
                    "node-source",
                    fill="#BFDBFE" if box.depth == 1 else style["base"],
                    weight=600,
                )
            )

        if box.children:
            toggle_x = box.x - 2 if box.side == "left" else box.x + box.width + 2
            toggle_y = box.center_y
            node_parts.append(
                f'<g class="collapse-control" data-target="{box.node_id}" '
                f'data-branch="{box.branch_index if box.branch_index is not None else "root"}" '
                f'data-side="{box.side}" '
                f'data-ancestors="{esc(" ".join(box.ancestor_ids))}" '
                f'role="button" aria-label="折叠分支" tabindex="0" '
                f'style="--branch-color:{style["base"]}">'
                f'<circle cx="{toggle_x:.1f}" cy="{toggle_y:.1f}" r="10" />'
                f'<text x="{toggle_x:.1f}" y="{toggle_y + 0.5:.1f}" '
                f'text-anchor="middle" dominant-baseline="middle">−</text>'
                f"</g>"
            )
        node_parts.append("</g>")

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width:.0f}" '
        f'height="{height:.0f}" viewBox="0 0 {width:.0f} {height:.0f}" '
        'role="img" aria-label="PPT 思维导图">'
        "<defs>"
        '<filter id="soft-shadow" x="-20%" y="-20%" width="140%" height="140%">'
        '<feDropShadow dx="0" dy="2" stdDeviation="2.5" flood-color="#0F172A" flood-opacity="0.10" />'
        "</filter>"
        "<style>"
        '.node-title{font-family:"Microsoft YaHei","Segoe UI",sans-serif;}'
        '.node-note{font-family:"Microsoft YaHei","Segoe UI",sans-serif;font-size:11px;}'
        '.node-source{font-family:"Microsoft YaHei","Segoe UI",sans-serif;font-size:9.5px;letter-spacing:0;}'
        '.edge{fill:none;stroke-width:2;stroke-linecap:round;opacity:.76;}'
        '.branch-panel{opacity:.72;}'
        '.collapse-control{cursor:pointer;}'
        '.collapse-control circle{fill:#FFFFFF;stroke:var(--branch-color);stroke-width:1.4;}'
        '.collapse-control text{fill:var(--branch-color);font:700 15px "Segoe UI",sans-serif;user-select:none;}'
        '.collapse-control:hover circle{fill:var(--branch-color);}'
        '.collapse-control:hover text{fill:#FFFFFF;}'
        '.node,.edge,.collapse-control{transition:opacity .18s ease;}'
        '.is-muted{opacity:.12;}'
        '.is-hidden{display:none;}'
        "</style>"
        "</defs>"
        f'<rect class="canvas-background" width="{width:.0f}" height="{height:.0f}" fill="#FFFFFF" />'
        + branch_panels(boxes)
        + "".join(edge_parts)
        + "".join(node_parts)
        + "</svg>"
    )


def icon_svg(kind: str) -> str:
    common = (
        'viewBox="0 0 24 24" width="18" height="18" fill="none" '
        'stroke="currentColor" stroke-width="2" stroke-linecap="round" '
        'stroke-linejoin="round" aria-hidden="true"'
    )
    if kind == "zoom-in":
        return (
            f'<svg {common}><circle cx="10.5" cy="10.5" r="6.5" />'
            '<path d="M15.5 15.5 21 21M10.5 7.5v6M7.5 10.5h6" /></svg>'
        )
    if kind == "zoom-out":
        return (
            f'<svg {common}><circle cx="10.5" cy="10.5" r="6.5" />'
            '<path d="M15.5 15.5 21 21M7.5 10.5h6" /></svg>'
        )
    return (
        f'<svg {common}><path d="M8 3H3v5M16 3h5v5M8 21H3v-5M16 21h5v-5" />'
        '<path d="M3 8 8 3M21 8l-5-5M3 16l5 5M21 16l-5 5" /></svg>'
    )


def render_html(svg: str, analysis: dict[str, Any], width: float, height: float) -> str:
    title = safe_text(analysis.get("meta", {}).get("title")) or "PPT 思维导图"
    source = safe_text(analysis.get("meta", {}).get("source_file"))
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{esc(title)} - 思维导图</title>
  <style>
    :root {{ color-scheme: light; --ink:#0F172A; --muted:#64748B; --line:#D8E0EA; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; overflow:hidden; color:var(--ink); background:#EEF3F8;
      font-family:"Microsoft YaHei","Segoe UI",sans-serif; }}
    header {{ position:relative; z-index:3; height:64px; display:flex; align-items:center;
      gap:18px; padding:0 18px; background:rgba(255,255,255,.96);
      border-bottom:1px solid var(--line); }}
    .title {{ flex:1; min-width:0; }}
    .title strong {{ display:block; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;
      font-size:15px; font-weight:700; }}
    .title span {{ display:block; margin-top:3px; overflow:hidden; text-overflow:ellipsis;
      white-space:nowrap; color:var(--muted); font-size:11px; }}
    .tools {{ display:flex; align-items:center; gap:6px; }}
    button {{ width:36px; height:36px; display:grid; place-items:center; padding:0;
      border:1px solid #CBD5E1; border-radius:6px; background:#FFFFFF; color:#334155;
      font:650 11px/1 "Segoe UI",sans-serif; cursor:pointer; transition:border-color .15s,color .15s,background .15s; }}
    button.text {{ width:44px; }}
    button:hover {{ border-color:#2563EB; color:#2563EB; background:#EFF6FF; }}
    button:focus-visible {{ outline:2px solid #60A5FA; outline-offset:2px; }}
    #viewport {{ position:absolute; inset:64px 0 0; overflow:hidden; cursor:grab;
      touch-action:none; background-color:#F5F8FC;
      background-image:radial-gradient(#CBD5E1 0.65px, transparent 0.65px);
      background-size:18px 18px; }}
    #viewport.dragging {{ cursor:grabbing; }}
    #stage {{ width:{width:.0f}px; height:{height:.0f}px; transform-origin:0 0;
      will-change:transform; }}
    #stage svg {{ display:block; border:1px solid #DDE5EE; border-radius:8px;
      box-shadow:0 14px 38px rgba(15,23,42,.11); background:#FFFFFF; }}
    .collapse-control:focus {{ outline:none; }}
    @media (max-width:680px) {{
      header {{ height:56px; gap:8px; padding:0 10px; }}
      #viewport {{ inset:56px 0 0; }}
      .title span {{ display:none; }}
      .title strong {{ font-size:13px; }}
      button {{ width:32px; height:32px; }}
      button.text {{ width:40px; }}
      .tools {{ gap:4px; }}
    }}
    @media print {{
      header {{ display:none; }}
      body {{ overflow:visible; background:#FFFFFF; }}
      #viewport {{ position:static; overflow:visible; background:#FFFFFF; }}
      #stage {{ transform:none !important; }}
      #stage svg {{ border:0; box-shadow:none; }}
    }}
  </style>
</head>
<body>
  <header>
    <div class="title">
      <strong>{esc(title)}</strong>
      <span>{esc(source)}</span>
    </div>
    <div class="tools" aria-label="思维导图控件">
      <button id="zoom-out" type="button" title="缩小" aria-label="缩小">{icon_svg("zoom-out")}</button>
      <button id="fit" type="button" title="显示全部" aria-label="显示全部">{icon_svg("fit")}</button>
      <button id="actual" class="text" type="button" title="实际大小" aria-label="实际大小">100%</button>
      <button id="zoom-in" type="button" title="放大" aria-label="放大">{icon_svg("zoom-in")}</button>
    </div>
  </header>
  <main id="viewport" aria-label="交互式思维导图">
    <div id="stage">{svg}</div>
  </main>
  <script>
    (() => {{
      const viewport = document.getElementById('viewport');
      const stage = document.getElementById('stage');
      const svg = stage.querySelector('svg');
      const rootNode = svg.querySelector('.node[data-depth="0"]');
      let svgWidth = {width:.0f};
      let svgHeight = {height:.0f};
      const collapsed = new Set();
      const horizontalGap = 70;
      const verticalGap = 20;
      const padding = 46;
      let scale = 1, tx = 0, ty = 0, fitScale = 1;
      let dragging = false, startX = 0, startY = 0, startTx = 0, startTy = 0;
      const nodeModels = new Map();
      const nodeElements = Array.from(svg.querySelectorAll('.node'));
      const edgeElements = Array.from(svg.querySelectorAll('.edge'));
      const panelElements = Array.from(svg.querySelectorAll('.branch-panel'));
      const background = svg.querySelector('.canvas-background');

      nodeElements.forEach(element => {{
        nodeModels.set(element.dataset.nodeId, {{
          id: element.dataset.nodeId,
          element,
          parentId: element.dataset.parentId || null,
          depth: Number(element.dataset.depth),
          branch: element.dataset.branch,
          side: element.dataset.side || 'root',
          width: Number(element.dataset.width),
          height: Number(element.dataset.height),
          originX: Number(element.dataset.x),
          originY: Number(element.dataset.y),
          children: [],
          localCenter: 0,
          childOffsets: [],
          finalX: 0,
          finalY: 0
        }});
      }});
      nodeModels.forEach(model => {{
        if (model.parentId && nodeModels.has(model.parentId)) {{
          nodeModels.get(model.parentId).children.push(model);
        }}
      }});
      const rootModel = nodeModels.get(rootNode.dataset.nodeId);

      function apply() {{
        stage.style.transform = `translate(${{tx}}px, ${{ty}}px) scale(${{scale}})`;
      }}

      function rootBox() {{
        return {{
          x: Number(rootNode.dataset.layoutX || rootNode.dataset.x || 0),
          y: Number(rootNode.dataset.layoutY || rootNode.dataset.y || 0),
          w: Number(rootNode.dataset.width || 330),
          h: Number(rootNode.dataset.height || 100)
        }};
      }}

      function buildLayout() {{
        function compute(model) {{
          const children = collapsed.has(model.id) ? [] : model.children;
          const childInfo = children.map(compute);
          if (!childInfo.length) {{
            model.subtreeHeight = model.height;
            model.localCenter = model.height / 2;
            model.childOffsets = [];
            return model;
          }}
          const childTotal = childInfo.reduce((sum, child) => sum + child.subtreeHeight, 0)
            + verticalGap * (childInfo.length - 1);
          const subtreeHeight = Math.max(model.height, childTotal);
          let offset = (subtreeHeight - childTotal) / 2;
          model.childOffsets = [];
          childInfo.forEach(child => {{
            model.childOffsets.push(offset);
            offset += child.subtreeHeight + verticalGap;
          }});
          model.subtreeHeight = subtreeHeight;
          model.localCenter = subtreeHeight / 2;
          return model;
        }}

        function place(model, x, subtreeTop, side) {{
          model.finalX = x;
          model.finalY = subtreeTop + model.localCenter - model.height / 2;
          const children = collapsed.has(model.id) ? [] : model.children;
          children.forEach((child, index) => {{
            const childX = side === 'left'
              ? x - horizontalGap - child.width
              : x + model.width + horizontalGap;
            place(child, childX, subtreeTop + model.childOffsets[index], side);
          }});
        }}

        const visibleBranches = collapsed.has(rootModel.id) ? [] : rootModel.children;
        visibleBranches.forEach(compute);
        const bySide = {{
          right: visibleBranches.filter(model => model.side === 'right'),
          left: visibleBranches.filter(model => model.side === 'left')
        }};
        const totals = {{}};
        Object.keys(bySide).forEach(side => {{
          totals[side] = bySide[side].reduce((sum, model) => sum + model.subtreeHeight, 0)
            + verticalGap * Math.max(0, bySide[side].length - 1);
        }});
        const maxSpan = Math.max(rootModel.height, totals.right, totals.left);
        const rootCenterY = padding + maxSpan / 2;
        rootModel.finalX = 0;
        rootModel.finalY = rootCenterY - rootModel.height / 2;

        Object.keys(bySide).forEach(side => {{
          const direction = side === 'left' ? -1 : 1;
          let offset = 0;
          const top = rootCenterY - totals[side] / 2;
          bySide[side].forEach(branch => {{
            const branchX = direction < 0
              ? rootModel.finalX - horizontalGap - branch.width
              : rootModel.finalX + rootModel.width + horizontalGap;
            place(branch, branchX, top + offset, side);
            offset += branch.subtreeHeight + verticalGap;
          }});
        }});

        const visibleModels = Array.from(nodeModels.values()).filter(
          model => !model.element.classList.contains('is-hidden')
        );
        const minX = Math.min(...visibleModels.map(model => model.finalX));
        const shiftX = padding - minX;
        visibleModels.forEach(model => {{ model.finalX += shiftX; }});

        let maxX = 0;
        let maxY = 0;
        nodeModels.forEach(model => {{
          if (!model.element.classList.contains('is-hidden')) {{
            maxX = Math.max(maxX, model.finalX + model.width);
            maxY = Math.max(maxY, model.finalY + model.height);
          }}
          model.element.setAttribute(
            'transform',
            `translate(${{model.finalX - model.originX}} ${{model.finalY - model.originY}})`
          );
        }});
        rootNode.dataset.layoutX = String(rootModel.finalX);
        rootNode.dataset.layoutY = String(rootModel.finalY);

        edgeElements.forEach(edge => {{
          const source = nodeModels.get(edge.dataset.source);
          const target = nodeModels.get(edge.dataset.target);
          if (!source || !target) return;
          const goesLeft = target.finalX < source.finalX;
          const x1 = goesLeft ? source.finalX : source.finalX + source.width;
          const y1 = source.finalY + source.height / 2;
          const x2 = goesLeft ? target.finalX + target.width : target.finalX;
          const y2 = target.finalY + target.height / 2;
          const control = Math.max(38, Math.abs(x2 - x1) * 0.48);
          const controlOffset = goesLeft ? -control : control;
          edge.setAttribute(
            'd',
            `M ${{x1}} ${{y1}} C ${{x1 + controlOffset}} ${{y1}}, ${{x2 - controlOffset}} ${{y2}}, ${{x2}} ${{y2}}`
          );
        }});

        panelElements.forEach(panel => {{
          const branchModels = Array.from(nodeModels.values()).filter(
            model => model.branch === panel.dataset.branch
              && !model.element.classList.contains('is-hidden')
          );
          if (!branchModels.length) return;
          const x1 = Math.min(...branchModels.map(model => model.finalX)) - 18;
          const y1 = Math.min(...branchModels.map(model => model.finalY)) - 11;
          const x2 = Math.max(...branchModels.map(model => model.finalX + model.width)) + 18;
          const y2 = Math.max(...branchModels.map(model => model.finalY + model.height)) + 11;
          panel.setAttribute('x', String(x1));
          panel.setAttribute('y', String(y1));
          panel.setAttribute('width', String(x2 - x1));
          panel.setAttribute('height', String(y2 - y1));
          maxX = Math.max(maxX, x2);
          maxY = Math.max(maxY, y2);
        }});

        svgWidth = Math.ceil(maxX + padding);
        svgHeight = Math.ceil(maxY + padding);
        stage.style.width = `${{svgWidth}}px`;
        stage.style.height = `${{svgHeight}}px`;
        svg.setAttribute('width', String(svgWidth));
        svg.setAttribute('height', String(svgHeight));
        svg.setAttribute('viewBox', `0 0 ${{svgWidth}} ${{svgHeight}}`);
        if (background) {{
          background.setAttribute('width', String(svgWidth));
          background.setAttribute('height', String(svgHeight));
        }}
      }}

      function fitAll() {{
        const availableW = Math.max(260, viewport.clientWidth - 36);
        const availableH = Math.max(200, viewport.clientHeight - 36);
        fitScale = Math.min(1, availableW / svgWidth, availableH / svgHeight);
        scale = fitScale;
        tx = (viewport.clientWidth - svgWidth * scale) / 2;
        ty = (viewport.clientHeight - svgHeight * scale) / 2;
        apply();
      }}

      function readableStart() {{
        const availableW = Math.max(260, viewport.clientWidth - 36);
        const availableH = Math.max(200, viewport.clientHeight - 36);
        fitScale = Math.min(1, availableW / svgWidth, availableH / svgHeight);
        const narrow = viewport.clientWidth < 600;
        scale = Math.min(1, Math.max(narrow ? 0.50 : 0.58, fitScale));
        tx = (viewport.clientWidth - svgWidth * scale) / 2;
        ty = (viewport.clientHeight - svgHeight * scale) / 2;
        apply();
      }}

      function actualSize() {{
        scale = 1;
        tx = (viewport.clientWidth - svgWidth) / 2;
        ty = (viewport.clientHeight - svgHeight) / 2;
        apply();
      }}

      function zoomAt(factor, clientX, clientY) {{
        const rect = viewport.getBoundingClientRect();
        const px = clientX - rect.left;
        const py = clientY - rect.top;
        const next = Math.min(2.8, Math.max(0.18, scale * factor));
        const ratio = next / scale;
        tx = px - (px - tx) * ratio;
        ty = py - (py - ty) * ratio;
        scale = next;
        apply();
      }}

      function applyCollapse() {{
        const hiddenByAncestor = element => {{
          const ancestors = (element.dataset.ancestors || '').split(' ').filter(Boolean);
          return ancestors.some(id => collapsed.has(id));
        }};
        svg.querySelectorAll('.node,.edge,.collapse-control,.branch-panel').forEach(element => {{
          element.classList.toggle('is-hidden', hiddenByAncestor(element));
        }});
        svg.querySelectorAll('.collapse-control').forEach(control => {{
          const isCollapsed = collapsed.has(control.dataset.target);
          const label = control.querySelector('text');
          if (label) label.textContent = isCollapsed ? '+' : '−';
          control.setAttribute('aria-label', isCollapsed ? '展开分支' : '折叠分支');
        }});
        buildLayout();
      }}

      function clearFocus() {{
        svg.querySelectorAll('.is-muted').forEach(element => element.classList.remove('is-muted'));
      }}

      function installFocus() {{
        svg.querySelectorAll('.node').forEach(node => {{
          node.addEventListener('mouseenter', () => {{
            const branch = node.dataset.branch;
            if (branch === 'root') return;
            svg.querySelectorAll('.node,.edge,.collapse-control').forEach(element => {{
              element.classList.toggle('is-muted', element.dataset.branch !== branch);
            }});
          }});
          node.addEventListener('mouseleave', clearFocus);
        }});
      }}

      viewport.addEventListener('wheel', event => {{
        event.preventDefault();
        zoomAt(event.deltaY < 0 ? 1.12 : 0.89, event.clientX, event.clientY);
      }}, {{ passive:false }});

      viewport.addEventListener('pointerdown', event => {{
        if (event.target.closest('.collapse-control')) return;
        dragging = true;
        startX = event.clientX;
        startY = event.clientY;
        startTx = tx;
        startTy = ty;
        viewport.classList.add('dragging');
        viewport.setPointerCapture(event.pointerId);
      }});

      viewport.addEventListener('pointermove', event => {{
        if (!dragging) return;
        tx = startTx + event.clientX - startX;
        ty = startTy + event.clientY - startY;
        apply();
      }});

      function stopDrag(event) {{
        if (!dragging) return;
        dragging = false;
        viewport.classList.remove('dragging');
        if (event.pointerId !== undefined && viewport.hasPointerCapture(event.pointerId)) {{
          viewport.releasePointerCapture(event.pointerId);
        }}
      }}

      viewport.addEventListener('pointerup', stopDrag);
      viewport.addEventListener('pointercancel', stopDrag);
      function toggleCollapse(control) {{
        const wasFit = Math.abs(scale - fitScale) < 0.02;
        const before = rootBox();
        const target = control.dataset.target;
        if (collapsed.has(target)) collapsed.delete(target);
        else collapsed.add(target);
        applyCollapse();
        if (wasFit) {{
          fitAll();
        }} else {{
          const after = rootBox();
          tx += (before.x - after.x) * scale;
          ty += (before.y - after.y) * scale;
          apply();
        }}
      }}

      viewport.addEventListener('click', event => {{
        const control = event.target.closest('.collapse-control');
        if (!control) return;
        toggleCollapse(control);
        event.stopPropagation();
      }});

      document.getElementById('zoom-in').addEventListener('click', () => {{
        const rect = viewport.getBoundingClientRect();
        zoomAt(1.18, rect.left + rect.width / 2, rect.top + rect.height / 2);
      }});
      document.getElementById('zoom-out').addEventListener('click', () => {{
        const rect = viewport.getBoundingClientRect();
        zoomAt(0.84, rect.left + rect.width / 2, rect.top + rect.height / 2);
      }});
      document.getElementById('fit').addEventListener('click', fitAll);
      document.getElementById('actual').addEventListener('click', actualSize);
      window.addEventListener('keydown', event => {{
        const control = event.target.closest?.('.collapse-control');
        if (control && (event.key === 'Enter' || event.key === ' ')) {{
          event.preventDefault();
          toggleCollapse(control);
        }} else if (event.key === '+' || event.key === '=') {{
          const rect = viewport.getBoundingClientRect();
          zoomAt(1.15, rect.left + rect.width / 2, rect.top + rect.height / 2);
        }} else if (event.key === '-') {{
          const rect = viewport.getBoundingClientRect();
          zoomAt(0.87, rect.left + rect.width / 2, rect.top + rect.height / 2);
        }} else if (event.key === '0') {{
          fitAll();
        }} else if (event.key === '1') {{
          actualSize();
        }}
      }});
      window.addEventListener('resize', readableStart);
      installFocus();
      applyCollapse();
      requestAnimationFrame(readableStart);
      window.__mindmapReady = true;
    }})();
  </script>
</body>
</html>
"""


def drawio_label(node: NodeBox) -> str:
    label = safe_text(node.data.get("label") or node.data.get("title"))
    parts = [
        f'<font style="font-size:{16 if node.depth == 0 else 14}px"><b>{esc(label)}</b></font>'
    ]
    if node.note_lines:
        note = safe_text(node.data.get("note"))
        parts.append(
            f'<font color="#475569" style="font-size:11px">{esc(note)}</font>'
        )
    if node.source_text:
        color = "#DBEAFE" if node.depth == 1 else node_style(node)["base"]
        parts.append(
            f'<font color="{color}" style="font-size:10px">{esc(node.source_text)}</font>'
        )
    return "<br>".join(parts)


def render_drawio(root: NodeBox, boxes: list[NodeBox], title: str) -> str:
    cells: list[str] = [
        '<mxCell id="0" />',
        '<mxCell id="1" parent="0" />',
    ]
    for box in boxes:
        style = node_style(box)
        alignment = "center" if box.depth == 0 else "left"
        vertical_alignment = "middle" if box.depth == 0 else "top"
        style_text = (
            "rounded=1;whiteSpace=wrap;html=1;shadow=0;"
            "fontFamily=Microsoft YaHei;"
            f"fontSize={16 if box.depth == 0 else 13};"
            f"align={alignment};verticalAlign={vertical_alignment};spacing=8;"
            f"fillColor={style['fill']};strokeColor={style['base']};strokeWidth=1.5;"
            f"fontColor={style['text']};"
        )
        cells.append(
            f'<mxCell id="{box.node_id}" value="{esc(drawio_label(box))}" '
            f'style="{esc(style_text)}" vertex="1" parent="1">'
            f'<mxGeometry x="{box.x:.1f}" y="{box.y:.1f}" '
            f'width="{box.width:.1f}" height="{box.height:.1f}" as="geometry" />'
            "</mxCell>"
        )
    edge_index = 0
    for parent in boxes:
        for child in parent.children:
            edge_index += 1
            color = node_style(child)["accent"]
            cells.append(
                f'<mxCell id="e{edge_index}" '
                f'style="edgeStyle=orthogonalEdgeStyle;rounded=1;html=1;'
                f'endArrow=none;strokeColor={color};strokeWidth=1.6;opacity=80;" '
                'edge="1" parent="1" '
                f'source="{parent.node_id}" target="{child.node_id}">'
                '<mxGeometry relative="1" as="geometry" />'
                "</mxCell>"
            )
    width = max(box.x + box.width for box in boxes) + 58
    height = max(box.y + box.height for box in boxes) + 58
    return (
        '<mxfile host="app.diagrams.net" agent="ppt-summary-mindmap" version="24.7.17">'
        f'<diagram id="ppt-mindmap" name="{esc(title)}">'
        f'<mxGraphModel dx="1400" dy="900" grid="0" gridSize="10" guides="1" '
        'tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" '
        f'pageWidth="{width:.0f}" pageHeight="{height:.0f}" math="0" shadow="0">'
        "<root>"
        + "".join(cells)
        + "</root></mxGraphModel></diagram></mxfile>"
    )


def sanitize_mermaid(value: str) -> str:
    value = safe_text(value)
    replacements = {
        '"': "'",
        "[": "［",
        "]": "］",
        "{": "｛",
        "}": "｝",
        "<": "‹",
        ">": "›",
        "|": "｜",
    }
    for old, new in replacements.items():
        value = value.replace(old, new)
    return value


def render_mermaid(analysis: dict[str, Any]) -> str:
    mindmap = analysis.get("mindmap", {})
    root_text = sanitize_mermaid(safe_text(mindmap.get("title")) or "PPT")
    lines = [
        f"<!-- 来源：{sanitize_mermaid(safe_text(analysis.get('meta', {}).get('source_file')))} -->",
        "```mermaid",
        "mindmap",
        f"  root(({root_text}))",
    ]
    counter = 0

    def visit(node: dict[str, Any], level: int) -> None:
        nonlocal counter
        counter += 1
        label = sanitize_mermaid(safe_text(node.get("label")) or "(未命名)")
        sources = format_source_pages(node.get("source_slides"))
        if sources:
            label += f"（{sources}）"
        indent = "  " * level
        lines.append(f'{indent}n{counter}["{label}"]')
        children = node.get("children", [])
        if isinstance(children, list):
            for child in children:
                if isinstance(child, dict):
                    visit(child, level + 1)

    children = mindmap.get("children", [])
    if isinstance(children, list):
        for child in children:
            if isinstance(child, dict):
                visit(child, 2)
    lines.extend(["```", ""])
    return "\n".join(lines)


def render_mindmap_outputs(
    analysis: dict[str, Any],
    out_dir: Path,
    basename: str,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    root, boxes, width, height = build_layout(analysis)
    svg = render_svg(root, boxes, width, height)
    html_text = render_html(svg, analysis, width, height)
    drawio = render_drawio(root, boxes, safe_text(analysis.get("meta", {}).get("title")))
    mermaid = render_mermaid(analysis)

    svg_path = out_dir / f"{basename}_思维导图.svg"
    html_path = out_dir / f"{basename}_思维导图.html"
    drawio_path = out_dir / f"{basename}_思维导图.drawio"
    markdown_path = out_dir / f"{basename}_思维导图.md"
    svg_path.write_text(svg, encoding="utf-8")
    html_path.write_text(html_text, encoding="utf-8")
    drawio_path.write_text(drawio, encoding="utf-8")
    markdown_path.write_text(mermaid, encoding="utf-8")

    ET.fromstring(svg)
    drawio_root = ET.fromstring(drawio)
    svg_node_count = len(re.findall(r'<g class="node ', svg))
    drawio_cell_count = len(drawio_root.findall(".//mxCell"))
    return {
        "files": {
            "svg": str(svg_path.resolve()),
            "html": str(html_path.resolve()),
            "drawio": str(drawio_path.resolve()),
            "mermaid": str(markdown_path.resolve()),
        },
        "stats": {
            "nodes": len(boxes),
            "svg_node_count": svg_node_count,
            "drawio_cells": drawio_cell_count,
            "width": math.ceil(width),
            "height": math.ceil(height),
        },
    }
