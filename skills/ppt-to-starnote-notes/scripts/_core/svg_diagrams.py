#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Declarative Inline SVG Auxiliary Diagram Engine for StarNote (v4.6 / course ppt v5).

Replaces pixel-guessed Matplotlib text cards with crisp, infinite-zoom inline <svg>
featuring East-Asian-Width CJK text wrapping (zero overflow), forest-green academic
palette, unique per-diagram marker IDs, and anti-redundancy lint checks.

Supported declarative diagram types (`spec["kind"]` or `spec["type"]`):
- `flow`: horizontal or vertical flowchart with numbered steps, arrows & edge labels
- `architecture`: layered stack (e.g. OSI/TCP-IP, C/S vs B/S, Tomcat/OS layers)
- `timeline`: chronological milestones / lifecycle / state evolution
- `card_grid`: 2- or 3-column structural topology cards
- `compare_table`: vector comparison matrix (lint-warned: prefer native HTML `tables` for prose)
"""

from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

VALID_DIAGRAM_TYPES = ("flow", "architecture", "timeline", "card_grid", "compare_table")

FONT_STACK = "'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'Segoe UI', sans-serif"

PALETTE: Dict[str, Dict[str, str]] = {
    "green":  {"stroke": "#14532D", "fill": "#ECFDF5", "head": "#14532D", "badge": "#DCFCE7", "badge_ink": "#166534"},
    "teal":   {"stroke": "#0F766E", "fill": "#F0FDFA", "head": "#0F766E", "badge": "#CCFBF1", "badge_ink": "#115E59"},
    "amber":  {"stroke": "#B45309", "fill": "#FFFBEB", "head": "#B45309", "badge": "#FEF3C7", "badge_ink": "#92400E"},
    "blue":   {"stroke": "#1D4ED8", "fill": "#EFF6FF", "head": "#1E40AF", "badge": "#DBEAFE", "badge_ink": "#1E40AF"},
    "red":    {"stroke": "#B91C1C", "fill": "#FEF2F2", "head": "#991B1B", "badge": "#FEE2E2", "badge_ink": "#991B1B"},
    "slate":  {"stroke": "#475569", "fill": "#F8FAFC", "head": "#1E293B", "badge": "#E2E8F0", "badge_ink": "#334155"},
}
DEFAULT_CYCLE = ("green", "teal", "amber", "blue", "slate", "red")


def _char_visual_width(ch: str) -> float:
    eaw = unicodedata.east_asian_width(ch)
    if eaw in ("W", "F"):
        return 1.02
    if ch.isupper():
        return 0.66
    if ch.isdigit() or ch.islower():
        return 0.56
    if ch.isspace():
        return 0.34
    return 0.48


def measure_text_px(text: str, font_size: float) -> float:
    return sum(_char_visual_width(c) for c in text) * font_size


def wrap_cjk_text(text: Any, max_width_px: float, font_size: float) -> List[str]:
    """Wrap CJK + Latin mixed text strictly within `max_width_px` using East-Asian-Width metrics."""
    raw = str(text if text is not None else "").replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return []
    budget = max(font_size * 2.0, float(max_width_px))
    out_lines: List[str] = []
    for para in raw.split("\n"):
        if not para.strip():
            continue
        cur = ""
        cur_w = 0.0
        for ch in para:
            cw = _char_visual_width(ch) * font_size
            if cur and cur_w + cw > budget:
                out_lines.append(cur.rstrip())
                cur = "" if ch.isspace() else ch
                cur_w = 0.0 if ch.isspace() else cw
            else:
                cur += ch
                cur_w += cw
        if cur.strip():
            out_lines.append(cur.rstrip())
    return out_lines or [""]


def _svg_text_lines(
    lines: Sequence[str],
    x: float,
    y_first_baseline: float,
    line_height: float,
    font_size: float,
    fill: str = "#1E293B",
    weight: str = "400",
    anchor: str = "start",
) -> str:
    if not lines:
        return ""
    tspans = []
    for idx, ln in enumerate(lines):
        dy = "0" if idx == 0 else f"{line_height:.1f}"
        tspans.append(f'<tspan x="{x:.1f}" dy="{dy}">{xml_escape(ln)}</tspan>')
    return (
        f'<text x="{x:.1f}" y="{y_first_baseline:.1f}" fill="{fill}" '
        f'font-size="{font_size:.1f}" font-weight="{weight}" text-anchor="{anchor}" '
        f'font-family="{FONT_STACK}">{"".join(tspans)}</text>'
    )


def _spec_uid(spec: Dict[str, Any]) -> str:
    raw = json.dumps(spec, ensure_ascii=False, sort_keys=True)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:8]


def _get_kind(spec: Dict[str, Any]) -> str:
    return str(spec.get("kind") or spec.get("type") or "").strip().lower()


def validate_diagram_spec(spec: Any) -> List[str]:
    """Return list of structural validation errors for a declarative SVG diagram spec."""
    if not isinstance(spec, dict):
        return ["svg_spec 必须为 dict"]
    kind = _get_kind(spec)
    if kind not in VALID_DIAGRAM_TYPES:
        return [f"svg_spec.kind 必须为 {VALID_DIAGRAM_TYPES} 之一，当前: {kind!r}"]
    errs: List[str] = []
    if kind == "card_grid":
        cards = spec.get("cards")
        if not isinstance(cards, list) or not cards:
            errs.append("svg_spec(card_grid) 缺少非空列表 'cards'")
    elif kind == "flow":
        nodes = spec.get("nodes") or spec.get("steps")
        if not isinstance(nodes, list) or not nodes:
            errs.append("svg_spec(flow) 缺少非空列表 'nodes' 或 'steps'")
    elif kind == "compare_table":
        headers = spec.get("headers")
        rows = spec.get("rows")
        if not isinstance(headers, list) or not headers:
            errs.append("svg_spec(compare_table) 缺少非空列表 'headers'")
        if not isinstance(rows, list) or not rows:
            errs.append("svg_spec(compare_table) 缺少非空列表 'rows'")
    elif kind == "architecture":
        layers = spec.get("layers")
        if not isinstance(layers, list) or not layers:
            errs.append("svg_spec(architecture) 缺少非空列表 'layers'")
    elif kind == "timeline":
        events = spec.get("events") or spec.get("milestones")
        if not isinstance(events, list) or not events:
            errs.append("svg_spec(timeline) 缺少非空列表 'events'")
    return errs


def lint_diagram_spec(spec: Any) -> List[str]:
    """
    Anti-Redundancy Diagram Guardrail:
    Warn when an auxiliary SVG diagram tries to restate prose paragraphs or comparison
    tables instead of depicting structure, flow, or causal logic with short node labels.
    """
    if not isinstance(spec, dict):
        return []
    warns: List[str] = []
    kind = _get_kind(spec)
    total_chars = 0
    if kind == "compare_table":
        warns.append(
            "svg_spec 使用了 compare_table：文字/优缺点对比请直接用正文原生 `tables`，"
            "仅在表达空间拓扑/时序流向/分层架构时才画辅助图（优先 flow/architecture/timeline）"
        )
    elif kind == "card_grid":
        cards = spec.get("cards") or []
        if len(cards) > 4:
            warns.append(f"svg_spec(card_grid) 卡片过多（{len(cards)} 张 > 4），疑似大段复述正文，建议精简或改用 tables")
        for idx, c in enumerate(cards):
            if isinstance(c, dict):
                title = str(c.get("title") or "").strip()
                desc = str(c.get("desc") or c.get("body") or "").strip()
                items = c.get("items") or c.get("points") or []
                total_chars += len(title) + len(desc)
                if len(title) > 26:
                    warns.append(f"svg_spec.cards[{idx}].title 过长（{len(title)}字 > 26），节点标题请保持简短")
                if len(desc) > 55:
                    warns.append(f"svg_spec.cards[{idx}].desc 过长（{len(desc)}字），节点只放简短角色/动作标签，禁塞正文段落")
                if isinstance(items, list):
                    total_chars += sum(len(str(x)) for x in items)
                    if len(items) > 4 or any(len(str(x)) > 45 for x in items):
                        warns.append(f"svg_spec.cards[{idx}].items 过长/过多，疑似复述正文要点，建议瘦身为短标签")
    elif kind in ("flow", "timeline"):
        seq = spec.get("nodes") or spec.get("steps") or spec.get("events") or spec.get("milestones") or []
        for idx, nd in enumerate(seq):
            if isinstance(nd, dict):
                lbl = str(nd.get("label") or nd.get("title") or "").strip()
                desc = str(nd.get("desc") or nd.get("detail") or "").strip()
                total_chars += len(lbl) + len(desc)
                if len(lbl) > 26:
                    warns.append(f"svg_spec.{kind}[{idx}].label 过长（{len(lbl)}字 > 26），请瘦身为短角色/步骤名")
                if len(desc) > 55:
                    warns.append(f"svg_spec.{kind}[{idx}].desc 过长（{len(desc)}字），节点只放简短动作/协议标签")
    elif kind == "architecture":
        layers = spec.get("layers") or []
        for idx, ly in enumerate(layers):
            if isinstance(ly, dict):
                name = str(ly.get("name") or ly.get("title") or "").strip()
                desc = str(ly.get("desc") or "").strip()
                comps = ly.get("components") or ly.get("items") or []
                total_chars += len(name) + len(desc) + (sum(len(str(x)) for x in comps) if isinstance(comps, list) else len(str(comps)))
                if len(desc) > 60:
                    warns.append(f"svg_spec.layers[{idx}].desc 过长（{len(desc)}字），建议用简短 components 标签替代段落")
    if total_chars > 320:
        warns.append(f"svg_spec 节点总字数偏胖（{total_chars} 字 > 320），疑似把正文塞进辅助图，请精简为短标签")
    return warns


def _wrap_svg(width: float, height: float, body: str, title: str = "", defs: str = "") -> str:
    t_el = f"<title>{xml_escape(title)}</title>" if title else ""
    d_el = f"<defs>{defs}</defs>" if defs else ""
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.0f} {height:.0f}" '
        f'width="100%" role="img" class="sn-svg-diagram" '
        f'style="max-width:{width:.0f}px;height:auto;display:block;margin:0 auto;">'
        f"{t_el}{d_el}"
        f'<rect x="0.5" y="0.5" width="{width - 1:.1f}" height="{height - 1:.1f}" rx="10" fill="#FFFFFF" stroke="#D1FAE5" stroke-width="1"/>'
        f"{body}</svg>"
    )


def _render_header(title: str, subtitle: str, width: float, pad: float) -> Tuple[str, float]:
    y = pad
    parts: List[str] = []
    if title:
        t_lines = wrap_cjk_text(title, width - 2 * pad, 16.0)
        parts.append(_svg_text_lines(t_lines, width / 2.0, y + 16.0, 22.0, 16.0, "#14532D", "700", "middle"))
        y += len(t_lines) * 22.0 + 4.0
    if subtitle:
        s_lines = wrap_cjk_text(subtitle, width - 2 * pad, 11.5)
        parts.append(_svg_text_lines(s_lines, width / 2.0, y + 12.0, 16.5, 11.5, "#64748B", "400", "middle"))
        y += len(s_lines) * 16.5 + 8.0
    if title or subtitle:
        parts.append(f'<line x1="{pad:.1f}" y1="{y:.1f}" x2="{width - pad:.1f}" y2="{y:.1f}" stroke="#E2E8F0" stroke-width="1"/>')
        y += 14.0
    return "".join(parts), y


def _render_card_grid(spec: Dict[str, Any]) -> str:
    width = float(spec.get("width", 760))
    pad = 18.0
    gap = 14.0
    cards = spec.get("cards") or []
    cols = int(spec.get("columns") or (3 if len(cards) >= 3 and len(cards) != 4 else min(2, max(1, len(cards)))))
    cols = max(1, min(4, cols))
    card_w = (width - 2 * pad - (cols - 1) * gap) / cols

    body_parts: List[str] = []
    hdr_svg, y_cur = _render_header(str(spec.get("title", "")), str(spec.get("subtitle", "")), width, pad)
    body_parts.append(hdr_svg)

    rows = [cards[i : i + cols] for i in range(0, len(cards), cols)]
    for r_idx, row in enumerate(rows):
        row_layouts = []
        max_h = 84.0
        for c_idx, card in enumerate(row):
            if not isinstance(card, dict):
                card = {"title": str(card)}
            color_key = str(card.get("color") or DEFAULT_CYCLE[(r_idx * cols + c_idx) % len(DEFAULT_CYCLE)]).lower()
            pal = PALETTE.get(color_key, PALETTE["green"])
            c_title = str(card.get("title", "")).strip()
            c_badge = str(card.get("badge", "")).strip()
            raw_items = card.get("items") or card.get("points") or []
            if isinstance(raw_items, str):
                raw_items = [raw_items]
            desc = str(card.get("desc") or card.get("body") or "").strip()

            inner_w = card_w - 24.0
            title_lines = wrap_cjk_text(c_title, inner_w - (58.0 if c_badge else 0.0), 13.5)
            head_h = max(32.0, len(title_lines) * 18.5 + 14.0)

            content_lines: List[Tuple[str, List[str]]] = []
            body_h = 12.0
            if desc:
                dl = wrap_cjk_text(desc, inner_w, 12.0)
                content_lines.append(("desc", dl))
                body_h += len(dl) * 17.5 + 6.0
            for it in raw_items:
                il = wrap_cjk_text(f"• {str(it).strip()}", inner_w, 11.5)
                content_lines.append(("item", il))
                body_h += len(il) * 17.0 + 4.0
            total_h = head_h + body_h + 8.0
            max_h = max(max_h, total_h)
            row_layouts.append((pal, title_lines, head_h, c_badge, content_lines))

        for c_idx, (pal, title_lines, head_h, c_badge, content_lines) in enumerate(row_layouts):
            x = pad + c_idx * (card_w + gap)
            body_parts.append(
                f'<rect x="{x:.1f}" y="{y_cur:.1f}" width="{card_w:.1f}" height="{max_h:.1f}" '
                f'rx="8" fill="{pal["fill"]}" stroke="{pal["stroke"]}" stroke-width="1.3"/>'
            )
            body_parts.append(
                f'<path d="M {x:.1f} {y_cur + head_h:.1f} L {x:.1f} {y_cur + 8:.1f} '
                f'Q {x:.1f} {y_cur:.1f} {x + 8:.1f} {y_cur:.1f} '
                f'L {x + card_w - 8:.1f} {y_cur:.1f} '
                f'Q {x + card_w:.1f} {y_cur:.1f} {x + card_w:.1f} {y_cur + 8:.1f} '
                f'L {x + card_w:.1f} {y_cur + head_h:.1f} Z" fill="{pal["head"]}"/>'
            )
            body_parts.append(
                _svg_text_lines(title_lines, x + 12.0, y_cur + 21.0, 18.5, 13.5, "#FFFFFF", "700", "start")
            )
            if c_badge:
                bw = min(card_w * 0.42, measure_text_px(c_badge, 10.0) + 14.0)
                bx = x + card_w - bw - 8.0
                by = y_cur + 6.0
                body_parts.append(
                    f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="19" rx="9.5" fill="{pal["badge"]}"/>'
                    f'<text x="{bx + bw / 2:.1f}" y="{by + 13.2:.1f}" fill="{pal["badge_ink"]}" font-size="10" '
                    f'font-weight="700" text-anchor="middle" font-family="{FONT_STACK}">{xml_escape(c_badge)}</text>'
                )
            cy = y_cur + head_h + 19.0
            for kind_c, lines in content_lines:
                fs = 12.0 if kind_c == "desc" else 11.5
                lh = 17.5 if kind_c == "desc" else 17.0
                body_parts.append(_svg_text_lines(lines, x + 12.0, cy, lh, fs, "#1E293B", "400", "start"))
                cy += len(lines) * lh + (6.0 if kind_c == "desc" else 4.0)

        y_cur += max_h + gap

    height = y_cur + pad - gap
    return _wrap_svg(width, max(120.0, height), "".join(body_parts), title=str(spec.get("title", "")))


def _render_flow(spec: Dict[str, Any], uid_salt: str = "") -> str:
    uid = _spec_uid(spec) + (f"-{uid_salt}" if uid_salt else "")
    marker_id = f"sn-arr-{uid}"
    width = float(spec.get("width", 760))
    pad = 18.0
    nodes = spec.get("nodes") or spec.get("steps") or []
    direction = str(spec.get("direction") or ("horizontal" if len(nodes) <= 4 else "vertical")).strip().lower()

    defs = (
        f'<marker id="{marker_id}" viewBox="0 0 10 10" refX="8.5" refY="5" '
        f'markerWidth="7" markerHeight="7" orient="auto-start-reverse">'
        f'<path d="M 0 1.2 L 9 5 L 0 8.8 z" fill="#14532D"/></marker>'
    )
    body_parts: List[str] = []
    hdr_svg, y_cur = _render_header(str(spec.get("title", "")), str(spec.get("subtitle", "")), width, pad)
    body_parts.append(hdr_svg)

    if direction == "horizontal" and len(nodes) > 0:
        arrow_gap = 34.0
        n = len(nodes)
        box_w = (width - 2 * pad - (n - 1) * arrow_gap) / n
        inner_w = box_w - 20.0
        layouts = []
        max_h = 74.0
        for idx, nd in enumerate(nodes):
            if not isinstance(nd, dict):
                nd = {"label": str(nd)}
            lbl = str(nd.get("label") or nd.get("title") or f"步骤 {idx + 1}").strip()
            desc = str(nd.get("desc") or nd.get("detail") or "").strip()
            edge = str(nd.get("edge_label") or nd.get("arrow") or "").strip()
            ck = str(nd.get("color") or DEFAULT_CYCLE[idx % len(DEFAULT_CYCLE)]).lower()
            pal = PALETTE.get(ck, PALETTE["green"])
            l_lines = wrap_cjk_text(lbl, inner_w, 12.5)
            d_lines = wrap_cjk_text(desc, inner_w, 11.0) if desc else []
            h = 26.0 + len(l_lines) * 17.5 + (len(d_lines) * 15.5 + 8.0 if d_lines else 0.0) + 12.0
            max_h = max(max_h, h)
            layouts.append((pal, l_lines, d_lines, edge))

        for idx, (pal, l_lines, d_lines, edge) in enumerate(layouts):
            x = pad + idx * (box_w + arrow_gap)
            body_parts.append(
                f'<rect x="{x:.1f}" y="{y_cur:.1f}" width="{box_w:.1f}" height="{max_h:.1f}" '
                f'rx="8" fill="{pal["fill"]}" stroke="{pal["stroke"]}" stroke-width="1.5"/>'
            )
            body_parts.append(
                f'<circle cx="{x + 16:.1f}" cy="{y_cur + 16:.1f}" r="10" fill="{pal["head"]}"/>'
                f'<text x="{x + 16:.1f}" y="{y_cur + 19.8:.1f}" fill="#FFFFFF" font-size="10.5" '
                f'font-weight="700" text-anchor="middle" font-family="{FONT_STACK}">{idx + 1}</text>'
            )
            ty = y_cur + 38.0
            body_parts.append(_svg_text_lines(l_lines, x + box_w / 2.0, ty, 17.5, 12.5, pal["head"], "700", "middle"))
            if d_lines:
                dy = ty + len(l_lines) * 17.5 + 4.0
                body_parts.append(_svg_text_lines(d_lines, x + box_w / 2.0, dy, 15.5, 11.0, "#334155", "400", "middle"))
            if idx + 1 < n:
                x1 = x + box_w + 3.0
                x2 = x + box_w + arrow_gap - 4.0
                ym = y_cur + max_h / 2.0
                body_parts.append(
                    f'<line x1="{x1:.1f}" y1="{ym:.1f}" x2="{x2:.1f}" y2="{ym:.1f}" '
                    f'stroke="#14532D" stroke-width="1.8" marker-end="url(#{marker_id})"/>'
                )
                if edge:
                    body_parts.append(
                        f'<text x="{(x1 + x2) / 2:.1f}" y="{ym - 7:.1f}" fill="#475569" font-size="10" '
                        f'text-anchor="middle" font-family="{FONT_STACK}">{xml_escape(edge)}</text>'
                    )
        y_cur += max_h + pad
    else:
        box_w = width - 2 * pad - 48.0
        bx = pad + 24.0
        inner_w = box_w - 54.0
        for idx, nd in enumerate(nodes):
            if not isinstance(nd, dict):
                nd = {"label": str(nd)}
            lbl = str(nd.get("label") or nd.get("title") or f"步骤 {idx + 1}").strip()
            desc = str(nd.get("desc") or nd.get("detail") or "").strip()
            edge = str(nd.get("edge_label") or nd.get("arrow") or "").strip()
            ck = str(nd.get("color") or DEFAULT_CYCLE[idx % len(DEFAULT_CYCLE)]).lower()
            pal = PALETTE.get(ck, PALETTE["green"])
            l_lines = wrap_cjk_text(lbl, inner_w, 13.0)
            d_lines = wrap_cjk_text(desc, inner_w, 11.5) if desc else []
            h = max(48.0, 14.0 + len(l_lines) * 18.0 + (len(d_lines) * 16.5 + 4.0 if d_lines else 0.0) + 10.0)
            body_parts.append(
                f'<rect x="{bx:.1f}" y="{y_cur:.1f}" width="{box_w:.1f}" height="{h:.1f}" '
                f'rx="8" fill="{pal["fill"]}" stroke="{pal["stroke"]}" stroke-width="1.4"/>'
                f'<circle cx="{bx + 22:.1f}" cy="{y_cur + h / 2:.1f}" r="12" fill="{pal["head"]}"/>'
                f'<text x="{bx + 22:.1f}" y="{y_cur + h / 2 + 4:.1f}" fill="#FFFFFF" font-size="11.5" '
                f'font-weight="700" text-anchor="middle" font-family="{FONT_STACK}">{idx + 1}</text>'
            )
            body_parts.append(_svg_text_lines(l_lines, bx + 44.0, y_cur + 23.0, 18.0, 13.0, pal["head"], "700", "start"))
            if d_lines:
                dy = y_cur + 23.0 + len(l_lines) * 18.0 + 2.0
                body_parts.append(_svg_text_lines(d_lines, bx + 44.0, dy, 16.5, 11.5, "#334155", "400", "start"))
            y_cur += h
            if idx + 1 < len(nodes):
                xm = bx + box_w / 2.0
                body_parts.append(
                    f'<line x1="{xm:.1f}" y1="{y_cur + 2:.1f}" x2="{xm:.1f}" y2="{y_cur + 24:.1f}" '
                    f'stroke="#14532D" stroke-width="1.8" marker-end="url(#{marker_id})"/>'
                )
                if edge:
                    body_parts.append(
                        f'<text x="{xm + 10:.1f}" y="{y_cur + 17:.1f}" fill="#475569" font-size="10.5" '
                        f'text-anchor="start" font-family="{FONT_STACK}">{xml_escape(edge)}</text>'
                    )
                y_cur += 28.0
        y_cur += pad

    return _wrap_svg(width, max(120.0, y_cur), "".join(body_parts), title=str(spec.get("title", "")), defs=defs)


def _render_compare_table(spec: Dict[str, Any]) -> str:
    width = float(spec.get("width", 760))
    pad = 18.0
    headers = [str(h) for h in (spec.get("headers") or [])]
    rows = [[str(c) for c in r] for r in (spec.get("rows") or []) if isinstance(r, list)]
    n_cols = max(1, len(headers))
    tbl_w = width - 2 * pad
    if n_cols >= 3:
        first_w = tbl_w * 0.22
        other_w = (tbl_w - first_w) / (n_cols - 1)
        col_ws = [first_w] + [other_w] * (n_cols - 1)
    else:
        col_ws = [tbl_w / n_cols] * n_cols

    body_parts: List[str] = []
    hdr_svg, y_cur = _render_header(str(spec.get("title", "")), str(spec.get("subtitle", "")), width, pad)
    body_parts.append(hdr_svg)

    h_wrapped = [wrap_cjk_text(h, col_ws[i] - 16.0, 12.0) for i, h in enumerate(headers)]
    hdr_h = max(34.0, max((len(lines) for lines in h_wrapped), default=1) * 17.5 + 14.0)
    body_parts.append(
        f'<rect x="{pad:.1f}" y="{y_cur:.1f}" width="{tbl_w:.1f}" height="{hdr_h:.1f}" rx="6" fill="#14532D"/>'
    )
    cx = pad
    for i, lines in enumerate(h_wrapped):
        body_parts.append(_svg_text_lines(lines, cx + 10.0, y_cur + 21.0, 17.5, 12.0, "#FFFFFF", "700", "start"))
        if i > 0:
            body_parts.append(
                f'<line x1="{cx:.1f}" y1="{y_cur:.1f}" x2="{cx:.1f}" y2="{y_cur + hdr_h:.1f}" stroke="#166534" stroke-width="1"/>'
            )
        cx += col_ws[i]
    y_cur += hdr_h

    hl_col = spec.get("highlight_col")
    for r_idx, row in enumerate(rows):
        padded = row + [""] * max(0, n_cols - len(row))
        c_wrapped = [wrap_cjk_text(padded[i], col_ws[i] - 16.0, 11.5) for i in range(n_cols)]
        row_h = max(30.0, max((len(lines) for lines in c_wrapped), default=1) * 17.0 + 14.0)
        bg = "#F8FAFC" if r_idx % 2 == 1 else "#FFFFFF"
        body_parts.append(
            f'<rect x="{pad:.1f}" y="{y_cur:.1f}" width="{tbl_w:.1f}" height="{row_h:.1f}" fill="{bg}" stroke="#E2E8F0" stroke-width="1"/>'
        )
        cx = pad
        for i, lines in enumerate(c_wrapped):
            if hl_col is not None and i == hl_col:
                body_parts.append(
                    f'<rect x="{cx + 0.5:.1f}" y="{y_cur + 0.5:.1f}" width="{col_ws[i] - 1:.1f}" height="{row_h - 1:.1f}" fill="#ECFDF5"/>'
                )
            weight = "700" if i == 0 else "400"
            ink = "#14532D" if i == 0 else "#1E293B"
            body_parts.append(_svg_text_lines(lines, cx + 10.0, y_cur + 20.0, 17.0, 11.5, ink, weight, "start"))
            if i > 0:
                body_parts.append(
                    f'<line x1="{cx:.1f}" y1="{y_cur:.1f}" x2="{cx:.1f}" y2="{y_cur + row_h:.1f}" stroke="#E2E8F0" stroke-width="1"/>'
                )
            cx += col_ws[i]
        y_cur += row_h

    return _wrap_svg(width, y_cur + pad, "".join(body_parts), title=str(spec.get("title", "")))


def _render_architecture(spec: Dict[str, Any]) -> str:
    width = float(spec.get("width", 760))
    pad = 18.0
    layers = spec.get("layers") or []
    side_note = str(spec.get("side_note", "")).strip()
    stack_w = width - 2 * pad - (110.0 if side_note else 0.0)
    sx = pad + (110.0 if side_note else 0.0)

    body_parts: List[str] = []
    hdr_svg, y_cur = _render_header(str(spec.get("title", "")), str(spec.get("subtitle", "")), width, pad)
    body_parts.append(hdr_svg)
    y_start = y_cur

    for idx, layer in enumerate(layers):
        if not isinstance(layer, dict):
            layer = {"name": str(layer)}
        name = str(layer.get("name") or layer.get("title") or f"Layer {idx + 1}").strip()
        items = layer.get("components") or layer.get("items") or []
        if isinstance(items, str):
            items = [items]
        desc = str(layer.get("desc") or "").strip()
        ck = str(layer.get("color") or DEFAULT_CYCLE[idx % len(DEFAULT_CYCLE)]).lower()
        pal = PALETTE.get(ck, PALETTE["green"])

        name_w = 148.0
        right_w = stack_w - name_w - 24.0
        n_lines = wrap_cjk_text(name, name_w - 18.0, 12.5)
        if items:
            chip_h = 24.0
            chip_rows: List[List[Tuple[str, float]]] = [[]]
            cur_rw = 0.0
            for it in items:
                txt = str(it).strip()
                cw = min(right_w, measure_text_px(txt, 11.0) + 18.0)
                if chip_rows[-1] and cur_rw + cw + 8.0 > right_w:
                    chip_rows.append([])
                    cur_rw = 0.0
                chip_rows[-1].append((txt, cw))
                cur_rw += cw + 8.0
            right_h = len(chip_rows) * (chip_h + 6.0) + 14.0
        else:
            chip_rows = []
            d_lines = wrap_cjk_text(desc, right_w, 11.5)
            right_h = max(38.0, len(d_lines) * 16.5 + 16.0)
        layer_h = max(46.0, len(n_lines) * 17.5 + 18.0, right_h)

        body_parts.append(
            f'<rect x="{sx:.1f}" y="{y_cur:.1f}" width="{stack_w:.1f}" height="{layer_h:.1f}" '
            f'rx="7" fill="{pal["fill"]}" stroke="{pal["stroke"]}" stroke-width="1.3"/>'
            f'<rect x="{sx:.1f}" y="{y_cur:.1f}" width="{name_w:.1f}" height="{layer_h:.1f}" '
            f'rx="7" fill="{pal["head"]}"/>'
        )
        n_y = y_cur + (layer_h - len(n_lines) * 17.5) / 2.0 + 13.5
        body_parts.append(_svg_text_lines(n_lines, sx + name_w / 2.0, n_y, 17.5, 12.5, "#FFFFFF", "700", "middle"))

        if chip_rows:
            cy = y_cur + 10.0
            for crow in chip_rows:
                cx = sx + name_w + 12.0
                for txt, cw in crow:
                    body_parts.append(
                        f'<rect x="{cx:.1f}" y="{cy:.1f}" width="{cw:.1f}" height="24" rx="5" '
                        f'fill="#FFFFFF" stroke="{pal["stroke"]}" stroke-width="1"/>'
                        f'<text x="{cx + cw / 2:.1f}" y="{cy + 15.8:.1f}" fill="#1E293B" font-size="11" '
                        f'text-anchor="middle" font-family="{FONT_STACK}">{xml_escape(txt)}</text>'
                    )
                    cx += cw + 8.0
                cy += 30.0
        elif desc:
            d_lines = wrap_cjk_text(desc, right_w, 11.5)
            dy = y_cur + (layer_h - len(d_lines) * 16.5) / 2.0 + 13.0
            body_parts.append(_svg_text_lines(d_lines, sx + name_w + 14.0, dy, 16.5, 11.5, "#1E293B", "400", "start"))

        y_cur += layer_h + 9.0

    if side_note:
        y_end = y_cur - 9.0
        sn_lines = wrap_cjk_text(side_note, 86.0, 11.5)
        body_parts.append(
            f'<rect x="{pad:.1f}" y="{y_start:.1f}" width="96" height="{max(40.0, y_end - y_start):.1f}" '
            f'rx="7" fill="#F1F5F9" stroke="#CBD5E1" stroke-width="1.2"/>'
        )
        sy = y_start + max(40.0, y_end - y_start) / 2.0 - (len(sn_lines) * 16.5) / 2.0 + 13.0
        body_parts.append(_svg_text_lines(sn_lines, pad + 48.0, sy, 16.5, 11.5, "#334155", "700", "middle"))

    return _wrap_svg(width, y_cur + pad - 9.0, "".join(body_parts), title=str(spec.get("title", "")))


def _render_timeline(spec: Dict[str, Any]) -> str:
    width = float(spec.get("width", 760))
    pad = 18.0
    events = spec.get("events") or spec.get("milestones") or []

    body_parts: List[str] = []
    hdr_svg, y_cur = _render_header(str(spec.get("title", "")), str(spec.get("subtitle", "")), width, pad)
    body_parts.append(hdr_svg)

    axis_x = pad + 116.0
    card_x = axis_x + 26.0
    card_w = width - card_x - pad
    inner_w = card_w - 24.0

    node_centers: List[Tuple[float, Dict[str, str]]] = []
    for idx, ev in enumerate(events):
        if not isinstance(ev, dict):
            ev = {"title": str(ev)}
        time_lbl = str(ev.get("time") or ev.get("phase") or ev.get("year") or f"阶段 {idx + 1}").strip()
        title = str(ev.get("title") or ev.get("label") or "").strip()
        desc = str(ev.get("desc") or ev.get("detail") or "").strip()
        ck = str(ev.get("color") or DEFAULT_CYCLE[idx % len(DEFAULT_CYCLE)]).lower()
        pal = PALETTE.get(ck, PALETTE["green"])

        t_lines = wrap_cjk_text(title, inner_w, 12.8)
        d_lines = wrap_cjk_text(desc, inner_w, 11.5) if desc else []
        card_h = max(46.0, 14.0 + len(t_lines) * 18.0 + (len(d_lines) * 16.5 + 4.0 if d_lines else 0.0) + 10.0)
        cy = y_cur + card_h / 2.0
        node_centers.append((cy, pal))

        tl_lines = wrap_cjk_text(time_lbl, 94.0, 11.5)
        body_parts.append(
            _svg_text_lines(tl_lines, axis_x - 16.0, cy - (len(tl_lines) - 1) * 8.0 + 4.0, 16.0, 11.5, pal["head"], "700", "end")
        )
        body_parts.append(
            f'<line x1="{axis_x + 7:.1f}" y1="{cy:.1f}" x2="{card_x:.1f}" y2="{cy:.1f}" stroke="{pal["stroke"]}" stroke-width="1.5"/>'
        )
        body_parts.append(
            f'<rect x="{card_x:.1f}" y="{y_cur:.1f}" width="{card_w:.1f}" height="{card_h:.1f}" '
            f'rx="7" fill="{pal["fill"]}" stroke="{pal["stroke"]}" stroke-width="1.2"/>'
        )
        body_parts.append(_svg_text_lines(t_lines, card_x + 12.0, y_cur + 22.0, 18.0, 12.8, pal["head"], "700", "start"))
        if d_lines:
            dy = y_cur + 22.0 + len(t_lines) * 18.0 + 2.0
            body_parts.append(_svg_text_lines(d_lines, card_x + 12.0, dy, 16.5, 11.5, "#334155", "400", "start"))
        y_cur += card_h + 12.0

    if len(node_centers) >= 2:
        body_parts.append(
            f'<line x1="{axis_x:.1f}" y1="{node_centers[0][0]:.1f}" x2="{axis_x:.1f}" y2="{node_centers[-1][0]:.1f}" '
            f'stroke="#CBD5E1" stroke-width="3" stroke-linecap="round"/>'
        )
    for cy, pal in node_centers:
        body_parts.append(
            f'<circle cx="{axis_x:.1f}" cy="{cy:.1f}" r="7" fill="#FFFFFF" stroke="{pal["head"]}" stroke-width="3"/>'
        )

    return _wrap_svg(width, y_cur + pad - 12.0, "".join(body_parts), title=str(spec.get("title", "")))


def render_svg_diagram(spec: Dict[str, Any], uid_salt: str = "") -> str:
    """Render a declarative diagram spec into validated, zero-overflow inline SVG."""
    errs = validate_diagram_spec(spec)
    if errs:
        raise ValueError("Invalid svg_spec: " + "; ".join(errs))
    kind = _get_kind(spec)
    if kind == "card_grid":
        svg = _render_card_grid(spec)
    elif kind == "flow":
        svg = _render_flow(spec, uid_salt=uid_salt)
    elif kind == "compare_table":
        svg = _render_compare_table(spec)
    elif kind == "architecture":
        svg = _render_architecture(spec)
    elif kind == "timeline":
        svg = _render_timeline(spec)
    else:
        raise ValueError(f"Unsupported diagram kind: {kind!r}")
    ET.fromstring(svg.encode("utf-8"))
    return svg


def _find_browser() -> Optional[Path]:
    for cand in (
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    ):
        if cand.exists():
            return cand
    for name in ("msedge", "chrome", "google-chrome", "chromium"):
        hit = shutil.which(name)
        if hit:
            return Path(hit)
    return None


def render_svg_to_png(svg_str: str, out_png: Path, scale: int = 2) -> Path:
    """Optionally rasterize an SVG string to high-DPI PNG via headless Edge/Chrome."""
    browser = _find_browser()
    if browser is None:
        raise RuntimeError("未找到 Edge/Chrome，无法将 SVG 导出为 PNG。")
    root = ET.fromstring(svg_str.encode("utf-8"))
    vb = root.attrib.get("viewBox", "0 0 760 400").split()
    w = int(round(float(vb[2]))) if len(vb) == 4 else 760
    h = int(round(float(vb[3]))) if len(vb) == 4 else 400
    out_png = Path(out_png).resolve()
    out_png.parent.mkdir(parents=True, exist_ok=True)
    html_doc = (
        "<!doctype html><html><head><meta charset='utf-8'>"
        "<style>html,body{margin:0;padding:0;background:#fff;overflow:hidden;}</style></head>"
        f"<body>{svg_str}</body></html>"
    )
    with tempfile.TemporaryDirectory() as td:
        tmp_html = Path(td) / "diag.html"
        tmp_html.write_text(html_doc, encoding="utf-8")
        cmd = [
            str(browser),
            "--headless=new",
            "--disable-gpu",
            f"--window-size={w},{h}",
            f"--force-device-scale-factor={max(1, int(scale))}",
            f"--screenshot={out_png}",
            tmp_html.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if res.returncode != 0 or not out_png.exists():
            raise RuntimeError(f"SVG->PNG 导出失败: {res.stderr[:300]}")
    return out_png


def export_diagram_file(spec: Dict[str, Any], out_path: Path, fmt: str = "svg", scale: int = 2) -> Path:
    svg = render_svg_diagram(spec)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if fmt.lower() == "png":
        return render_svg_to_png(svg, out_path, scale=scale)
    out_path.write_text(svg, encoding="utf-8")
    return out_path
