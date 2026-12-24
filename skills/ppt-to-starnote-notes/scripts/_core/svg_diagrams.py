#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Declarative inline SVG diagram engine for course ppt v6 (CJK-safe, XML-safe, anti-redundancy lint)."""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

from .pdf_outline import find_headless_browser as _find_browser

VALID_DIAGRAM_TYPES = ("flow", "architecture", "timeline", "card_grid", "compare_table")
FONT_STACK = "'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'Segoe UI', sans-serif"
PALETTE: Dict[str, Dict[str, str]] = {
    "blue":       {"stroke": "#2563EB", "fill": "#EFF6FF", "head": "#1D4ED8", "badge": "#DBEAFE", "badge_ink": "#1E3A8A"},
    "indigo":     {"stroke": "#4338CA", "fill": "#EEF2FF", "head": "#3730A3", "badge": "#E0E7FF", "badge_ink": "#312E81"},
    "cyan":       {"stroke": "#0284C7", "fill": "#F0F9FF", "head": "#0369A1", "badge": "#E0F2FE", "badge_ink": "#0C4A6E"},
    "teal":       {"stroke": "#0E7490", "fill": "#ECFEFF", "head": "#0E7490", "badge": "#CFFAFE", "badge_ink": "#155E75"},
    "purple":     {"stroke": "#7C3AED", "fill": "#F5F3FF", "head": "#6D28D9", "badge": "#EDE9FE", "badge_ink": "#4C1D95"},
    "violet":     {"stroke": "#7E22CE", "fill": "#FAF5FF", "head": "#6B21A8", "badge": "#F3E8FF", "badge_ink": "#581C87"},
    "plum":       {"stroke": "#A21CAF", "fill": "#FDF4FF", "head": "#86198F", "badge": "#FAE8FF", "badge_ink": "#701A75"},
    "amber":      {"stroke": "#B45309", "fill": "#FFFBEB", "head": "#B45309", "badge": "#FEF3C7", "badge_ink": "#78350F"},
    "terracotta": {"stroke": "#C2410C", "fill": "#FFF7ED", "head": "#9A3412", "badge": "#FFEDD5", "badge_ink": "#7C2D12"},
    "rose":       {"stroke": "#BE123C", "fill": "#FFF1F2", "head": "#BE123C", "badge": "#FFE4E6", "badge_ink": "#881337"},
    "coral":      {"stroke": "#D94848", "fill": "#FFF5F3", "head": "#B42318", "badge": "#FEE4E2", "badge_ink": "#7A271A"},
    "red":        {"stroke": "#B91C1C", "fill": "#FEF2F2", "head": "#991B1B", "badge": "#FEE2E2", "badge_ink": "#7F1D1D"},
    "green":      {"stroke": "#15803D", "fill": "#F0FDF4", "head": "#166534", "badge": "#DCFCE7", "badge_ink": "#14532D"},
    "emerald":    {"stroke": "#047857", "fill": "#ECFDF5", "head": "#065F46", "badge": "#D1FAE5", "badge_ink": "#064E3B"},
    "slate":      {"stroke": "#475569", "fill": "#F8FAFC", "head": "#1E293B", "badge": "#E2E8F0", "badge_ink": "#334155"},
    "gray":       {"stroke": "#64748B", "fill": "#F9FAFB", "head": "#374151", "badge": "#E5E7EB", "badge_ink": "#1F2937"},
}
DEFAULT_CYCLE = ("blue", "teal", "purple", "amber", "rose", "indigo")
_RE_XML_CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_RE_NON_ID = re.compile(r"[^A-Za-z0-9_-]+")


def _x(text: Any) -> str:
    return xml_escape(_RE_XML_CTRL.sub("", str(text if text is not None else "")))


def _char_visual_width(ch: str) -> float:
    return 1.02 if unicodedata.east_asian_width(ch) in ("W", "F") else (0.66 if ch.isupper() else (0.56 if ch.isalnum() else (0.34 if ch.isspace() else 0.48)))


def measure_text_px(text: str, font_size: float) -> float:
    return sum(_char_visual_width(c) for c in _RE_XML_CTRL.sub("", str(text))) * font_size


def wrap_cjk_text(text: Any, max_width_px: float, font_size: float) -> List[str]:
    """Wrap CJK + Latin text strictly within `max_width_px` using East-Asian-Width metrics."""
    raw = _RE_XML_CTRL.sub("", str(text if text is not None else "")).replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return []
    budget, out = max(font_size * 2.0, float(max_width_px)), []
    for para in raw.split("\n"):
        if not para.strip():
            continue
        cur, cur_w = "", 0.0
        for ch in para:
            cw = _char_visual_width(ch) * font_size
            if cur and cur_w + cw > budget:
                out.append(cur.rstrip())
                cur, cur_w = ("", 0.0) if ch.isspace() else (ch, cw)
            else:
                cur, cur_w = cur + ch, cur_w + cw
        if cur.strip():
            out.append(cur.rstrip())
    return out or [""]


def _svg_text(lines: Sequence[str], x: float, y: float, lh: float, fs: float, fill: str = "#1E293B", weight: str = "400", anchor: str = "start") -> str:
    if not lines:
        return ""
    spans = "".join(f'<tspan x="{x:.1f}" dy="{"0" if i == 0 else f"{lh:.1f}"}">{_x(ln)}</tspan>' for i, ln in enumerate(lines))
    return f'<text x="{x:.1f}" y="{y:.1f}" fill="{fill}" font-size="{fs:.1f}" font-weight="{weight}" text-anchor="{anchor}" font-family="{FONT_STACK}">{spans}</text>'


def _rect(x: float, y: float, w: float, h: float, fill: str, stroke: str = "", sw: float = 1.0, rx: float = 0.0) -> str:
    return f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}"{f" rx=\"{rx:g}\"" if rx else ""} fill="{fill}"{f" stroke=\"{stroke}\" stroke-width=\"{sw}\"" if stroke else ""}/>'


def _line(x1: float, y1: float, x2: float, y2: float, stroke: str, sw: float = 1.0, extra: str = "") -> str:
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{stroke}" stroke-width="{sw}"{extra}/>'


def _get_kind(spec: Dict[str, Any]) -> str:
    return str(spec.get("kind") or spec.get("type") or "").strip().lower()


def _pal(item: Dict[str, Any], idx: int) -> Dict[str, str]:
    return PALETTE.get(str(item.get("color") or DEFAULT_CYCLE[idx % len(DEFAULT_CYCLE)]).lower(), PALETTE["blue"])


def validate_diagram_spec(spec: Any) -> List[str]:
    if not isinstance(spec, dict):
        return ["svg_spec 必须为 dict"]
    kind = _get_kind(spec)
    if kind not in VALID_DIAGRAM_TYPES:
        return [f"svg_spec.kind 必须为 {VALID_DIAGRAM_TYPES} 之一，当前: {kind!r}"]
    req = {"card_grid": (("cards",),), "flow": (("nodes", "steps"),), "compare_table": (("headers",), ("rows",)), "architecture": (("layers",),), "timeline": (("events", "milestones"),)}[kind]
    return [f"svg_spec({kind}) 缺少非空列表 {' 或 '.join(repr(k) for k in keys)}" for keys in req if not isinstance(next((spec.get(k) for k in keys if spec.get(k) is not None), None), list) or not next((spec.get(k) for k in keys if spec.get(k) is not None), None)]


def lint_diagram_spec(spec: Any) -> List[str]:
    """Warn when an auxiliary SVG diagram restates prose paragraphs or tables."""
    if not isinstance(spec, dict):
        return []
    warns, kind, total = [], _get_kind(spec), 0
    if kind == "compare_table":
        return ["svg_spec 使用了 compare_table：文字/优缺点对比请直接用正文原生 `tables`，仅在表达空间拓扑/时序流向/分层架构时才画辅助图"]
    if kind == "card_grid":
        cards = spec.get("cards") or []
        if len(cards) > 4:
            warns.append(f"svg_spec(card_grid) 卡片过多（{len(cards)} 张 > 4），疑似大段复述正文，建议精简或改用 tables")
        for i, c in enumerate(cards):
            if isinstance(c, dict):
                t, d, items = str(c.get("title") or "").strip(), str(c.get("desc") or c.get("body") or "").strip(), c.get("items") or c.get("points") or []
                total += len(t) + len(d) + (sum(len(str(x)) for x in items) if isinstance(items, list) else 0)
                if len(t) > 26: warns.append(f"svg_spec.cards[{i}].title 过长（{len(t)}字 > 26）")
                if len(d) > 55: warns.append(f"svg_spec.cards[{i}].desc 过长（{len(d)}字），节点只放简短角色/动作标签")
                if isinstance(items, list) and (len(items) > 4 or any(len(str(x)) > 45 for x in items)): warns.append(f"svg_spec.cards[{i}].items 过长/过多，疑似复述正文要点")
    elif kind in ("flow", "timeline"):
        for i, nd in enumerate(spec.get("nodes") or spec.get("steps") or spec.get("events") or spec.get("milestones") or []):
            if isinstance(nd, dict):
                lbl, desc = str(nd.get("label") or nd.get("title") or "").strip(), str(nd.get("desc") or nd.get("detail") or "").strip()
                total += len(lbl) + len(desc)
                if len(lbl) > 26: warns.append(f"svg_spec.{kind}[{i}].label 过长（{len(lbl)}字 > 26）")
                if len(desc) > 55: warns.append(f"svg_spec.{kind}[{i}].desc 过长（{len(desc)}字）")
    elif kind == "architecture":
        for i, ly in enumerate(spec.get("layers") or []):
            if isinstance(ly, dict):
                nm, desc, comps = str(ly.get("name") or ly.get("title") or "").strip(), str(ly.get("desc") or "").strip(), ly.get("components") or ly.get("items") or []
                total += len(nm) + len(desc) + (sum(len(str(x)) for x in comps) if isinstance(comps, list) else len(str(comps)))
                if len(desc) > 60: warns.append(f"svg_spec.layers[{i}].desc 过长（{len(desc)}字）")
    if total > 320:
        warns.append(f"svg_spec 节点总字数偏胖（{total} 字 > 320），疑似把正文塞进辅助图")
    return warns


def _wrap_svg(w: float, h: float, body: str, title: str = "", defs: str = "") -> str:
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w:.0f} {h:.0f}" width="100%" role="img" '
        f'class="sn-svg-diagram" style="max-width:{w:.0f}px;height:auto;display:block;margin:0 auto;">'
        f'{f"<title>{_x(title)}</title>" if title else ""}{f"<defs>{defs}</defs>" if defs else ""}'
        f'{_rect(0.5, 0.5, w - 1, h - 1, "#FFFFFF", "#CBD5E1", 1.0, 10)}{body}</svg>'
    )


def _header(spec: Dict[str, Any], w: float, pad: float = 18.0) -> Tuple[str, float]:
    title, sub, y, parts = str(spec.get("title", "")), str(spec.get("subtitle", "")), pad, []
    if title:
        tl = wrap_cjk_text(title, w - 2 * pad, 16.0)
        parts.append(_svg_text(tl, w / 2, y + 16, 22, 16, "#1E3A8A", "700", "middle")); y += len(tl) * 22 + 4
    if sub:
        sl = wrap_cjk_text(sub, w - 2 * pad, 11.5)
        parts.append(_svg_text(sl, w / 2, y + 12, 16.5, 11.5, "#475569", "400", "middle")); y += len(sl) * 16.5 + 8
    if title or sub:
        parts.append(_line(pad, y, w - pad, y, "#E2E8F0")); y += 14
    return "".join(parts), y


def _render_card_grid(spec: Dict[str, Any]) -> str:
    w, pad, gap, cards = max(240.0, float(spec.get("width", 760))), 18.0, 14.0, spec.get("cards") or []
    cols = max(1, min(4, int(spec.get("columns") or (3 if len(cards) >= 3 and len(cards) != 4 else min(2, max(1, len(cards)))))))
    cw, (hdr, y) = (w - 2 * pad - (cols - 1) * gap) / cols, _header(spec, w, pad)
    parts = [hdr]
    for r_idx in range(0, len(cards), cols):
        layouts, max_h = [], 84.0
        for c_idx, raw_c in enumerate(cards[r_idx : r_idx + cols]):
            c = raw_c if isinstance(raw_c, dict) else {"title": str(raw_c)}
            badge, inner = str(c.get("badge", "")).strip(), cw - 24.0
            tl = wrap_cjk_text(str(c.get("title", "")).strip(), inner - (58 if badge else 0), 13.5)
            hh, blocks, bh = max(32.0, len(tl) * 18.5 + 14.0), [], 12.0
            if desc := str(c.get("desc") or c.get("body") or "").strip():
                dl = wrap_cjk_text(desc, inner, 12.0); blocks.append((12.0, 17.5, 6.0, dl)); bh += len(dl) * 17.5 + 6.0
            raw_it = c.get("items") or c.get("points") or []
            for it in ([raw_it] if isinstance(raw_it, str) else raw_it):
                il = wrap_cjk_text(f"• {str(it).strip()}", inner, 11.5); blocks.append((11.5, 17.0, 4.0, il)); bh += len(il) * 17.0 + 4.0
            max_h = max(max_h, hh + bh + 8.0)
            layouts.append((_pal(c, r_idx + c_idx), tl, hh, badge, blocks))
        for c_idx, (pal, tl, hh, badge, blocks) in enumerate(layouts):
            x = pad + c_idx * (cw + gap)
            parts.append(
                _rect(x, y, cw, max_h, pal["fill"], pal["stroke"], 1.3, 8)
                + f'<path d="M {x:.1f} {y + hh:.1f} L {x:.1f} {y + 8:.1f} Q {x:.1f} {y:.1f} {x + 8:.1f} {y:.1f} L {x + cw - 8:.1f} {y:.1f} Q {x + cw:.1f} {y:.1f} {x + cw:.1f} {y + 8:.1f} L {x + cw:.1f} {y + hh:.1f} Z" fill="{pal["head"]}"/>'
                + _svg_text(tl, x + 12, y + 21, 18.5, 13.5, "#FFFFFF", "700")
            )
            if badge:
                bw, bx, by = min(cw * 0.42, measure_text_px(badge, 10.0) + 14.0), x + cw - min(cw * 0.42, measure_text_px(badge, 10.0) + 14.0) - 8.0, y + 6.0
                parts.append(_rect(bx, by, bw, 19, pal["badge"], rx=9.5) + _svg_text([badge], bx + bw / 2, by + 13.2, 12, 10, pal["badge_ink"], "700", "middle"))
            cy = y + hh + 19.0
            for fs, lh, sp, lines in blocks:
                parts.append(_svg_text(lines, x + 12, cy, lh, fs)); cy += len(lines) * lh + sp
        y += max_h + gap
    return _wrap_svg(w, max(120.0, y + pad - gap), "".join(parts), str(spec.get("title", "")))


def _render_flow(spec: Dict[str, Any], uid_salt: str = "") -> str:
    salt = _RE_NON_ID.sub("-", str(uid_salt or "")).strip("-")
    mid = f"sn-arr-{hashlib.sha1(json.dumps(spec, ensure_ascii=False, sort_keys=True).encode('utf-8')).hexdigest()[:8]}{f'-{salt}' if salt else ''}"
    w, pad, nodes = max(240.0, float(spec.get("width", 760))), 18.0, spec.get("nodes") or spec.get("steps") or []
    horiz = str(spec.get("direction") or ("horizontal" if len(nodes) <= 4 else "vertical")).strip().lower() == "horizontal"
    defs = f'<marker id="{mid}" viewBox="0 0 10 10" refX="8.5" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M 0 1.2 L 9 5 L 0 8.8 z" fill="#334155"/></marker>'
    hdr, y = _header(spec, w, pad)
    parts = [hdr]
    if horiz and nodes:
        gap, n = 34.0, len(nodes)
        bw, layouts, max_h = (w - 2 * pad - (n - 1) * gap) / n, [], 74.0
        for i, raw in enumerate(nodes):
            nd = raw if isinstance(raw, dict) else {"label": str(raw)}
            ll = wrap_cjk_text(str(nd.get("label") or nd.get("title") or f"步骤 {i + 1}").strip(), bw - 20, 12.5)
            dl = wrap_cjk_text(desc, bw - 20, 11.0) if (desc := str(nd.get("desc") or nd.get("detail") or "").strip()) else []
            max_h = max(max_h, 38.0 + len(ll) * 17.5 + (len(dl) * 15.5 + 8 if dl else 0))
            layouts.append((_pal(nd, i), ll, dl, str(nd.get("edge_label") or nd.get("arrow") or "").strip()))
        for i, (pal, ll, dl, edge) in enumerate(layouts):
            x = pad + i * (bw + gap)
            parts.append(
                _rect(x, y, bw, max_h, pal["fill"], pal["stroke"], 1.5, 8) + f'<circle cx="{x + 16:.1f}" cy="{y + 16:.1f}" r="10" fill="{pal["head"]}"/>'
                + _svg_text([str(i + 1)], x + 16, y + 19.8, 12, 10.5, "#FFFFFF", "700", "middle")
                + _svg_text(ll, x + bw / 2, y + 38, 17.5, 12.5, pal["head"], "700", "middle")
                + (_svg_text(dl, x + bw / 2, y + 42 + len(ll) * 17.5, 15.5, 11.0, "#334155", "400", "middle") if dl else "")
            )
            if i + 1 < n:
                x1, x2, ym = x + bw + 3, x + bw + gap - 4, y + max_h / 2
                parts.append(_line(x1, ym, x2, ym, "#334155", 1.8, f' marker-end="url(#{mid})"') + (_svg_text([edge], (x1 + x2) / 2, ym - 7, 12, 10, "#475569", "400", "middle") if edge else ""))
        y += max_h + pad
    else:
        bw, bx = w - 2 * pad - 48.0, pad + 24.0
        for i, raw in enumerate(nodes):
            nd, pal = (raw if isinstance(raw, dict) else {"label": str(raw)}), _pal(raw if isinstance(raw, dict) else {}, i)
            ll = wrap_cjk_text(str(nd.get("label") or nd.get("title") or f"步骤 {i + 1}").strip(), bw - 54, 13.0)
            dl = wrap_cjk_text(desc, bw - 54, 11.5) if (desc := str(nd.get("desc") or nd.get("detail") or "").strip()) else []
            h = max(48.0, 24.0 + len(ll) * 18.0 + (len(dl) * 16.5 + 4 if dl else 0))
            parts.append(
                _rect(bx, y, bw, h, pal["fill"], pal["stroke"], 1.4, 8) + f'<circle cx="{bx + 22:.1f}" cy="{y + h / 2:.1f}" r="12" fill="{pal["head"]}"/>'
                + _svg_text([str(i + 1)], bx + 22, y + h / 2 + 4, 12, 11.5, "#FFFFFF", "700", "middle")
                + _svg_text(ll, bx + 44, y + 23, 18, 13, pal["head"], "700")
                + (_svg_text(dl, bx + 44, y + 25 + len(ll) * 18, 16.5, 11.5, "#334155") if dl else "")
            )
            y += h
            if i + 1 < len(nodes):
                xm, edge = bx + bw / 2, str(nd.get("edge_label") or nd.get("arrow") or "").strip()
                parts.append(_line(xm, y + 2, xm, y + 24, "#334155", 1.8, f' marker-end="url(#{mid})"') + (_svg_text([edge], xm + 10, y + 17, 12, 10.5, "#475569") if edge else ""))
                y += 28
        y += pad
    return _wrap_svg(w, max(120.0, y), "".join(parts), str(spec.get("title", "")), defs=defs)


def _render_compare_table(spec: Dict[str, Any]) -> str:
    w, pad = max(240.0, float(spec.get("width", 760))), 18.0
    headers, rows = [str(h) for h in (spec.get("headers") or [])], [[str(c) for c in r] for r in (spec.get("rows") or []) if isinstance(r, list)]
    nc, tw = max(1, len(headers)), w - 2 * pad
    col_ws = ([tw * 0.22] + [(tw * 0.78) / (nc - 1)] * (nc - 1)) if nc >= 3 else [tw / nc] * nc
    hdr, y = _header(spec, w, pad)
    hw = [wrap_cjk_text(h, col_ws[i] - 16, 12.0) for i, h in enumerate(headers)]
    hh = max(34.0, max((len(l) for l in hw), default=1) * 17.5 + 14.0)
    parts, cx = [hdr + _rect(pad, y, tw, hh, "#1E3A8A", rx=6)], pad
    for i, lines in enumerate(hw):
        parts.append(_svg_text(lines, cx + 10, y + 21, 17.5, 12.0, "#FFFFFF", "700") + (_line(cx, y, cx, y + hh, "#3B52A3") if i else "")); cx += col_ws[i]
    y, hl_col = y + hh, spec.get("highlight_col")
    for r_idx, row in enumerate(rows):
        padded = row[:nc] + [""] * max(0, nc - len(row))
        cw_l = [wrap_cjk_text(padded[i], col_ws[i] - 16, 11.5) for i in range(nc)]
        rh, cx = max(30.0, max((len(l) for l in cw_l), default=1) * 17.0 + 14.0), pad
        parts.append(_rect(pad, y, tw, rh, "#F8FAFC" if r_idx % 2 else "#FFFFFF", "#E2E8F0"))
        for i, lines in enumerate(cw_l):
            if hl_col is not None and i == hl_col: parts.append(_rect(cx + 0.5, y + 0.5, col_ws[i] - 1, rh - 1, "#EFF6FF"))
            parts.append(_svg_text(lines, cx + 10, y + 20, 17.0, 11.5, "#1E3A8A" if i == 0 else "#1E293B", "700" if i == 0 else "400") + (_line(cx, y, cx, y + rh, "#E2E8F0") if i else ""))
            cx += col_ws[i]
        y += rh
    return _wrap_svg(w, y + pad, "".join(parts), str(spec.get("title", "")))


def _render_architecture(spec: Dict[str, Any]) -> str:
    w, pad, side = max(240.0, float(spec.get("width", 760))), 18.0, str(spec.get("side_note", "")).strip()
    sx, sw = pad + (110.0 if side else 0.0), w - 2 * pad - (110.0 if side else 0.0)
    hdr, y = _header(spec, w, pad)
    parts, y0 = [hdr], y
    for i, raw in enumerate(spec.get("layers") or []):
        ly, pal = (raw if isinstance(raw, dict) else {"name": str(raw)}), _pal(raw if isinstance(raw, dict) else {}, i)
        items = ly.get("components") or ly.get("items") or []
        items = [items] if isinstance(items, str) else items
        desc, nw, rw = str(ly.get("desc") or "").strip(), 148.0, sw - 172.0
        nl, chip_rows = wrap_cjk_text(str(ly.get("name") or ly.get("title") or f"Layer {i + 1}").strip(), nw - 18, 12.5), []
        if items:
            chip_rows, cur_w = [[]], 0.0
            for it in items:
                txt, cw = str(it).strip(), min(rw, measure_text_px(str(it).strip(), 11.0) + 18.0)
                if chip_rows[-1] and cur_w + cw + 8 > rw: chip_rows.append([]); cur_w = 0.0
                chip_rows[-1].append((txt, cw)); cur_w += cw + 8
            rh = len(chip_rows) * 30.0 + 14.0
        else:
            dl = wrap_cjk_text(desc, rw, 11.5); rh = max(38.0, len(dl) * 16.5 + 16.0)
        lh = max(46.0, len(nl) * 17.5 + 18.0, rh)
        parts.append(_rect(sx, y, sw, lh, pal["fill"], pal["stroke"], 1.3, 7) + _rect(sx, y, nw, lh, pal["head"], rx=7) + _svg_text(nl, sx + nw / 2, y + (lh - len(nl) * 17.5) / 2 + 13.5, 17.5, 12.5, "#FFFFFF", "700", "middle"))
        if chip_rows:
            cy = y + 10.0
            for crow in chip_rows:
                cx = sx + nw + 12.0
                for txt, cw in crow: parts.append(_rect(cx, cy, cw, 24, "#FFFFFF", pal["stroke"], 1.0, 5) + _svg_text([txt], cx + cw / 2, cy + 15.8, 12, 11, "#1E293B", "400", "middle")); cx += cw + 8.0
                cy += 30.0
        elif desc:
            dl = wrap_cjk_text(desc, rw, 11.5); parts.append(_svg_text(dl, sx + nw + 14, y + (lh - len(dl) * 16.5) / 2 + 13, 16.5, 11.5))
        y += lh + 9.0
    if side:
        sh, sn = max(40.0, y - 9.0 - y0), wrap_cjk_text(side, 86.0, 11.5)
        parts.append(_rect(pad, y0, 96, sh, "#F1F5F9", "#CBD5E1", 1.2, 7) + _svg_text(sn, pad + 48, y0 + sh / 2 - len(sn) * 8.25 + 13, 16.5, 11.5, "#334155", "700", "middle"))
    return _wrap_svg(w, y + pad - 9.0, "".join(parts), str(spec.get("title", "")))


def _render_timeline(spec: Dict[str, Any]) -> str:
    w, pad = max(240.0, float(spec.get("width", 760))), 18.0
    hdr, y = _header(spec, w, pad)
    parts, ax, cx, nodes = [hdr], pad + 116.0, pad + 142.0, []
    cw = w - cx - pad
    for i, raw in enumerate(spec.get("events") or spec.get("milestones") or []):
        ev, pal = (raw if isinstance(raw, dict) else {"title": str(raw)}), _pal(raw if isinstance(raw, dict) else {}, i)
        tl = wrap_cjk_text(str(ev.get("title") or ev.get("label") or "").strip(), cw - 24, 12.8)
        dl = wrap_cjk_text(desc, cw - 24, 11.5) if (desc := str(ev.get("desc") or ev.get("detail") or "").strip()) else []
        ch, cy = max(46.0, 24.0 + len(tl) * 18.0 + (len(dl) * 16.5 + 4 if dl else 0)), y + max(46.0, 24.0 + len(tl) * 18.0 + (len(dl) * 16.5 + 4 if dl else 0)) / 2
        nodes.append((cy, pal))
        tml = wrap_cjk_text(str(ev.get("time") or ev.get("phase") or ev.get("year") or f"阶段 {i + 1}").strip(), 94.0, 11.5)
        parts.append(
            _svg_text(tml, ax - 16, cy - (len(tml) - 1) * 8 + 4, 16, 11.5, pal["head"], "700", "end") + _line(ax + 7, cy, cx, cy, pal["stroke"], 1.5)
            + _rect(cx, y, cw, ch, pal["fill"], pal["stroke"], 1.2, 7) + _svg_text(tl, cx + 12, y + 22, 18, 12.8, pal["head"], "700")
            + (_svg_text(dl, cx + 12, y + 24 + len(tl) * 18, 16.5, 11.5, "#334155") if dl else "")
        )
        y += ch + 12.0
    if len(nodes) >= 2: parts.append(_line(ax, nodes[0][0], ax, nodes[-1][0], "#CBD5E1", 3.0, ' stroke-linecap="round"'))
    parts.extend(f'<circle cx="{ax:.1f}" cy="{cy:.1f}" r="7" fill="#FFFFFF" stroke="{pal["head"]}" stroke-width="3"/>' for cy, pal in nodes)
    return _wrap_svg(w, y + pad - 12.0, "".join(parts), str(spec.get("title", "")))


def render_svg_diagram(spec: Dict[str, Any], uid_salt: str = "") -> str:
    if errs := validate_diagram_spec(spec):
        raise ValueError("Invalid svg_spec: " + "; ".join(errs))
    kind = _get_kind(spec)
    svg = {"card_grid": lambda: _render_card_grid(spec), "flow": lambda: _render_flow(spec, uid_salt=uid_salt), "compare_table": lambda: _render_compare_table(spec), "architecture": lambda: _render_architecture(spec), "timeline": lambda: _render_timeline(spec)}[kind]()
    ET.fromstring(svg.encode("utf-8"))
    return svg


def render_svg_to_png(svg_str: str, out_png: Path, scale: int = 2) -> Path:
    browser = _find_browser()
    if browser is None:
        raise RuntimeError("未找到 Edge/Chrome，无法将 SVG 导出为 PNG。")
    vb = [p for p in re.split(r"[\s,]+", ET.fromstring(svg_str.encode("utf-8")).attrib.get("viewBox", "0 0 760 400").strip()) if p]
    w, h = (max(1, int(round(float(vb[2])))), max(1, int(round(float(vb[3]))))) if len(vb) == 4 else (760, 400)
    out_png = Path(out_png).resolve()
    out_png.parent.mkdir(parents=True, exist_ok=True)
    td = Path(tempfile.mkdtemp(prefix="starnote_svg_"))
    try:
        tmp_html, tmp_prof = td / "diag.html", td / "prof"
        tmp_html.write_text(f"<!doctype html><html><head><meta charset='utf-8'><style>html,body{{margin:0;padding:0;background:#fff;overflow:hidden;}}</style></head><body>{svg_str}</body></html>", encoding="utf-8")
        res = subprocess.run([
            str(browser), "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
            "--disable-extensions", "--disable-background-networking", "--disable-sync",
            f"--user-data-dir={tmp_prof}", f"--window-size={w},{h}", f"--force-device-scale-factor={max(1, int(scale))}",
            f"--screenshot={out_png}", tmp_html.as_uri(),
        ], capture_output=True, text=True, timeout=60)
        if res.returncode != 0 or not out_png.exists():
            raise RuntimeError(f"SVG->PNG 导出失败: {res.stderr[:300]}")
        return out_png
    finally:
        shutil.rmtree(td, ignore_errors=True)


def export_diagram_file(spec: Dict[str, Any], out_path: Path, fmt: str = "svg", scale: int = 2) -> Path:
    svg, out_path = render_svg_diagram(spec), Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if fmt.lower() == "png":
        return render_svg_to_png(svg, out_path, scale=scale)
    out_path.write_text(svg, encoding="utf-8")
    return out_path
