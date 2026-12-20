"""
Unified v5 HTML/CSS/JS renderer powering both:
1. Portrait A4 StarNote PDF (forest-green academic typography, MathML Core, inline SVG, break control)
2. Next-Gen Self-Contained Offline Interactive Study Web App:
   - Zero external CDN (100% offline, Base64 WebP/JPEG raster images + inline SVG + MathML Core)
   - localStorage persistence for per-KP & per-exercise mastery + wrong-question bank
   - Blind-quiz / self-test mode (hide answers until revealed, self-grade 会了 / 标错题)
   - Instant full-text search + multi-filter bar (chapter, exam_level, 【原题】 vs 【模拟题】, 仅看错题/未掌握)
   - Keyboard shortcuts (j/k next/prev, Space toggle answer, / focus search)
   - Dark / Light reading toggle + printable layout + guaranteed zero duplicate DOM IDs
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from PIL import Image

from ..render.richtext_math import (
    esc,
    render_code_with_lab_highlights,
    render_rich_block,
    render_rich_inline,
    strip_rich_markup,
)
from ..render.svg_diagrams import render_svg_diagram
from ..schema.model import (
    BlockType,
    MOCK_ORIGINS,
    ORIGIN_DISPLAY_LABELS,
    ORIGINAL_ORIGINS,
    infer_exercise_origin,
)

_RE_CHAPTER_PREFIX = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\s*[:：\-—·.\s]*",
    re.IGNORECASE,
)


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    clean = strip_rich_markup(chapter_title)
    stripped = _RE_CHAPTER_PREFIX.sub("", clean).strip()
    return f"第{chapter_num}章 {stripped or clean}"


def _slug(text: str) -> str:
    s = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "-", str(text)).strip("-")
    return s or "node"


class _IdAllocator:
    """Guarantees 100% unique DOM IDs across the entire compiled HTML document."""

    def __init__(self) -> None:
        self._used: Set[str] = set()

    def alloc(self, raw_id: str, prefix: str = "id") -> str:
        base = re.sub(r"[^0-9A-Za-z_\-]", "-", str(raw_id or "").strip()).strip("-")
        if not base or not base[0].isalpha():
            base = f"{prefix}-{base or 'item'}"
        cand = base
        idx = 2
        while cand in self._used:
            cand = f"{base}-{idx}"
            idx += 1
        self._used.add(cand)
        return cand


def _anchor_div(token: str) -> str:
    return f'<div class="pdf-anchor" aria-hidden="true">[[TOC:{esc(token)}]]</div>'


def _encode_image_data_uri(
    workspace: Path,
    rel_path: str,
    max_w: int = 1280,
    quality: int = 82,
    prefer_webp: bool = True,
) -> Tuple[str, float]:
    """Encode local raster or SVG file into a self-contained data URI and return (uri, aspect_ratio)."""
    norm = str(rel_path or "").replace("\\", "/").strip()
    if not norm:
        return "", 1.5
    p = (workspace / norm).resolve()
    try:
        p.relative_to(workspace.resolve())
    except Exception:
        return "", 1.5
    if not p.exists() or not p.is_file():
        return "", 1.5
    if p.suffix.lower() == ".svg":
        b64 = base64.b64encode(p.read_bytes()).decode("ascii")
        return f"data:image/svg+xml;base64,{b64}", 1.6
    try:
        with Image.open(p) as im:
            w, h = im.size
            ratio = w / max(1.0, float(h))
            if w > max_w:
                new_h = max(1, int(round(h * (max_w / w))))
                im = im.resize((max_w, new_h), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            fmt = "WEBP" if prefer_webp else "JPEG"
            mime = "image/webp" if prefer_webp else "image/jpeg"
            if fmt == "JPEG" and im.mode in ("RGBA", "P", "LA"):
                bg = Image.new("RGB", im.size, (255, 255, 255))
                im_rgba = im.convert("RGBA")
                bg.paste(im_rgba, mask=im_rgba.split()[-1])
                bg.save(buf, format="JPEG", quality=quality, optimize=True)
            else:
                if fmt == "JPEG" and im.mode != "RGB":
                    im = im.convert("RGB")
                im.save(buf, format=fmt, quality=quality)
            b64 = base64.b64encode(buf.getvalue()).decode("ascii")
            return f"data:{mime};base64,{b64}", ratio
    except Exception:
        return "", 1.5


def _format_source_pill(ppt_source: Any, slides: Any) -> str:
    src = str(ppt_source or "").strip()
    if src:
        return f'<span class="badge badge-src">{esc(src)}</span>'
    if isinstance(slides, list) and slides:
        nums = sorted({int(x) for x in slides if isinstance(x, int) and not isinstance(x, bool) and x > 0})
        if nums:
            lbl = f"P{nums[0]}" if len(nums) == 1 else f"P{nums[0]}–P{nums[-1]}"
            return f'<span class="badge badge-src">{lbl}</span>'
    return ""


def _render_table(headers: Sequence[Any], rows: Sequence[Sequence[Any]], title: str = "") -> str:
    parts: List[str] = []
    if title:
        parts.append(f'<div class="tbl-title">表：{render_rich_inline(title, preserve_br=False)}</div>')
    ths = "".join(f"<th>{render_rich_inline(h, preserve_br=False)}</th>" for h in headers)
    trs = []
    for row in rows:
        if not isinstance(row, list):
            continue
        tds = "".join(f"<td>{render_rich_inline(c)}</td>" for c in row)
        trs.append(f"<tr>{tds}</tr>")
    parts.append(
        f'<div class="tbl-wrap"><table class="sn-table"><thead><tr>{ths}</tr></thead>'
        f'<tbody>{"".join(trs)}</tbody></table></div>'
    )
    return "".join(parts)


def _render_exercise_refs(refs: Sequence[Any], heading: str) -> str:
    if not refs:
        return ""
    lis: List[str] = []
    for item in refs:
        if isinstance(item, str) and item.strip():
            lis.append(f"<li>{render_rich_inline(item.strip())}</li>")
        elif isinstance(item, dict):
            title = str(item.get("title") or item.get("number") or "").strip()
            if not title:
                continue
            src = str(item.get("source") or "").strip()
            snote = str(item.get("syllabus_note") or "").strip()
            note = str(item.get("note") or "").strip()
            meta = ""
            if src:
                meta += f' <span class="badge badge-src">{esc(src)}</span>'
            if snote:
                meta += f' <span class="badge badge-core">{esc(snote)}</span>'
            if note:
                meta += f' <span class="ref-note">— {render_rich_inline(note, preserve_br=False)}</span>'
            lis.append(f"<li><strong>{render_rich_inline(title, preserve_br=False)}</strong>{meta}</li>")
    if not lis:
        return ""
    return (
        f'<div class="ex-ref-box"><div class="ex-ref-head">{esc(heading)}</div>'
        f'<ul class="ex-ref-list">{"".join(lis)}</ul></div>'
    )


def _origin_bucket(origin: str) -> str:
    if origin in ORIGINAL_ORIGINS:
        return "original"
    if origin in MOCK_ORIGINS:
        return "mock"
    return "ref"


def _render_exercise_card(
    ex: Dict[str, Any],
    dom_id: str,
    default_num: str,
    workspace: Path,
    for_pdf: bool,
    kp_dom_by_id: Dict[str, str],
    placement: str = "kp",
    chapter_num: int = 1,
) -> str:
    origin = infer_exercise_origin(ex, placement=placement)
    origin_bucket = _origin_bucket(origin)
    origin_lbl = ORIGIN_DISPLAY_LABELS.get(origin, "【练习】")
    is_orig = origin_bucket == "original"
    orig_cls = "badge-origin-orig" if is_orig else ("badge-origin-mock" if origin_bucket == "mock" else "badge-src")

    q_num = str(ex.get("number") or default_num).strip()
    q_type = str(ex.get("type") or "").strip()
    # Avoid duplicating 【原题】 prefix if already in type
    if q_type and ("【原题" in q_type or "【模拟题" in q_type):
        origin_badge = f'<span class="badge {orig_cls}">{esc(q_type)}</span>'
    else:
        origin_badge = f'<span class="badge {orig_cls}">{esc(origin_lbl)}{(" " + esc(q_type)) if q_type else ""}</span>'

    badges = [origin_badge]
    if ex.get("syllabus_named"):
        badges.append('<span class="badge badge-core">★ 大纲点名</span>')
    sp = _format_source_pill(ex.get("ppt_source"), ex.get("source_slides"))
    if sp:
        badges.append(sp)

    # Cross-chapter related_kp jump chips
    rel_kps = ex.get("related_kp")
    rel_list = [rel_kps] if isinstance(rel_kps, str) and rel_kps.strip() else (
        [str(x).strip() for x in rel_kps if str(x).strip()] if isinstance(rel_kps, list) else []
    )
    rel_chips = []
    for rk in rel_list:
        tgt = kp_dom_by_id.get(rk)
        if tgt:
            rel_chips.append(f'<a class="jump-chip" href="#{esc(tgt)}">↗ 关联 {esc(rk)}</a>')
        else:
            rel_chips.append(f'<span class="jump-chip-muted">关联 {esc(rk)}</span>')

    # Handle reference-only exercises cleanly
    if ex.get("ref_only") is True:
        title = str(ex.get("title") or q_num).strip()
        return (
            f'<div class="ex-card ex-ref-only" id="{esc(dom_id)}" data-ex-id="{esc(dom_id)}" '
            f'data-origin="{esc(origin_bucket)}" data-ch="{chapter_num}">'
            f'<div class="ex-hdr"><span class="ex-num">{esc(title)}</span>{"".join(badges)}{"".join(rel_chips)}</div>'
            f'<div class="ex-ref-only-note">教材/大纲点名自查题（请对照原教材翻阅，严禁臆造题干）</div>'
            f"</div>"
        )

    stem_html = render_rich_block(ex.get("stem") or "")
    opts = ex.get("options") or []
    opts_html = ""
    if opts:
        olis = "".join(f"<li>{render_rich_inline(o)}</li>" for o in opts)
        opts_html = f'<ul class="ex-options">{olis}</ul>'

    figs_html = ""
    for fig in ex.get("figures") or []:
        if not isinstance(fig, dict):
            continue
        uri, _ = _encode_image_data_uri(workspace, fig.get("file", ""), prefer_webp=not for_pdf)
        if uri:
            cap = strip_rich_markup(fig.get("caption") or "题目附图")
            figs_html += (
                f'<figure class="sn-fig fig-inline"><img src="{uri}" alt="{esc(cap)}" loading="lazy">'
                f"<figcaption>{esc(cap)}</figcaption></figure>"
            )

    ans_html = render_rich_inline(ex.get("answer") or "")
    ppt_expl = str(ex.get("ppt_explanation") or "").strip()
    ai_expl = str(ex.get("explanation") or "").strip()
    supp_expl = str(ex.get("supplement_explanation") or "").strip()
    hint_txt = str(ex.get("teacher_hint") or "").strip()

    expl_parts: List[str] = []
    if ppt_expl:
        expl_parts.append(f'<div class="ex-expl-row"><span class="expl-tag">【原课件解析】</span>{render_rich_block(ppt_expl)}</div>')
    if ai_expl and ai_expl != ppt_expl:
        tag = "【详细解析·AI补充】" if ex.get("ai_supplemented") and not ppt_expl else "【详细解析】"
        expl_parts.append(f'<div class="ex-expl-row"><span class="expl-tag">{tag}</span>{render_rich_block(ai_expl)}</div>')
    if supp_expl:
        expl_parts.append(f'<div class="ex-expl-row"><span class="expl-tag expl-tag-supp">【补充解析】</span>{render_rich_block(supp_expl)}</div>')
    if hint_txt:
        expl_parts.append(f'<div class="ex-expl-row ex-teacher-hint"><span class="expl-tag expl-tag-teacher">【讲师提示】</span>{render_rich_inline(hint_txt)}</div>')

    # Interactive self-test toolbar for Web mode
    controls_html = ""
    if not for_pdf:
        controls_html = (
            '<div class="ex-actions">'
            f'<button type="button" class="btn-toggle-ans" data-toggle-ex="{esc(dom_id)}">👁 显示/隐藏答案</button>'
            f'<button type="button" class="btn-grade btn-grade-ok" data-grade-ex="{esc(dom_id)}" data-state="mastered">✓ 会了</button>'
            f'<button type="button" class="btn-grade btn-grade-wrong" data-grade-ex="{esc(dom_id)}" data-state="wrong">✗ 标错题</button>'
            "</div>"
        )

    ans_panel = (
        f'<div class="ex-answer-panel" data-ans-for="{esc(dom_id)}">'
        f'<div class="ex-ans-line"><span class="ans-tag">【参考答案】</span><span class="ans-val">{ans_html}</span></div>'
        f'{"".join(expl_parts)}'
        "</div>"
    )

    return (
        f'<div class="ex-card nav-unit" id="{esc(dom_id)}" data-ex-id="{esc(dom_id)}" '
        f'data-origin="{esc(origin_bucket)}" data-ch="{chapter_num}" tabindex="-1">'
        f'<div class="ex-hdr"><span class="ex-num">{esc(q_num)}</span>{"".join(badges)}{"".join(rel_chips)}</div>'
        f'<div class="ex-stem">{stem_html}</div>'
        f"{opts_html}{figs_html}{controls_html}{ans_panel}"
        "</div>"
    )


def _render_kp_blocks(
    kp: Dict[str, Any],
    workspace: Path,
    for_pdf: bool,
    id_alloc: _IdAllocator,
    kp_dom_by_id: Dict[str, str],
    chapter_num: int,
) -> Tuple[str, int]:
    """Render ordered polymorphic v5 blocks inside a KP. Returns (html, inline_ex_count)."""
    out: List[str] = []
    ex_count = 0
    blocks = kp.get("blocks") or []

    # Group consecutive inline figures for 2-up side-by-side layout when appropriate
    i = 0
    n = len(blocks)
    while i < n:
        blk = blocks[i]
        if not isinstance(blk, dict):
            i += 1
            continue
        btype = str(blk.get("type") or "").strip().lower()

        if btype == BlockType.DEFINITION.value:
            html_b = render_rich_block(blk.get("content"))
            if html_b:
                out.append(f'<div class="kp-lead">{html_b}</div>')

        elif btype == BlockType.MECHANISM.value:
            html_b = render_rich_block(blk.get("content"))
            if html_b:
                title = strip_rich_markup(blk.get("title") or "").strip()
                head = f'<div class="kp-subhead">{esc(title)}</div>' if title else ""
                out.append(f'<div class="kp-block">{head}<div class="kp-block-body">{html_b}</div></div>')

        elif btype == BlockType.STEPS.value:
            items = blk.get("items") or []
            if items:
                title = strip_rich_markup(blk.get("title") or "执行步骤").strip() or "执行步骤"
                lis = []
                for idx, st in enumerate(items, 1):
                    if isinstance(st, dict):
                        t_s = render_rich_inline(st.get("title", ""), preserve_br=False)
                        d_s = render_rich_inline(st.get("desc", "")) if st.get("desc") else ""
                        txt = f"<strong>{t_s}</strong>" + (f"：{d_s}" if d_s else "")
                    else:
                        txt = render_rich_inline(st)
                    lis.append(f'<li><span class="step-num">{idx}</span><div class="step-txt">{txt}</div></li>')
                out.append(
                    f'<div class="kp-block"><div class="kp-subhead">{esc(title)}</div>'
                    f'<div class="steps-box"><ul class="steps-list">{"".join(lis)}</ul></div></div>'
                )

        elif btype == BlockType.FORMULA.value:
            items = blk.get("items") or []
            if items:
                title = strip_rich_markup(blk.get("title") or "公式与定量关系").strip() or "公式与定量关系"
                lis = "".join(f"<li>{render_rich_inline(f, preserve_br=False)}</li>" for f in items)
                out.append(f'<div class="formula-box"><div class="formula-lbl">{esc(title)}</div><ul>{lis}</ul></div>')

        elif btype == BlockType.CODE.value:
            c_raw = str(blk.get("code") or "")
            if c_raw.strip():
                c_title = strip_rich_markup(blk.get("title") or "代码与配置").strip() or "代码与配置"
                c_lang = str(blk.get("language") or "").strip()
                c_note = str(blk.get("notes") or "").strip()
                c_html, has_red = render_code_with_lab_highlights(c_raw)
                lang_pill = f'<span class="code-lang">{esc(c_lang)}</span>' if c_lang else ""
                red_legend = '<span class="code-lab-legend">红字 = 实验必填代码</span>' if has_red else ""
                note_html = f'<div class="code-notes">{render_rich_inline(c_note)}</div>' if c_note else ""
                out.append(
                    f'<div class="kp-block"><div class="kp-subhead">{esc(c_title)}{lang_pill}{red_legend}</div>'
                    f'<div class="code-block"><pre><code>{c_html}</code></pre></div>{note_html}</div>'
                )

        elif btype == BlockType.FIELDS.value:
            items = blk.get("items") or []
            if items:
                f_rows = [
                    [f.get("name", ""), f.get("size_or_type", f.get("size", "")), f.get("meaning", "")]
                    for f in items
                    if isinstance(f, dict)
                ]
                out.append(_render_table(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows, title=str(blk.get("title") or "")))

        elif btype == BlockType.TABLE.value:
            headers = blk.get("headers") or []
            rows = blk.get("rows") or []
            if headers:
                out.append(_render_table(headers, rows, title=str(blk.get("title") or "")))

        elif btype == BlockType.EXAMPLE.value:
            body = render_rich_block(blk.get("content"))
            if body:
                title = strip_rich_markup(blk.get("title") or "实例说明").strip() or "实例说明"
                out.append(f'<div class="ex-box"><div class="ex-title">{esc(title)}</div><div class="ex-body">{body}</div></div>')

        elif btype == BlockType.PITFALL.value:
            items = blk.get("items") or []
            if items:
                title = strip_rich_markup(blk.get("title") or "易错点提醒").strip() or "易错点提醒"
                lis = "".join(f"<li>{render_rich_inline(p)}</li>" for p in items)
                out.append(f'<div class="warn-box"><div class="warn-lbl">{esc(title)}</div><ul class="warn-ul">{lis}</ul></div>')

        elif btype == BlockType.CALLOUT.value:
            body = render_rich_block(blk.get("content"))
            if body:
                style = str(blk.get("style") or "exam").strip().lower()
                if style not in ("exam", "tip", "warn", "note", "teacher"):
                    style = "tip"
                heading = str(blk.get("heading") or "").strip()
                head_html = f'<div class="callout-head">{render_rich_inline(heading, preserve_br=False)}</div>' if heading else ""
                out.append(f'<div class="callout-box callout-{style}">{head_html}<div class="kp-block-body">{body}</div></div>')

        elif btype == BlockType.FIGURE.value:
            # Batch consecutive non-dir inline figures to support crisp 2-up side-by-side pairs
            fig_run: List[Dict[str, Any]] = []
            while i < n and isinstance(blocks[i], dict) and str(blocks[i].get("type") or "").lower() == BlockType.FIGURE.value:
                if not blocks[i].get("is_dir_slide"):
                    fig_run.append(blocks[i])
                i += 1
            pair_buf: List[str] = []

            def _flush_pair() -> None:
                if len(pair_buf) == 2:
                    out.append(f'<div class="fig-pair">{pair_buf[0]}{pair_buf[1]}</div>')
                elif len(pair_buf) == 1:
                    out.append(pair_buf[0])
                pair_buf.clear()

            for fg in fig_run:
                uri, ratio = _encode_image_data_uri(workspace, fg.get("file", ""), prefer_webp=not for_pdf)
                if not uri:
                    continue
                cap = strip_rich_markup(fg.get("caption") or "课件图示")
                src = str(fg.get("source") or "").strip()
                if src and src not in cap:
                    cap = f"{cap}（{src}）"
                is_full = (
                    str(fg.get("layout") or "").lower() == "full"
                    or str(fg.get("kind") or "").lower() == "aux_image"
                    or ratio > 2.2
                )
                cls = "sn-fig fig-full" if is_full else ("sn-fig fig-narrow" if ratio <= 1.25 else "sn-fig fig-inline")
                fig_html = (
                    f'<figure class="{cls}"><img src="{uri}" alt="{esc(cap)}" loading="lazy">'
                    f"<figcaption>{esc(cap)}</figcaption></figure>"
                )
                if is_full:
                    _flush_pair()
                    out.append(fig_html)
                else:
                    pair_buf.append(fig_html)
                    if len(pair_buf) == 2:
                        _flush_pair()
            _flush_pair()
            continue

        elif btype == BlockType.SVG_DIAGRAM.value:
            svg_code = ""
            if isinstance(blk.get("spec"), dict):
                svg_code = render_svg_diagram(blk["spec"])
            elif isinstance(blk.get("svg"), str):
                svg_code = blk["svg"]
            if svg_code:
                cap = strip_rich_markup(blk.get("caption") or "结构辅助图（非原图）")
                out.append(
                    f'<figure class="sn-fig svg-fig-card">{svg_code}'
                    f"<figcaption>{esc(cap)}</figcaption></figure>"
                )

        elif btype == BlockType.EXERCISE.value:
            ex = blk.get("exercise")
            if isinstance(ex, dict):
                ex_count += 1
                ex_dom = id_alloc.alloc(str(ex.get("id") or f"ex-{kp.get('kp_id', 'kp')}-{ex_count}"), prefix="ex")
                out.append(
                    _render_exercise_card(
                        ex,
                        dom_id=ex_dom,
                        default_num=f"随堂练习 {ex_count}",
                        workspace=workspace,
                        for_pdf=for_pdf,
                        kp_dom_by_id=kp_dom_by_id,
                        placement="kp",
                        chapter_num=chapter_num,
                    )
                )

        elif btype == BlockType.EXERCISE_REF.value:
            refs_html = _render_exercise_refs(blk.get("refs") or [], "大纲点名 · 书本自查题（原题见教材）")
            if refs_html:
                out.append(refs_html)

        i += 1

    # Speaker notes / teacher hints block (first-class v5 feature!)
    tnotes = [str(x).strip() for x in (kp.get("teacher_notes") or []) if str(x).strip()]
    if tnotes:
        t_body = render_rich_block(tnotes)
        out.append(
            '<div class="callout-box callout-teacher">'
            '<div class="callout-head">🎙 讲师备注与课堂提示</div>'
            f'<div class="kp-block-body">{t_body}</div></div>'
        )

    return "\n".join(out), ex_count


# ---------------------------------------------------------------------------
# Unified Stylesheet (Forest-Green StarNote Editorial + MathML + Dark Mode)
# ---------------------------------------------------------------------------

_BASE_CSS = r"""
:root {
  --bg: #ffffff;
  --bg-soft: #f8fafc;
  --bg-card: #ffffff;
  --ink: #1e293b;
  --ink-muted: #64748b;
  --forest: #14532d;
  --forest-mid: #166534;
  --forest-soft: #ecfdf5;
  --forest-border: #bbf7d0;
  --teal: #0f766e;
  --amber: #b45309;
  --amber-bg: #fffbeb;
  --red: #b91c1c;
  --red-bg: #fef2f2;
  --blue: #1d4ed8;
  --blue-bg: #eff6ff;
  --border: #e2e8f0;
  --shadow: 0 2px 10px rgba(15, 23, 42, 0.05);
  --font-sans: 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'Segoe UI', system-ui, sans-serif;
  --font-mono: 'Cascadia Code', 'Consolas', 'JetBrains Mono', monospace;
  --font-math: 'Cambria Math', 'STIX Two Math', 'Latin Modern Math', 'Times New Roman', serif;
  --base-size: 14.5px;
}

body.theme-dark {
  --bg: #0f172a;
  --bg-soft: #1e293b;
  --bg-card: #162032;
  --ink: #e2e8f0;
  --ink-muted: #94a3b8;
  --forest: #4ade80;
  --forest-mid: #22c55e;
  --forest-soft: #06281c;
  --forest-border: #14532d;
  --amber: #fbbf24;
  --amber-bg: #271d0a;
  --red: #f87171;
  --red-bg: #2b1215;
  --blue: #60a5fa;
  --blue-bg: #10203a;
  --border: #334155;
  --shadow: 0 2px 12px rgba(0, 0, 0, 0.35);
}

*, *::before, *::after { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body {
  margin: 0;
  background: var(--bg);
  color: var(--ink);
  font-family: var(--font-sans);
  font-size: var(--base-size);
  line-height: 1.68;
  -webkit-font-smoothing: antialiased;
}

/* Native MathML Core styling */
math {
  font-family: var(--font-math);
  font-size: 1.05em;
  color: inherit;
}
.math-display-wrap {
  margin: 10px 0;
  padding: 8px 12px;
  background: var(--bg-soft);
  border-radius: 6px;
  text-align: center;
  overflow-x: auto;
}

/* Controlled 3-layer emphasis */
strong { color: var(--ink); font-weight: 700; }
.hl-underline {
  text-decoration: none;
  border-bottom: 2px solid #d97706;
  padding-bottom: 0.5px;
  font-weight: 500;
}
.hl-red {
  color: var(--red);
  font-weight: 700;
  background: var(--red-bg);
  padding: 0 3px;
  border-radius: 3px;
}

/* PDF anchor tokens (invisible but searchable by PyMuPDF) */
.pdf-anchor {
  position: relative;
  height: 1px;
  line-height: 1px;
  font-size: 1px;
  color: rgba(255, 255, 255, 0.01);
  overflow: hidden;
  user-select: none;
  pointer-events: none;
}

/* Headings & structural hierarchy */
.chapter-block { margin-bottom: 26px; }
.ch-title {
  margin: 0 0 12px 0;
  padding: 10px 14px;
  font-size: 1.38em;
  font-weight: 700;
  color: var(--forest);
  background: var(--forest-soft);
  border-left: 5px solid var(--forest);
  border-radius: 0 8px 8px 0;
  break-after: avoid;
}
.sec-wrap { margin: 16px 0 18px 0; }
.sec-title {
  margin: 14px 0 10px 0;
  padding-bottom: 5px;
  font-size: 1.15em;
  font-weight: 700;
  color: var(--forest);
  border-bottom: 1.5px solid var(--forest-border);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  break-after: avoid;
}
.kp-wrap {
  margin: 12px 0 16px 0;
  padding: 12px 14px;
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 9px;
  box-shadow: var(--shadow);
}
.kp-title {
  margin: 0 0 8px 0;
  font-size: 1.04em;
  font-weight: 700;
  color: var(--ink);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  break-after: avoid;
}
.kp-subhead {
  margin: 9px 0 4px 0;
  font-size: 0.94em;
  font-weight: 700;
  color: var(--forest);
  display: flex;
  align-items: center;
  gap: 8px;
  break-after: avoid;
}
.body-p { margin: 5px 0; orphans: 3; widows: 3; }
.kp-list, .kp-olist, .kp-plain-list { margin: 5px 0 8px 0; padding-left: 20px; }
.kp-plain-list { list-style: none; padding-left: 6px; }
.kp-list li, .kp-olist li, .kp-plain-list li { margin: 3px 0; }
.sub-idx { font-weight: 700; color: var(--forest); }

/* Badges */
.badge {
  display: inline-block;
  font-size: 0.74em;
  font-weight: 600;
  padding: 1.5px 7px;
  border-radius: 999px;
  line-height: 1.45;
  vertical-align: middle;
}
.badge-core { background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }
.badge-exam { background: var(--forest-soft); color: var(--forest); border: 1px solid var(--forest-border); }
.badge-src { background: var(--bg-soft); color: var(--ink-muted); border: 1px solid var(--border); font-weight: 500; }
.badge-origin-orig { background: #dbeafe; color: #1e40af; border: 1px solid #93c5fd; }
.badge-origin-mock { background: #f3e8ff; color: #6b21a8; border: 1px solid #d8b4fe; }

/* Polymorphic content blocks */
.steps-box {
  background: var(--bg-soft);
  border-left: 3.5px solid var(--forest);
  border-radius: 6px;
  padding: 8px 12px;
  break-inside: avoid;
}
.steps-list { list-style: none; margin: 0; padding: 0; }
.steps-list li { display: flex; align-items: flex-start; gap: 9px; margin: 5px 0; }
.step-num {
  flex: 0 0 20px;
  height: 20px;
  border-radius: 50%;
  background: var(--forest);
  color: #fff;
  font-size: 0.78em;
  font-weight: 700;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  margin-top: 2px;
}
.formula-box {
  margin: 9px 0;
  padding: 9px 13px;
  background: var(--forest-soft);
  border: 1px solid var(--forest-border);
  border-left: 4px solid var(--forest);
  border-radius: 7px;
  break-inside: avoid;
}
.formula-lbl { font-weight: 700; color: var(--forest); font-size: 0.9em; margin-bottom: 4px; }
.formula-box ul { margin: 0; padding-left: 18px; }
.formula-box li { margin: 4px 0; }

.code-block {
  margin: 6px 0;
  background: #0f172a;
  color: #e2e8f0;
  border-radius: 7px;
  padding: 10px 12px;
  overflow-x: auto;
  break-inside: avoid;
}
.code-block pre { margin: 0; font-family: var(--font-mono); font-size: 0.86em; line-height: 1.5; white-space: pre-wrap; word-break: break-word; }
.code-lang { font-size: 0.76em; background: var(--bg-soft); color: var(--ink-muted); padding: 1px 6px; border-radius: 4px; border: 1px solid var(--border); }
.code-lab-fill { color: #fca5a5; font-weight: 700; text-decoration: underline; }
.code-lab-legend { font-size: 0.76em; color: var(--red); font-weight: 600; }
.code-notes { font-size: 0.9em; color: var(--ink-muted); margin-top: 4px; }

.tbl-title { font-weight: 700; color: var(--forest); font-size: 0.92em; margin: 8px 0 4px 0; break-after: avoid; }
.tbl-wrap { overflow-x: auto; margin: 6px 0 10px 0; break-inside: avoid; }
.sn-table { width: 100%; border-collapse: collapse; font-size: 0.9em; }
.sn-table th {
  background: #14532d;
  color: #fff;
  text-align: left;
  padding: 6px 9px;
  font-weight: 700;
  border: 1px solid #166534;
}
.sn-table td { padding: 6px 9px; border: 1px solid var(--border); vertical-align: top; }
.sn-table tbody tr:nth-child(even) { background: var(--bg-soft); }

.ex-box {
  margin: 8px 0;
  padding: 8px 12px;
  background: var(--blue-bg);
  border-left: 3.5px solid var(--blue);
  border-radius: 6px;
  break-inside: avoid;
}
.ex-title { font-weight: 700; color: var(--blue); font-size: 0.9em; margin-bottom: 3px; }

.warn-box {
  margin: 9px 0;
  padding: 8px 12px;
  background: var(--red-bg);
  border-left: 3.5px solid var(--red);
  border-radius: 6px;
  break-inside: avoid;
}
.warn-lbl { font-weight: 700; color: var(--red); font-size: 0.9em; margin-bottom: 3px; }
.warn-ul { margin: 0; padding-left: 18px; }

.callout-box {
  margin: 9px 0;
  padding: 9px 12px;
  border-radius: 7px;
  border-left: 4px solid var(--forest);
  background: var(--forest-soft);
  break-inside: avoid;
}
.callout-head { font-weight: 700; font-size: 0.92em; margin-bottom: 4px; color: var(--forest); }
.callout-exam { background: var(--amber-bg); border-left-color: var(--amber); }
.callout-exam .callout-head { color: var(--amber); }
.callout-warn { background: var(--red-bg); border-left-color: var(--red); }
.callout-warn .callout-head { color: var(--red); }
.callout-note { background: var(--blue-bg); border-left-color: var(--blue); }
.callout-note .callout-head { color: var(--blue); }
.callout-teacher { background: #f0fdfa; border-left-color: #0f766e; border: 1px solid #99f6e4; border-left-width: 4px; }
.callout-teacher .callout-head { color: #0f766e; }
body.theme-dark .callout-teacher { background: #0a2422; border-color: #115e59; }
body.theme-dark .callout-teacher .callout-head { color: #5eead4; }

/* Figures & Inline SVG Diagrams */
.sn-fig {
  margin: 10px auto;
  text-align: center;
  break-inside: avoid;
}
.sn-fig img {
  max-width: 100%;
  max-height: 360px;
  border-radius: 6px;
  border: 1px solid var(--border);
  object-fit: contain;
}
.fig-narrow img { max-width: 68%; }
.fig-full img { max-width: 100%; max-height: 460px; }
.sn-fig figcaption {
  margin-top: 4px;
  font-size: 0.84em;
  color: var(--ink-muted);
}
.fig-pair {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 10px;
  margin: 10px 0;
  break-inside: avoid;
}
.fig-pair .sn-fig { margin: 0; }
.svg-fig-card {
  padding: 6px;
  background: var(--bg-soft);
  border: 1px solid var(--forest-border);
  border-radius: 10px;
}

/* Exercises & Cross-links */
.ex-card {
  margin: 10px 0;
  padding: 11px 13px;
  background: var(--bg-soft);
  border: 1px solid var(--border);
  border-left: 4px solid #0284c7;
  border-radius: 8px;
  break-inside: avoid;
}
.ex-card[data-origin="mock"] { border-left-color: #7e22ce; }
.ex-hdr {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  margin-bottom: 6px;
}
.ex-num { font-weight: 700; color: var(--forest); }
.ex-options { list-style: none; padding-left: 10px; margin: 6px 0; }
.ex-options li { margin: 3px 0; }
.ex-answer-panel {
  margin-top: 8px;
  padding-top: 7px;
  border-top: 1px dashed var(--border);
}
.ans-tag { font-weight: 700; color: var(--forest); }
.ans-val { font-weight: 700; color: var(--ink); }
.ex-expl-row { margin-top: 5px; font-size: 0.94em; }
.expl-tag { font-weight: 700; color: var(--forest-mid); }
.expl-tag-supp { color: var(--amber); }
.expl-tag-teacher { color: var(--teal); }
.jump-chip {
  display: inline-block;
  font-size: 0.76em;
  padding: 1px 7px;
  border-radius: 999px;
  background: var(--forest-soft);
  color: var(--forest);
  border: 1px solid var(--forest-border);
  text-decoration: none;
  font-weight: 600;
}
.jump-chip:hover { text-decoration: underline; }
.rel-ex-bar {
  margin-top: 8px;
  padding-top: 6px;
  border-top: 1px dotted var(--border);
  font-size: 0.88em;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  align-items: center;
}
.ex-ref-box {
  margin: 8px 0;
  padding: 8px 12px;
  background: var(--amber-bg);
  border-left: 3.5px solid var(--amber);
  border-radius: 6px;
  break-inside: avoid;
}
.ex-ref-head { font-weight: 700; color: var(--amber); font-size: 0.9em; margin-bottom: 4px; }
.ex-ref-list { margin: 0; padding-left: 18px; }

/* Syllabus card & appendix */
.syllabus-card {
  margin: 0 0 12px 0;
  padding: 9px 13px;
  background: var(--amber-bg);
  border: 1px solid #fde68a;
  border-left: 4px solid var(--amber);
  border-radius: 7px;
  font-size: 0.92em;
  break-inside: avoid;
}
.syl-pg {
  display: inline-block;
  font-size: 0.8em;
  font-weight: 700;
  color: var(--forest);
  background: var(--forest-soft);
  padding: 1px 6px;
  border-radius: 4px;
  margin-left: 4px;
  text-decoration: none;
}
"""

_PDF_ONLY_CSS = r"""
@page {
  size: A4 portrait;
  margin: 15mm 14mm 16mm 14mm;
}
body {
  font-size: 10.2pt;
  line-height: 1.56;
  background: #ffffff;
}
.chapter-block { page-break-before: always; break-before: page; }
.chapter-block.is-first-block { page-break-before: auto; break-before: auto; }
.kp-wrap { box-shadow: none; padding: 9px 11px; margin: 8px 0 11px 0; }
.ex-actions, .kp-mastery-bar { display: none !important; }
"""

_WEB_APP_CSS = r"""
.app-shell {
  display: grid;
  grid-template-columns: 280px 1fr;
  min-height: 100vh;
}
.sidebar {
  position: sticky;
  top: 0;
  height: 100vh;
  overflow-y: auto;
  background: var(--bg-soft);
  border-right: 1px solid var(--border);
  padding: 14px 12px 24px 12px;
}
.brand { font-size: 1.08em; font-weight: 800; color: var(--forest); margin-bottom: 4px; }
.brand-sub { font-size: 0.78em; color: var(--ink-muted); margin-bottom: 12px; }
.dash-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 9px 10px;
  margin-bottom: 12px;
  font-size: 0.82em;
}
.dash-stats { display: flex; justify-content: space-between; margin-bottom: 6px; font-weight: 600; }
.prog-track { height: 7px; background: var(--border); border-radius: 99px; overflow: hidden; }
.prog-fill { height: 100%; background: var(--forest); width: 0%; transition: width 0.25s ease; }
.toc-list { list-style: none; padding: 0; margin: 0; font-size: 0.86em; }
.toc-ch { margin: 8px 0 3px 0; font-weight: 700; }
.toc-ch > a { color: var(--forest); text-decoration: none; display: block; padding: 3px 6px; border-radius: 5px; }
.toc-sec { list-style: none; padding-left: 12px; margin: 2px 0; }
.toc-sec a { color: var(--ink); text-decoration: none; display: block; padding: 2px 6px; border-radius: 4px; }
.toc-kp { list-style: none; padding-left: 12px; margin: 1px 0; font-size: 0.92em; }
.toc-kp a { color: var(--ink-muted); }
.toc-list a:hover { background: var(--forest-soft); color: var(--forest); }

.main-pane { display: flex; flex-direction: column; min-width: 0; }
.topbar {
  position: sticky;
  top: 0;
  z-index: 40;
  background: var(--bg);
  border-bottom: 1px solid var(--border);
  padding: 10px 18px;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
}
.search-input {
  flex: 1 1 200px;
  min-width: 160px;
  padding: 6px 10px;
  border: 1px solid var(--border);
  border-radius: 7px;
  background: var(--bg-soft);
  color: var(--ink);
  font-size: 0.9em;
}
.filter-sel, .tool-btn {
  padding: 6px 10px;
  border: 1px solid var(--border);
  border-radius: 7px;
  background: var(--bg-soft);
  color: var(--ink);
  font-size: 0.85em;
  cursor: pointer;
}
.tool-btn.active {
  background: var(--forest);
  color: #fff;
  border-color: var(--forest);
}
.content-wrap {
  max-width: 920px;
  width: 100%;
  margin: 0 auto;
  padding: 18px 22px 64px 22px;
}

/* Interactive Mastery & Blind Quiz Mode */
.kp-mastery-bar {
  margin-left: auto;
  display: inline-flex;
  gap: 5px;
}
.btn-kp-state {
  font-size: 0.75em;
  padding: 2px 8px;
  border-radius: 999px;
  border: 1px solid var(--border);
  background: var(--bg-soft);
  color: var(--ink-muted);
  cursor: pointer;
}
.btn-kp-state.is-mastered { background: #dcfce7; color: #166534; border-color: #86efac; font-weight: 700; }
.btn-kp-state.is-review { background: #fef3c7; color: #92400e; border-color: #fcd34d; font-weight: 700; }

.ex-actions {
  margin-top: 8px;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}
.btn-toggle-ans, .btn-grade {
  font-size: 0.82em;
  padding: 4px 10px;
  border-radius: 6px;
  border: 1px solid var(--border);
  background: var(--bg-card);
  color: var(--ink);
  cursor: pointer;
}
.btn-grade-ok.is-active { background: #16a34a; color: #fff; border-color: #16a34a; }
.btn-grade-wrong.is-active { background: #dc2626; color: #fff; border-color: #dc2626; }
.ex-card.state-wrong { border-color: #fca5a5; box-shadow: 0 0 0 1px #fca5a5; }
.ex-card.state-mastered { border-color: #86efac; }

/* Blind quiz mode hides answers unless revealed */
body.is-blind-mode .ex-answer-panel { display: none; }
body.is-blind-mode .ex-card.ans-revealed .ex-answer-panel { display: block; }
.ex-card.ans-hidden .ex-answer-panel { display: none; }

.nav-unit.kbd-focus { outline: 2.5px solid var(--forest); outline-offset: 2px; }
.is-filtered-out { display: none !important; }
.kbd-hint { font-size: 0.76em; color: var(--ink-muted); margin-left: auto; }

@media (max-width: 900px) {
  .app-shell { grid-template-columns: 1fr; }
  .sidebar { position: static; height: auto; border-right: none; border-bottom: 1px solid var(--border); }
}
@media print {
  .sidebar, .topbar, .ex-actions, .kp-mastery-bar { display: none !important; }
  .app-shell { display: block; }
  .content-wrap { max-width: 100%; padding: 0; }
  body.is-blind-mode .ex-answer-panel { display: block !important; }
}
"""

_WEB_APP_JS_TEMPLATE = r"""
(function() {
  const STORE_KEY = __STORE_KEY__;
  let state = { kp: {}, ex: {}, blind: false, dark: false };
  try {
    const saved = localStorage.getItem(STORE_KEY);
    if (saved) state = Object.assign(state, JSON.parse(saved));
  } catch (e) {}

  function persist() {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (e) {}
  }

  function applyTheme() {
    document.body.classList.toggle('theme-dark', !!state.dark);
    const btn = document.getElementById('btn-theme');
    if (btn) btn.textContent = state.dark ? '☀ 浅色' : '🌙 暗色';
  }

  function applyBlind() {
    document.body.classList.toggle('is-blind-mode', !!state.blind);
    const btn = document.getElementById('btn-blind');
    if (btn) {
      btn.classList.toggle('active', !!state.blind);
      btn.textContent = state.blind ? '🎯 盲测中(已隐藏答案)' : '🎯 盲测刷题模式';
    }
  }

  function refreshProgressUI() {
    const kpBtns = document.querySelectorAll('[data-kp-mastery]');
    let kpDone = 0;
    kpBtns.forEach(btn => {
      const id = btn.getAttribute('data-kp-mastery');
      const st = state.kp[id] || 'unseen';
      btn.classList.toggle('is-mastered', st === 'mastered');
      btn.classList.toggle('is-review', st === 'review');
      btn.textContent = st === 'mastered' ? '✓ 已掌握' : (st === 'review' ? '⚑ 待复习' : '○ 标记掌握');
      if (st === 'mastered') kpDone++;
    });

    const exCards = document.querySelectorAll('.ex-card[data-ex-id]');
    let exDone = 0, exWrong = 0;
    exCards.forEach(card => {
      const id = card.getAttribute('data-ex-id');
      const st = state.ex[id] || 'unseen';
      card.classList.toggle('state-mastered', st === 'mastered');
      card.classList.toggle('state-wrong', st === 'wrong');
      card.querySelectorAll('[data-grade-ex]').forEach(b => {
        b.classList.toggle('is-active', b.getAttribute('data-state') === st);
      });
      if (st === 'mastered') exDone++;
      if (st === 'wrong') exWrong++;
    });

    const total = kpBtns.length + exCards.length;
    const done = kpDone + exDone;
    const pct = total ? Math.round((done / total) * 100) : 0;
    const statEl = document.getElementById('dash-stat-text');
    const wrongEl = document.getElementById('dash-wrong-count');
    const barEl = document.getElementById('dash-prog-fill');
    if (statEl) statEl.textContent = `进度 ${done}/${total} (${pct}%)`;
    if (wrongEl) wrongEl.textContent = `错题 ${exWrong}`;
    if (barEl) barEl.style.width = pct + '%';
  }

  function applyFilters() {
    const q = (document.getElementById('inp-search')?.value || '').trim().toLowerCase();
    const chVal = document.getElementById('sel-chapter')?.value || 'all';
    const lvlVal = document.getElementById('sel-level')?.value || 'all';
    const origVal = document.getElementById('sel-origin')?.value || 'all';
    const statusVal = document.getElementById('sel-status')?.value || 'all';

    document.querySelectorAll('.chapter-block[data-ch]').forEach(chEl => {
      const chMatch = (chVal === 'all') || (chEl.getAttribute('data-ch') === chVal);
      chEl.classList.toggle('is-filtered-out', !chMatch);
    });

    document.querySelectorAll('.kp-wrap[data-kp-id]').forEach(kpEl => {
      const kpId = kpEl.getAttribute('data-kp-id');
      const kpLvl = kpEl.getAttribute('data-exam-level') || '';
      const txt = kpEl.textContent.toLowerCase();
      let show = true;
      if (q && !txt.includes(q)) show = false;
      if (lvlVal === 'core' && kpLvl !== 'core') show = false;
      if (lvlVal === 'exam' && kpLvl !== 'core' && kpLvl !== 'exam') show = false;
      if (statusVal === 'unmastered' && state.kp[kpId] === 'mastered') show = false;
      if (statusVal === 'wrong') {
        const hasWrongChild = Array.from(kpEl.querySelectorAll('.ex-card[data-ex-id]')).some(
          c => state.ex[c.getAttribute('data-ex-id')] === 'wrong'
        );
        if (!hasWrongChild) show = false;
      }
      if (origVal !== 'all') {
        const hasMatchEx = Array.from(kpEl.querySelectorAll('.ex-card[data-origin]')).some(
          c => c.getAttribute('data-origin') === origVal
        );
        if (!hasMatchEx) show = false;
      }
      kpEl.classList.toggle('is-filtered-out', !show);
    });

    document.querySelectorAll('.ex-card[data-ex-id]').forEach(card => {
      const exId = card.getAttribute('data-ex-id');
      const orig = card.getAttribute('data-origin') || '';
      const st = state.ex[exId] || 'unseen';
      const txt = card.textContent.toLowerCase();
      let show = true;
      if (q && !txt.includes(q)) show = false;
      if (origVal !== 'all' && orig !== origVal) show = false;
      if (statusVal === 'wrong' && st !== 'wrong') show = false;
      if (statusVal === 'unmastered' && st === 'mastered') show = false;
      card.classList.toggle('is-filtered-out', !show);
    });
  }

  // Event delegation for buttons
  document.addEventListener('click', function(ev) {
    const t = ev.target.closest('button');
    if (!t) return;
    if (t.hasAttribute('data-kp-mastery')) {
      const id = t.getAttribute('data-kp-mastery');
      const cur = state.kp[id] || 'unseen';
      state.kp[id] = cur === 'unseen' ? 'mastered' : (cur === 'mastered' ? 'review' : 'unseen');
      persist(); refreshProgressUI(); applyFilters();
    } else if (t.hasAttribute('data-toggle-ex')) {
      const id = t.getAttribute('data-toggle-ex');
      const card = document.getElementById(id);
      if (card) {
        if (document.body.classList.contains('is-blind-mode')) {
          card.classList.toggle('ans-revealed');
        } else {
          card.classList.toggle('ans-hidden');
        }
      }
    } else if (t.hasAttribute('data-grade-ex')) {
      const id = t.getAttribute('data-grade-ex');
      const nextSt = t.getAttribute('data-state');
      state.ex[id] = (state.ex[id] === nextSt) ? 'unseen' : nextSt;
      persist(); refreshProgressUI(); applyFilters();
    } else if (t.id === 'btn-blind') {
      state.blind = !state.blind;
      persist(); applyBlind();
    } else if (t.id === 'btn-theme') {
      state.dark = !state.dark;
      persist(); applyTheme();
    } else if (t.id === 'btn-export-progress') {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'starnote_v5_progress.json';
      a.click();
    }
  });

  ['inp-search', 'sel-chapter', 'sel-level', 'sel-origin', 'sel-status'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.addEventListener(id === 'inp-search' ? 'input' : 'change', applyFilters);
  });

  // Keyboard shortcuts: j / k next/prev, Space toggle answer, / focus search, Escape blur
  let focusIdx = -1;
  document.addEventListener('keydown', function(ev) {
    const tag = (ev.target && ev.target.tagName || '').toLowerCase();
    const typing = tag === 'input' || tag === 'textarea' || tag === 'select';
    if (ev.key === '/' && !typing) {
      ev.preventDefault();
      const s = document.getElementById('inp-search');
      if (s) s.focus();
      return;
    }
    if (ev.key === 'Escape' && typing) {
      ev.target.blur();
      return;
    }
    if (typing) return;
    const units = Array.from(document.querySelectorAll('.nav-unit')).filter(u => !u.classList.contains('is-filtered-out') && u.offsetParent !== null);
    if (!units.length) return;
    if (ev.key === 'j' || ev.key === 'k') {
      ev.preventDefault();
      units.forEach(u => u.classList.remove('kbd-focus'));
      focusIdx = ev.key === 'j' ? Math.min(units.length - 1, focusIdx + 1) : Math.max(0, focusIdx - 1);
      const cur = units[focusIdx];
      cur.classList.add('kbd-focus');
      cur.scrollIntoView({ behavior: 'smooth', block: 'center' });
    } else if (ev.key === ' ' && focusIdx >= 0 && focusIdx < units.length) {
      const cur = units[focusIdx];
      if (cur.classList.contains('ex-card')) {
        ev.preventDefault();
        if (document.body.classList.contains('is-blind-mode')) {
          cur.classList.toggle('ans-revealed');
        } else {
          cur.classList.toggle('ans-hidden');
        }
      }
    }
  });

  applyTheme();
  applyBlind();
  refreshProgressUI();
})();
"""


def build_v5_html_document(
    chapters: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
    workspace: Path,
    for_pdf: bool = True,
    outline_depth: str = "auto",
    include_appendix: bool = True,
) -> Dict[str, Any]:
    """Build complete HTML document + outline_spec for either Portrait A4 PDF or Interactive Offline Web."""
    id_alloc = _IdAllocator()
    course_name = str(cfg.get("course_name") or "课程复习笔记").strip()
    subtitle = str(cfg.get("subtitle") or "StarNote v5 · MathML · 矢量图 · 教练合一").strip()

    # Pass A: pre-allocate unique DOM IDs for all chapters, sections, KPs, and end-of-chapter exercises
    ch_dom_ids: Dict[int, str] = {}
    sec_dom_ids: Dict[Tuple[int, int], str] = {}
    kp_dom_ids: Dict[Tuple[int, int, int], str] = {}
    kp_dom_by_id: Dict[str, str] = {}
    sec_dom_by_id: Dict[str, str] = {}
    ex_dom_ids: Dict[Tuple[int, int], str] = {}
    kp_backlinks: Dict[str, List[Tuple[str, str]]] = {}

    for ci, ch in enumerate(chapters):
        cnum = ch.get("chapter_num", ci + 1)
        ch_dom_ids[ci] = id_alloc.alloc(f"ch-{cnum}", prefix="ch")
        for si, sec in enumerate(ch.get("sections") or []):
            sid = str(sec.get("sec_id") or f"{cnum}.{si + 1}").strip()
            sdom = id_alloc.alloc(f"sec-{_slug(sid)}", prefix="sec")
            sec_dom_ids[(ci, si)] = sdom
            sec_dom_by_id.setdefault(sid, sdom)
            for ki, kp in enumerate(sec.get("knowledge_points") or []):
                kid = str(kp.get("kp_id") or f"{sid}.{ki + 1}").strip()
                kdom = id_alloc.alloc(f"kp-{_slug(kid)}", prefix="kp")
                kp_dom_ids[(ci, si, ki)] = kdom
                kp_dom_by_id.setdefault(kid, kdom)
        for mi, mex in enumerate(ch.get("mock_exercises") or []):
            if not isinstance(mex, dict):
                continue
            edom = id_alloc.alloc(str(mex.get("id") or f"ex-ch{cnum}-{mi + 1}"), prefix="ex")
            ex_dom_ids[(ci, mi)] = edom
            elbl = str(mex.get("number") or f"第{cnum}章 练习{mi + 1}").strip()
            rkp = mex.get("related_kp")
            rlist = [rkp] if isinstance(rkp, str) and rkp.strip() else (
                [str(x).strip() for x in rkp if str(x).strip()] if isinstance(rkp, list) else []
            )
            for rk in rlist:
                kp_backlinks.setdefault(rk, []).append((edom, elbl))

    outline_spec: List[Dict[str, Any]] = []
    toc_tree: List[Dict[str, Any]] = []
    body_sections: List[str] = []

    for ci, ch in enumerate(chapters):
        cnum = ch.get("chapter_num", ci + 1)
        ch_dom = ch_dom_ids[ci]
        ch_heading = format_chapter_heading(cnum, str(ch.get("chapter_title") or ""))
        outline_spec.append({"level": 1, "title": ch_heading, "token": ch_dom, "match": ch_heading})
        toc_ch: Dict[str, Any] = {"id": ch_dom, "title": ch_heading, "num": cnum, "children": []}

        ch_parts: List[str] = [
            _anchor_div(ch_dom) if for_pdf else "",
            f'<h1 class="ch-title">{esc(ch_heading)}</h1>',
        ]

        # Optional syllabus card
        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and any(sc.get(k) for k in ("core", "exam", "named")):
            sc_lines = []
            if sc.get("core"):
                sc_lines.append(f'<div><strong>★ 核心重点：</strong>{esc("；".join(sc["core"]))}</div>')
            if sc.get("exam"):
                sc_lines.append(f'<div><strong>考纲要求：</strong>{esc("；".join(sc["exam"]))}</div>')
            if sc.get("named"):
                sc_lines.append(f'<div><strong>点名习题：</strong>{esc("；".join(sc["named"]))}</div>')
            ch_parts.append(
                f'<div class="syllabus-card"><div><strong>{esc(sc.get("title") or "本章考纲要点")}</strong></div>'
                f'{"".join(sc_lines)}</div>'
            )

        ch_refs_html = _render_exercise_refs(ch.get("exercise_refs") or [], "本章大纲点名 · 书本自查题")
        if ch_refs_html:
            ch_parts.append(ch_refs_html)

        for si, sec in enumerate(ch.get("sections") or []):
            sdom = sec_dom_ids[(ci, si)]
            sid = str(sec.get("sec_id") or "").strip()
            stitle_clean = strip_rich_markup(sec.get("sec_title") or "")
            stitle_full = f"{sid} {stitle_clean}".strip()
            slvl = str(sec.get("exam_level") or "").strip().lower()
            score = slvl == "core"

            outline_spec.append({
                "level": 2,
                "title": ("★ " if score else "") + stitle_full,
                "token": sdom,
                "match": stitle_full,
            })
            toc_sec: Dict[str, Any] = {"id": sdom, "title": ("★ " if score else "") + stitle_full, "children": []}

            s_badges = ""
            if score:
                s_badges += '<span class="badge badge-core">★ 考纲核心</span>'
            elif slvl == "exam":
                s_badges += '<span class="badge badge-exam">考纲考点</span>'

            sec_parts: List[str] = [
                _anchor_div(sdom) if for_pdf else "",
                f'<h2 class="sec-title"><span>{esc(stitle_full)}</span>{s_badges}</h2>',
            ]
            if sec.get("summary"):
                sec_parts.append(f'<div class="kp-lead">{render_rich_block(sec["summary"])}</div>')

            kps = sec.get("knowledge_points") or []
            for ki, kp in enumerate(kps):
                kdom = kp_dom_ids[(ci, si, ki)]
                raw_kid = str(kp.get("kp_id") or "").strip()
                ktitle_clean = strip_rich_markup(kp.get("kp_title") or "")
                ktitle_base = f"{raw_kid} {ktitle_clean}".strip()
                klvl = str(kp.get("exam_level") or "").strip().lower()
                kcore = klvl == "core"

                emit_l3 = (outline_depth == "3") or (
                    outline_depth == "auto" and (len(kps) > 1 or ktitle_clean != stitle_clean)
                )
                if emit_l3:
                    outline_spec.append({
                        "level": 3,
                        "title": ("★ " if kcore else "") + ktitle_base,
                        "token": kdom,
                        "match": ktitle_base,
                    })
                    toc_sec["children"].append({"id": kdom, "title": ("★ " if kcore else "") + ktitle_base})

                k_badges = ""
                if kcore:
                    k_badges += '<span class="badge badge-core">★ 考纲核心</span>'
                elif klvl == "exam":
                    k_badges += '<span class="badge badge-exam">考纲考点</span>'
                for ne in kp.get("named_exercises") or []:
                    if str(ne).strip():
                        k_badges += f'<span class="badge badge-origin-orig">{esc(ne)}</span>'
                k_badges += _format_source_pill(kp.get("ppt_source"), kp.get("source_slides"))

                kp_mastery_ui = ""
                if not for_pdf:
                    kp_mastery_ui = (
                        f'<span class="kp-mastery-bar">'
                        f'<button type="button" class="btn-kp-state" data-kp-mastery="{esc(kdom)}">○ 标记掌握</button>'
                        f"</span>"
                    )

                kp_inner_html, _ = _render_kp_blocks(
                    kp,
                    workspace=workspace,
                    for_pdf=for_pdf,
                    id_alloc=id_alloc,
                    kp_dom_by_id=kp_dom_by_id,
                    chapter_num=int(cnum),
                )

                # Backlink chips to cross-chapter or end-of-chapter exercises referencing this KP
                backlinks = kp_backlinks.get(raw_kid, [])
                if backlinks:
                    chips = " ".join(
                        f'<a class="jump-chip" href="#{esc(edom)}">{esc(elbl)}</a>'
                        for edom, elbl in backlinks
                    )
                    kp_inner_html += f'\n<div class="rel-ex-bar"><span>📎 对应练习：</span>{chips}</div>'

                sec_parts.append(
                    f'<article class="kp-wrap nav-unit" id="{esc(kdom)}" data-kp-id="{esc(kdom)}" '
                    f'data-exam-level="{esc(klvl)}" data-ch="{cnum}" tabindex="-1">'
                    + (_anchor_div(kdom) if for_pdf else "")
                    + f'<h3 class="kp-title"><span>{esc(ktitle_base)}</span>{k_badges}{kp_mastery_ui}</h3>'
                    + kp_inner_html
                    + "</article>"
                )

            # Section-level exercises
            for sex_i, sex in enumerate(sec.get("exercises") or [], 1):
                if not isinstance(sex, dict):
                    continue
                s_edom = id_alloc.alloc(str(sex.get("id") or f"ex-sec-{_slug(sid)}-{sex_i}"), prefix="ex")
                sec_parts.append(
                    _render_exercise_card(
                        sex,
                        dom_id=s_edom,
                        default_num=f"本节巩固 {sex_i}",
                        workspace=workspace,
                        for_pdf=for_pdf,
                        kp_dom_by_id=kp_dom_by_id,
                        placement="section",
                        chapter_num=int(cnum),
                    )
                )
            s_refs_html = _render_exercise_refs(sec.get("exercise_refs") or [], "本节大纲点名 · 书本自查题")
            if s_refs_html:
                sec_parts.append(s_refs_html)

            ch_parts.append(f'<div class="sec-wrap" id="{esc(sdom)}">' + "\n".join(sec_parts) + "</div>")
            toc_ch["children"].append(toc_sec)

        # Chapter-end consolidated / mock exercises
        mock_exs = ch.get("mock_exercises") or []
        if mock_exs:
            ex_sec_dom = id_alloc.alloc(f"ex-ch-{cnum}", prefix="exsec")
            ex_sec_title = str(ch.get("exercises_title") or f"本章原题与巩固题库（{len(mock_exs)} 题）").strip()
            outline_spec.append({"level": 2, "title": ex_sec_title, "token": ex_sec_dom, "match": ex_sec_title})
            toc_ch["children"].append({"id": ex_sec_dom, "title": ex_sec_title, "children": []})
            ex_cards = []
            for mi, mex in enumerate(mock_exs):
                if not isinstance(mex, dict):
                    continue
                edom = ex_dom_ids[(ci, mi)]
                ex_cards.append(
                    _render_exercise_card(
                        mex,
                        dom_id=edom,
                        default_num=f"章末练习 {mi + 1}",
                        workspace=workspace,
                        for_pdf=for_pdf,
                        kp_dom_by_id=kp_dom_by_id,
                        placement="chapter",
                        chapter_num=int(cnum),
                    )
                )
            ch_parts.append(
                f'<div class="sec-wrap" id="{esc(ex_sec_dom)}">'
                + (_anchor_div(ex_sec_dom) if for_pdf else "")
                + f'<h2 class="sec-title"><span>{esc(ex_sec_title)}</span></h2>'
                + "\n".join(ex_cards)
                + "</div>"
            )

        first_cls = " is-first-block" if ci == 0 else ""
        body_sections.append(
            f'<section class="chapter-block{first_cls}" id="{esc(ch_dom)}" data-ch="{cnum}">'
            + "\n".join(ch_parts)
            + "</section>"
        )
        toc_tree.append(toc_ch)

    # Syllabus Appendix (with two-pass [[PG:...]] page numbers in PDF!)
    app = cfg.get("appendix") if include_appendix and isinstance(cfg.get("appendix"), dict) else {}
    has_app = any(app.get(k) for k in ("syllabus_outline", "comparisons", "commands", "terms", "checklist"))
    if has_app:
        app_dom = id_alloc.alloc("syllabus-appendix", prefix="app")
        app_title = str(app.get("title") or "复习大纲专题（含页码索引与快跳）").strip()
        outline_spec.append({"level": 1, "title": f"★ {app_title}", "token": app_dom, "match": app_title})
        app_toc: Dict[str, Any] = {"id": app_dom, "title": f"★ {app_title}", "num": "app", "children": []}
        app_parts = [
            _anchor_div(app_dom) if for_pdf else "",
            f'<h1 class="ch-title">★ {esc(app_title)}</h1>',
        ]
        if app.get("intro"):
            app_parts.append(f'<p class="body-p">{render_rich_inline(app["intro"])}</p>')

        if app.get("syllabus_outline"):
            syl_dom = id_alloc.alloc("app-syllabus-outline", prefix="app")
            outline_spec.append({"level": 2, "title": "复习大纲正文与页码索引", "token": syl_dom, "match": "复习大纲正文与页码索引"})
            app_toc["children"].append({"id": syl_dom, "title": "复习大纲正文与页码索引", "children": []})
            app_parts.append(
                f'<div class="sec-wrap" id="{esc(syl_dom)}">'
                + (_anchor_div(syl_dom) if for_pdf else "")
                + '<h2 class="sec-title">复习大纲正文与页码索引</h2>'
            )
            for grp in app["syllabus_outline"]:
                if not isinstance(grp, dict):
                    continue
                g_rows = []
                for it in grp.get("items") or []:
                    if not isinstance(it, dict):
                        continue
                    tgt_html_parts = []
                    for t in it.get("targets") or []:
                        if not isinstance(t, dict):
                            continue
                        ref = str(t.get("ref") or "").strip()
                        lbl = str(t.get("label") or ref).strip()
                        dom_tgt = kp_dom_by_id.get(ref) or sec_dom_by_id.get(ref)
                        if dom_tgt:
                            pg_badge = f" P.[[PG:{dom_tgt}]]" if for_pdf else ""
                            tgt_html_parts.append(f'<a class="syl-pg" href="#{esc(dom_tgt)}">{esc(lbl)}{pg_badge}</a>')
                        elif lbl:
                            tgt_html_parts.append(esc(lbl))
                    g_rows.append([
                        esc(it.get("num") or ""),
                        render_rich_inline(it.get("text") or ""),
                        " ".join(tgt_html_parts) or "—",
                    ])
                if g_rows:
                    trs = "".join(f"<tr><td>{r[0]}</td><td>{r[1]}</td><td>{r[2]}</td></tr>" for r in g_rows)
                    g_head = strip_rich_markup(grp.get("chapter") or "")
                    if g_head:
                        app_parts.append(f'<div class="tbl-title">{esc(g_head)}</div>')
                    app_parts.append(
                        '<div class="tbl-wrap"><table class="sn-table">'
                        "<thead><tr><th>序号</th><th>大纲考点</th><th>精准定位</th></tr></thead>"
                        f"<tbody>{trs}</tbody></table></div>"
                    )
            app_parts.append("</div>")

        if app.get("comparisons"):
            cmp_dom = id_alloc.alloc("app-comparisons", prefix="app")
            outline_spec.append({"level": 2, "title": "跨章横向归纳比较", "token": cmp_dom, "match": "跨章横向归纳比较"})
            app_toc["children"].append({"id": cmp_dom, "title": "跨章横向归纳比较", "children": []})
            app_parts.append(f'<div class="sec-wrap" id="{esc(cmp_dom)}">{_anchor_div(cmp_dom) if for_pdf else ""}<h2 class="sec-title">跨章横向归纳比较</h2>')
            for comp in app["comparisons"]:
                if isinstance(comp, dict) and comp.get("headers"):
                    app_parts.append(_render_table(comp["headers"], comp.get("rows") or [], title=str(comp.get("title") or "")))
            app_parts.append("</div>")

        if app.get("commands"):
            cmd_dom = id_alloc.alloc("app-commands", prefix="app")
            outline_spec.append({"level": 2, "title": "核心命令与参数速查", "token": cmd_dom, "match": "核心命令与参数速查"})
            app_toc["children"].append({"id": cmd_dom, "title": "核心命令与参数速查", "children": []})
            c_rows = [
                [c.get("category", ""), c.get("command", ""), c.get("usage", "")]
                for c in app["commands"]
                if isinstance(c, dict)
            ]
            app_parts.append(
                f'<div class="sec-wrap" id="{esc(cmd_dom)}">{_anchor_div(cmd_dom) if for_pdf else ""}'
                f'<h2 class="sec-title">核心命令与参数速查</h2>'
                + _render_table(["分类", "命令 / 语法", "用途与关键参数"], c_rows)
                + "</div>"
            )

        if app.get("terms"):
            tm_dom = id_alloc.alloc("app-terms", prefix="app")
            outline_spec.append({"level": 2, "title": "核心术语表", "token": tm_dom, "match": "核心术语表"})
            app_toc["children"].append({"id": tm_dom, "title": "核心术语表", "children": []})
            t_rows = [
                [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", "")]
                for t in app["terms"]
                if isinstance(t, dict)
            ]
            app_parts.append(
                f'<div class="sec-wrap" id="{esc(tm_dom)}">{_anchor_div(tm_dom) if for_pdf else ""}'
                f'<h2 class="sec-title">核心术语表</h2>'
                + _render_table(["术语", "全称 / 缩写", "核心释义"], t_rows)
                + "</div>"
            )

        body_sections.append(
            f'<section class="chapter-block" id="{esc(app_dom)}" data-ch="app">' + "\n".join(app_parts) + "</section>"
        )
        toc_tree.append(app_toc)

    main_html = "\n".join(body_sections)

    if for_pdf:
        full_html = (
            "<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n"
            "<meta charset=\"utf-8\">\n"
            f"<title>{esc(course_name)}</title>\n"
            f"<style>{_BASE_CSS}\n{_PDF_ONLY_CSS}</style>\n"
            "</head>\n<body>\n"
            f"<main class=\"pdf-main\">{main_html}</main>\n"
            "</body>\n</html>\n"
        )
    else:
        # Build interactive sidebar TOC + filter controls
        toc_lis: List[str] = []
        ch_opts = ['<option value="all">全部章节</option>']
        for tch in toc_tree:
            sec_lis = []
            for tsec in tch["children"]:
                kp_lis = "".join(
                    f'<li><a href="#{esc(tkp["id"])}">{esc(tkp["title"])}</a></li>'
                    for tkp in tsec.get("children") or []
                )
                kp_ul = f'<ul class="toc-kp">{kp_lis}</ul>' if kp_lis else ""
                sec_lis.append(f'<li><a href="#{esc(tsec["id"])}">{esc(tsec["title"])}</a>{kp_ul}</li>')
            sec_ul = f'<ul class="toc-sec">{"".join(sec_lis)}</ul>' if sec_lis else ""
            toc_lis.append(f'<li class="toc-ch"><a href="#{esc(tch["id"])}">{esc(tch["title"])}</a>{sec_ul}</li>')
            ch_opts.append(f'<option value="{esc(tch["num"])}">{esc(tch["title"])}</option>')

        course_hash = hashlib.sha1(course_name.encode("utf-8")).hexdigest()[:10]
        store_key = json.dumps(f"starnote_v5_{course_hash}")
        app_js = _WEB_APP_JS_TEMPLATE.replace("__STORE_KEY__", store_key)

        full_html = (
            "<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n"
            "<meta charset=\"utf-8\">\n"
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
            f"<title>{esc(course_name)} · StarNote v5 离线刷题版</title>\n"
            f"<style>{_BASE_CSS}\n{_WEB_APP_CSS}</style>\n"
            "</head>\n<body>\n"
            '<div class="app-shell">\n'
            '<aside class="sidebar">\n'
            f'  <div class="brand">{esc(course_name)}</div>\n'
            f'  <div class="brand-sub">{esc(subtitle)}</div>\n'
            '  <div class="dash-card">\n'
            '    <div class="dash-stats"><span id="dash-stat-text">进度 0/0 (0%)</span><span id="dash-wrong-count">错题 0</span></div>\n'
            '    <div class="prog-track"><div class="prog-fill" id="dash-prog-fill"></div></div>\n'
            '  </div>\n'
            f'  <nav aria-label="课程目录"><ul class="toc-list">{"".join(toc_lis)}</ul></nav>\n'
            "</aside>\n"
            '<div class="main-pane">\n'
            '  <header class="topbar">\n'
            '    <input id="inp-search" class="search-input" type="search" placeholder="全书实时搜索（快捷键 /）..." aria-label="搜索知识点与习题">\n'
            f'    <select id="sel-chapter" class="filter-sel" aria-label="按章节筛选">{"".join(ch_opts)}</select>\n'
            '    <select id="sel-level" class="filter-sel" aria-label="按考纲等级筛选">\n'
            '      <option value="all">全部考点</option>\n'
            '      <option value="core">★ 仅看核心重点</option>\n'
            '      <option value="exam">考纲考点(含核心)</option>\n'
            '    </select>\n'
            '    <select id="sel-origin" class="filter-sel" aria-label="按题目身份筛选">\n'
            '      <option value="all">全部内容</option>\n'
            '      <option value="original">仅看【原题】</option>\n'
            '      <option value="mock">仅看【模拟题】</option>\n'
            '    </select>\n'
            '    <select id="sel-status" class="filter-sel" aria-label="按掌握状态筛选">\n'
            '      <option value="all">全部状态</option>\n'
            '      <option value="unmastered">仅看未掌握</option>\n'
            '      <option value="wrong">仅看错题本</option>\n'
            '    </select>\n'
            '    <button type="button" id="btn-blind" class="tool-btn">🎯 盲测刷题模式</button>\n'
            '    <button type="button" id="btn-theme" class="tool-btn">🌙 暗色</button>\n'
            '    <button type="button" id="btn-export-progress" class="tool-btn">💾 导出进度</button>\n'
            '    <span class="kbd-hint">j/k 切换 · Space 显隐答案 · / 搜索</span>\n'
            '  </header>\n'
            f'  <main class="content-wrap">{main_html}</main>\n'
            "</div>\n</div>\n"
            f"<script>\n{app_js}\n</script>\n"
            "</body>\n</html>\n"
        )

    return {
        "html": full_html,
        "outline_spec": outline_spec,
        "toc_tree": toc_tree,
    }


def export_web_app(
    chapters: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
    workspace: Path,
    out_html: Path,
    outline_depth: str = "auto",
    include_appendix: bool = True,
) -> Path:
    """Export standalone self-contained offline interactive HTML study web app."""
    built = build_v5_html_document(
        chapters=chapters,
        cfg=cfg,
        workspace=workspace,
        for_pdf=False,
        outline_depth=outline_depth,
        include_appendix=include_appendix,
    )
    out_html = Path(out_html).resolve()
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(built["html"], encoding="utf-8")
    return out_html
