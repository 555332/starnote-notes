#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified HTML/Web & PDF-HTML renderer for course ppt v6:
- First-class Knowledge-to-Code Interleaving (continuous visual thread in Web & PDF):
  1) Inline paired `code` inside `mechanism[i]` and `steps[i]`
  2) `kp.code` as str | dict | list[dict|str] anchored via `after` (`mechanism:0`, `steps:1`, etc.)
  3) Ordered `kp.blocks` stream (automatically threading contiguous text -> code blocks)
  4) Auto-splitting legacy monolithic multi-file dumps into separate titled code cards
- Single-pass template substitution & global unique CSS-safe DOMIdAllocator
- Cross-chapter bidirectional related_kp resolution & safe parallel workspace image export
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple
from urllib.parse import quote, unquote

from PIL import Image

from .focus_engine import analyze_course_focus, annotate_html_highlights
from .rich_text import (
    esc,
    format_chapter_heading,
    render_code_with_lab_highlights,
    render_rich_block,
    render_rich_inline,
    strip_rich_markup,
)
from .schema_spec import compact_orig_caption, is_dir_or_cover_slide
from .state_io import safe_workspace_relpath
from .svg_diagrams import render_svg_diagram
from .web_template import STATIC_TEMPLATE_IDS, TEMPLATE_HTML, substitute_template

_RE_MONO_BANNER = re.compile(
    r"(?m)^[ \t]*(?:"
    r"<!--\s*={3,}\s*(.+?)\s*={3,}\s*-->"
    r"|/\*\s*={3,}\s*(.+?)\s*={3,}\s*\*/"
    r"|(?://|#|--)\s*={3,}\s*(.+?)\s*={3,}"
    r"|(?:#|//|--)\s*(\d+\.\s+[^\n]{2,72}\.(?:java|xml|html|jsp|properties|yml|yaml|json|sql|py|js|ts|css|sh|conf)[^\n]*)"
    r")\s*$"
)
_RE_EXT_LANG = re.compile(r"\.(java|xml|html|jsp|properties|yml|yaml|json|sql|py|js|ts|css|sh|conf|md)\b", re.I)
_RE_SAFE_STEM = re.compile(r"[^0-9a-zA-Z_-]+")


def slug(text: str) -> str:
    return re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "-", str(text)).strip("-") or "sec"


def _safe_js_json(val: Any) -> str:
    return json.dumps(val, ensure_ascii=False).replace("</", r"<\/")


class DOMIdAllocator:
    """Global unique + CSS-safe HTML DOM ID allocator."""

    _RE_UNSAFE = re.compile(r"[^A-Za-z0-9_-]+")

    def __init__(self, reserved: Iterable[str] = STATIC_TEMPLATE_IDS) -> None:
        self._used: set[str] = set(reserved)

    def _sanitize(self, raw: str, fallback_prefix: str = "id") -> str:
        s = str(raw or "").strip()
        cleaned = self._RE_UNSAFE.sub("-", s).strip("-_")
        if not cleaned:
            cleaned = f"{fallback_prefix}-{hashlib.md5(s.encode('utf-8')).hexdigest()[:8] if s else 'item'}"
        return cleaned if cleaned[0].isalpha() else f"{fallback_prefix}-{cleaned}"

    def alloc(self, raw_base: str, fallback_prefix: str = "id") -> str:
        base = self._sanitize(raw_base, fallback_prefix=fallback_prefix)
        cand, n = base, 2
        while cand in self._used:
            cand = f"{base}-{n}"
            n += 1
        self._used.add(cand)
        return cand


def anchor_div(token: str) -> str:
    return f'<div class="pdf-anchor" aria-hidden="true">[[TOC:{esc(token)}]]</div>'


def format_slides_pill(slides: Any) -> str:
    if not slides or not isinstance(slides, list):
        return ""
    nums = sorted({int(x) for x in slides if isinstance(x, int) and not isinstance(x, bool) and x > 0})
    if not nums:
        return ""
    ranges, start, prev = [], nums[0], nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"P{start}" if start == prev else f"P{start}-{prev}")
            start = prev = n
    ranges.append(f"P{start}" if start == prev else f"P{start}-{prev}")
    return f'<span class="badge badge-src">{", ".join(ranges)}</span>'


def format_source_pill(ppt_source: Any, slides: Any) -> str:
    src = str(ppt_source or "").strip()
    return f'<span class="badge badge-src">{esc(src)}</span>' if src else format_slides_pill(slides)


def _supports_webp() -> bool:
    try:
        from PIL import features

        return bool(features.check("webp"))
    except Exception:
        return False


def _collect_needed_images(chapters: Sequence[Dict[str, Any]]) -> Dict[str, bool]:
    needed: Dict[str, bool] = {}

    def _add(rel: Any, is_aux: bool) -> None:
        r = str(rel or "").replace("\\", "/").strip()
        if r:
            needed[r] = needed.get(r, False) or is_aux

    def _scan_ex(ex_list: Any) -> None:
        for ex in ex_list or []:
            if not isinstance(ex, dict):
                continue
            for fig in ex.get("figures", []) or []:
                if isinstance(fig, dict) and not (isinstance(fig.get("svg_spec"), dict) and not str(fig.get("file", "") or "").strip()):
                    _add(fig.get("file"), bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", "")))

    for ch in chapters:
        for sec in ch.get("sections", []) or []:
            for kp in sec.get("knowledge_points", []) or []:
                for oimg in kp.get("original_images", []) or []:
                    if isinstance(oimg, dict) and not is_dir_or_cover_slide(oimg):
                        _add(oimg.get("file"), False)
                for aimg in kp.get("aux_figures", []) or []:
                    if isinstance(aimg, dict) and not (isinstance(aimg.get("svg_spec"), dict) and not str(aimg.get("file", "") or "").strip()):
                        _add(aimg.get("file"), True)
                for blk in kp.get("blocks", []) or []:
                    if isinstance(blk, dict) and blk.get("type") == "image":
                        _add(blk.get("file"), bool(blk.get("is_aux")))
                _scan_ex(kp.get("exercises"))
            _scan_ex(sec.get("exercises"))
        _scan_ex(ch.get("mock_exercises"))
        _scan_ex(ch.get("exercises"))
    return needed


def _encode_image_bytes(src_full: Path, max_w: int, quality: int, prefer_webp: bool) -> Tuple[bytes, str, int, int]:
    with Image.open(src_full) as im:
        orig_w, orig_h = im.size
        work = im.resize((max_w, max(1, int(round(im.height * max_w / im.width)))), Image.Resampling.LANCZOS) if im.width > max_w else im
        buf = io.BytesIO()
        if prefer_webp:
            try:
                w2 = work.convert("RGBA") if work.mode == "P" else (work if work.mode in ("RGB", "RGBA") else work.convert("RGB"))
                w2.save(buf, "WEBP", quality=quality, method=4)
                return buf.getvalue(), "webp", orig_w, orig_h
            except Exception:
                buf = io.BytesIO()
        if work.mode in ("RGBA", "LA", "P"):
            rgba = work.convert("RGBA")
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[3])
            work = bg
        elif work.mode != "RGB":
            work = work.convert("RGB")
        work.save(buf, "JPEG", quality=quality, optimize=True, subsampling=0)
        return buf.getvalue(), "jpg", orig_w, orig_h


def export_web_images(
    chapters: Sequence[Dict[str, Any]],
    workspace: Path,
    res_dir: Optional[Path],
    res_folder_name: str,
    single_file: bool = False,
    for_pdf: bool = False,
    pdf_img_max_w: Optional[int] = None,
    pdf_img_quality: Optional[int] = None,
) -> Tuple[Dict[str, Dict[str, Any]], List[str]]:
    needed = _collect_needed_images(chapters)
    use_webp = (not for_pdf) and _supports_webp()
    img_meta: Dict[str, Dict[str, Any]] = {}
    missing: List[str] = []
    out_img_dir: Optional[Path] = None
    if not single_file:
        assert res_dir is not None
        out_img_dir = res_dir / "imgs"
        out_img_dir.mkdir(parents=True, exist_ok=True)

    tasks: List[Tuple[int, str, Path, int, int]] = []
    for idx, (rel_path, is_aux) in enumerate(sorted(needed.items()), 1):
        src_full, path_err = safe_workspace_relpath(workspace, rel_path)
        if path_err or src_full is None or not src_full.is_file():
            missing.append(rel_path)
            continue
        if for_pdf:
            max_w = (max(pdf_img_max_w, 1200) if is_aux else pdf_img_max_w) if (pdf_img_max_w and pdf_img_max_w > 0) else (1600 if is_aux else 1300)
            quality = (max(pdf_img_quality, 80) if is_aux else pdf_img_quality) if (pdf_img_quality and pdf_img_quality > 0) else (88 if is_aux else 84)
        else:
            max_w, quality = (1500, 85) if is_aux else (1100, 80)
        tasks.append((idx, rel_path, src_full, max_w, quality))

    has_custom = bool(for_pdf and ((pdf_img_max_w or 0) > 0 or (pdf_img_quality or 0) > 0))

    def _process_one(item: Tuple[int, str, Path, int, int]) -> Tuple[str, Dict[str, Any], int, int, bool]:
        idx, rel_path, src_full, max_w, quality = item
        if single_file:
            data, ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            mime = "image/webp" if ext == "webp" else "image/jpeg"
            return rel_path, {"src": f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}", "raw_rel": rel_path, "w": orig_w, "h": orig_h, "out_file": None}, len(data), 1, use_webp and ext != "webp"
        assert out_img_dir is not None
        h_src = f"{rel_path}|w={max_w}|q={quality}" if has_custom else rel_path
        ext = "webp" if use_webp else "jpg"
        stem = _RE_SAFE_STEM.sub("_", src_full.stem).strip("_")[:28] or f"fig{idx:03d}"
        out_name = f"{stem}_{hashlib.md5(h_src.encode('utf-8')).hexdigest()[:8]}.{ext}"
        out_full = out_img_dir / out_name
        used_fb, is_new = False, 0
        if out_full.exists() and out_full.stat().st_size > 0 and out_full.stat().st_mtime >= src_full.stat().st_mtime:
            with Image.open(src_full) as im0:
                orig_w, orig_h = im0.size
        else:
            data, actual_ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            if actual_ext != ext:
                used_fb, ext = use_webp, actual_ext
                out_name = f"{stem}_{hashlib.md5(h_src.encode('utf-8')).hexdigest()[:8]}.{ext}"
                out_full = out_img_dir / out_name
            out_full.write_bytes(data)
            is_new = 1
        web_src = out_full.resolve().as_uri() if for_pdf else f"./{quote(res_folder_name, safe='')}/imgs/{quote(out_name, safe='')}"
        return rel_path, {"src": web_src, "raw_rel": f"{res_folder_name}/imgs/{out_name}", "w": orig_w, "h": orig_h, "out_file": out_full}, out_full.stat().st_size, is_new, used_fb

    if len(tasks) >= 4:
        with ThreadPoolExecutor(max_workers=min(8, max(2, os.cpu_count() or 2), len(tasks))) as pool:
            results = list(pool.map(_process_one, tasks))
    else:
        results = [_process_one(t) for t in tasks]

    total_bytes = exported_new = 0
    for rel_path, meta, fsize, is_new, used_fb in results:
        img_meta[rel_path] = meta
        total_bytes += fsize
        exported_new += is_new
        if used_fb:
            use_webp = False

    mode_lbl = "PDF-IMG" if for_pdf else ("WEB-SINGLE" if single_file else "WEB-IMG")
    print(f"[{mode_lbl}] 已就绪 {len(img_meta)} 张图片（格式={'WEBP' if use_webp else 'JPEG'}，新转换={exported_new}，总计={total_bytes / 1048576:.2f} MB）")
    return img_meta, missing


def render_table_html(headers: Sequence[Any], rows: Sequence[Sequence[Any]]) -> str:
    if not headers and not rows:
        return ""
    n_cols = len(headers) if headers else max((len(r) for r in rows), default=0)
    head = "<thead><tr>" + "".join(f"<th>{render_rich_inline(h, preserve_br=False)}</th>" for h in headers) + "</tr></thead>" if headers else ""
    body = "".join("<tr>" + "".join(f"<td>{render_rich_inline(r[ci] if ci < len(r) else '')}</td>" for ci in range(n_cols)) + "</tr>" for r in rows)
    return f'<div class="table-wrap"><table>{head}<tbody>{body}</tbody></table></div>'


def render_figure_card(web_src: str, caption: str, is_aux: bool = False, cls_extra: str = "") -> str:
    cap_e = esc(strip_rich_markup(caption))
    aux_lbl = ('<span class="aux-tag">辅助理解图</span>' + (" · " if cap_e else "")) if is_aux else ""
    return f'<figure class="{" ".join(("fig-card", cls_extra)).strip()}"><img src="{esc(web_src)}" alt="{cap_e}" loading="lazy" decoding="async" data-cap="{cap_e}" data-aux="{"辅助理解图" if is_aux else ""}"><figcaption class="fig-cap">{aux_lbl}{cap_e}</figcaption></figure>'


def render_svg_figure_card(svg_spec: Dict[str, Any], caption: str, uid_salt: str = "") -> str:
    cap_e = esc(strip_rich_markup(caption or "非原图 | 结构辅助图"))
    return f'<figure class="fig-card fig-full is-aux svg-fig-card">{render_svg_diagram(svg_spec, uid_salt=uid_salt)}<figcaption class="fig-cap"><span class="aux-tag">辅助理解图</span> · {cap_e}</figcaption></figure>'


def render_image_list_html(
    orig_imgs: Sequence[Dict[str, Any]],
    aux_imgs: Sequence[Dict[str, Any]],
    img_meta: Dict[str, Dict[str, Any]],
    svg_salt_seq: Optional[List[int]] = None,
) -> str:
    parts: List[str] = []
    normal_buf: List[Tuple[str, str, float]] = []

    def _flush() -> None:
        nonlocal normal_buf
        for i in range(0, len(normal_buf) - 1, 2):
            (s1, c1, _), (s2, c2, _) = normal_buf[i], normal_buf[i + 1]
            parts.append(f'<div class="fig-row fig-grid-2">{render_figure_card(s1, c1)}{render_figure_card(s2, c2)}</div>')
        if len(normal_buf) % 2:
            s1, c1, r1 = normal_buf[-1]
            parts.append(f'<div class="fig-row">{render_figure_card(s1, c1, cls_extra="fig-single-compact" if r1 <= 1.35 else "fig-single-normal")}</div>')
        normal_buf = []

    for oimg in orig_imgs or []:
        if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
            continue
        meta = img_meta.get(str(oimg.get("file", "") or "").replace("\\", "/").strip())
        if not meta:
            continue
        cap = compact_orig_caption(oimg)
        ratio = meta["w"] / max(1.0, float(meta["h"]))
        if ratio > 2.3 or str(oimg.get("layout", "") or "").strip().lower() == "full":
            _flush()
            parts.append(f'<div class="fig-row">{render_figure_card(meta["src"], cap, cls_extra="fig-full")}</div>')
        else:
            normal_buf.append((meta["src"], cap, ratio))
    _flush()

    for aimg in aux_imgs or []:
        if not isinstance(aimg, dict):
            continue
        cap = strip_rich_markup(aimg.get("caption", "非原图 | 辅助理解图") or "")
        if aimg.get("legend") and len(str(aimg["legend"])) <= 60:
            cap = f"{cap}（{strip_rich_markup(aimg['legend'])}）"
        if isinstance(aimg.get("svg_spec"), dict):
            salt = ""
            if svg_salt_seq is not None:
                svg_salt_seq[0] += 1
                salt = f"s{svg_salt_seq[0]}"
            parts.append(f'<div class="fig-row">{render_svg_figure_card(aimg["svg_spec"], cap, uid_salt=salt)}</div>')
        elif (meta := img_meta.get(str(aimg.get("file", "") or "").replace("\\", "/").strip())):
            parts.append(f'<div class="fig-row">{render_figure_card(meta["src"], cap, is_aux=True, cls_extra="fig-full is-aux")}</div>')
    return "\n".join(parts)


def render_kp_images_html(kp: Dict[str, Any], img_meta: Dict[str, Dict[str, Any]]) -> str:
    return render_image_list_html(kp.get("original_images", []) or [], kp.get("aux_figures", []) or [], img_meta)


def _split_monolithic_code(code_item: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Split legacy multi-file dumps separated by `==== ... ====` or `# 1. file.ext` banners."""
    raw = str(code_item.get("code", "") or "")
    matches = list(_RE_MONO_BANNER.finditer(raw))
    if len(matches) < 2:
        return [code_item]
    parts: List[Dict[str, Any]] = []
    prefix = raw[: matches[0].start()].strip()
    for idx, m in enumerate(matches):
        title = (m.group(1) or m.group(2) or m.group(3) or m.group(4) or "代码片段").strip()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(raw)
        body = raw[m.end() : end].strip()
        if idx == 0 and prefix:
            body = prefix + "\n" + body
        if body:
            parts.append({"title": title, "code": body, "notes": code_item.get("notes", "") if idx == len(matches) - 1 else "", "lang": code_item.get("lang", "")})
    return parts or [code_item]


def _normalize_code_item(raw: Any, default_title: str = "代码与配置") -> Optional[Dict[str, Any]]:
    if isinstance(raw, str):
        return {"title": default_title, "code": raw, "notes": "", "lang": ""} if raw.strip() else None
    if isinstance(raw, dict):
        code_txt = str(raw.get("code", "") or "")
        if not code_txt.strip():
            return None
        return {
            "title": strip_rich_markup(raw.get("title") or default_title) or default_title,
            "code": code_txt,
            "notes": str(raw.get("notes", "") or ""),
            "lang": str(raw.get("lang") or raw.get("language") or "").strip().lower(),
            "after": str(raw.get("after") or raw.get("anchor") or "").strip().lower(),
        }
    return None


def _detect_code_lang(item: Dict[str, Any]) -> str:
    if item.get("lang"):
        return str(item["lang"])[:12]
    m = _RE_EXT_LANG.search(item.get("title", ""))
    return m.group(1).lower() if m else ""


def render_code_card_html(raw_code: Any, for_pdf: bool = False, default_title: str = "代码与配置") -> str:
    """Render one code block (or auto-split monolithic multi-section dump) into titled code card(s)."""
    items: List[Dict[str, Any]] = []
    for r in (raw_code if isinstance(raw_code, list) else [raw_code]):
        if (norm := _normalize_code_item(r, default_title=default_title)):
            items.extend(_split_monolithic_code(norm))
    if not items:
        return ""
    lab_txt = "红字 + 【实验必填】标记 = 实验要求填写的代码" if os.environ.get("STARNOTE_LAB_TEXT_MARKERS", "").strip() == "1" else "红字 = 实验要求填写的代码"
    acts_html = "" if for_pdf else (
        '<span class="code-card-acts no-print">'
        '<button type="button" class="code-act-btn code-theme-btn" title="切换全部代码卡配色（浅石 / 午夜）">午夜</button>'
        '<button type="button" class="code-act-btn code-wrap-btn" aria-pressed="false" title="切换自动换行">换行</button>'
        '<button type="button" class="code-copy-btn">复制</button>'
        '</span>'
    )
    out: List[str] = []
    for item in items:
        c_html, has_red = render_code_with_lab_highlights(item["code"])
        lang = _detect_code_lang(item)
        lang_html = f'<span class="code-card-lang">{esc(lang)}</span>' if lang else ""
        legend = f'<span class="code-lab-legend">{lab_txt}</span>' if has_red else ""
        note = f'<div class="code-notes">{render_rich_inline(item["notes"])}</div>' if item.get("notes") else ""
        out.append(
            f'<div class="code-card"><div class="code-card-head"><span class="code-card-meta">'
            f'<span class="code-card-title">{esc(item["title"])}</span>{lang_html}{legend}</span>{acts_html}</div>'
            f'<div class="code-block"><pre><code>{c_html}</code></pre></div>{note}</div>'
        )
    return "\n".join(out)


def _norm_img_anchor(img: Dict[str, Any], kp: Optional[Dict[str, Any]] = None) -> str:
    raw = str(img.get("after") or img.get("anchor") or img.get("position") or "").strip().lower()
    return "_default" if raw in ("", "default", "auto", "inline") else raw


def _bucket_kp_images(kp: Dict[str, Any]) -> Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]]:
    buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
    for oimg in kp.get("original_images", []) or []:
        if isinstance(oimg, dict) and not is_dir_or_cover_slide(oimg):
            buckets.setdefault(_norm_img_anchor(oimg, kp), ([], []))[0].append(oimg)
    for aimg in kp.get("aux_figures", []) or []:
        if isinstance(aimg, dict):
            buckets.setdefault(_norm_img_anchor(aimg, kp), ([], []))[1].append(aimg)
    return buckets


def _bucket_kp_codes(kp: Dict[str, Any]) -> Dict[str, List[Dict[str, Any]]]:
    buckets: Dict[str, List[Dict[str, Any]]] = {}
    raw = kp.get("code")
    for entry in (raw if isinstance(raw, list) else ([raw] if raw else [])):
        if (norm := _normalize_code_item(entry)):
            anchor = norm.get("after") or "code"
            buckets.setdefault("code" if anchor in ("default", "auto") else anchor, []).append(norm)
    return buckets


def _render_callout_html(style: Any, heading: Any, content: Any) -> str:
    bh = render_rich_block(content)
    if not bh:
        return ""
    raw_st = str(style or "").strip().lower()
    st = "exam" if not raw_st else (raw_st if raw_st in ("exam", "tip", "warn", "note") else "tip")
    hh = f'<div class="callout-head">{render_rich_inline(heading, preserve_br=False)}</div>' if str(heading or "").strip() else ""
    return f'<div class="callout-box callout-{st}">{hh}<div class="kp-block-body">{bh}</div></div>'


def _render_pitfalls_html(items: Sequence[Any]) -> str:
    return f'<div class="warn-box"><div class="warn-lbl">易错点提醒</div><ul class="warn-ul">{"".join(f"<li>{render_rich_inline(p)}</li>" for p in items)}</ul></div>' if items else ""


def _render_formulas_html(title: str, items: Sequence[Any]) -> str:
    return f'<div class="formula-box"><div class="formula-lbl">{esc(title or "公式与定量关系")}</div><ul>{"".join(f"<li>{render_rich_inline(f, preserve_br=False)}</li>" for f in items)}</ul></div>' if items else ""


def _render_kp_body(kp: Dict[str, Any], img_meta: Dict[str, Dict[str, Any]], for_pdf: bool, svg_salt_seq: List[int]) -> List[str]:
    """Render KP body with unbroken visual threads connecting concepts directly to paired code cards."""
    kp_body: List[str] = []
    img_buckets, code_buckets = _bucket_kp_images(kp), _bucket_kp_codes(kp)

    def _pop_imgs(key: str) -> str:
        o_l, a_l = img_buckets.pop(key, ([], []))
        return render_image_list_html(o_l, a_l, img_meta, svg_salt_seq=svg_salt_seq) if (o_l or a_l) else ""

    def _emit(block_html: str, key: str) -> None:
        if block_html:
            kp_body.append(block_html)
        if (codes := code_buckets.pop(key, [])) and (ch := render_code_card_html(codes, for_pdf=for_pdf)):
            kp_body.append(f'<div class="kp-point-code">{ch}</div>')
        if (ih := _pop_imgs(key)):
            kp_body.append(ih)

    def_html = render_rich_block(kp.get("definition"))
    if def_html:
        _emit(f'<div class="kp-lead">{def_html}</div>', "definition")

    mech_val = kp.get("mechanism")
    mech_title = strip_rich_markup(kp.get("mechanism_title") or "").strip()
    has_mech_threads = isinstance(mech_val, list) and (
        any(isinstance(x, dict) for x in mech_val)
        or any(k.startswith("mechanism:") for k in img_buckets)
        or any(k.startswith("mechanism:") for k in code_buckets)
    )
    if has_mech_threads:
        assert isinstance(mech_val, list)
        if def_html or mech_title:
            kp_body.append(f'<div class="kp-subhead">{esc(mech_title or "原理与要点")}</div>')
        for m_idx, m_item in enumerate(mech_val):
            m_key = f"mechanism:{m_idx}"
            if isinstance(m_item, dict):
                m_t = strip_rich_markup(m_item.get("title") or "").strip()
                m_body = render_rich_block(m_item.get("text") or m_item.get("content") or m_item.get("desc"))
                inline_c = render_code_card_html(m_item.get("code"), for_pdf=for_pdf) if m_item.get("code") else ""
            else:
                m_t, m_body, inline_c = "", render_rich_block(m_item), ""
            anch_c = render_code_card_html(code_buckets.pop(m_key, []), for_pdf=for_pdf)
            paired_c = "\n".join(x for x in (inline_c, anch_c) if x)
            if not (m_t or m_body or paired_c):
                continue
            cls = "kp-point-group kp-thread" if (m_t or paired_c) else "kp-point-group"
            inner = (
                (f'<div class="kp-point-title">{render_rich_inline(m_t, preserve_br=False)}</div>' if m_t else "")
                + (f'<div class="kp-block-body">{m_body}</div>' if m_body else "")
                + (f'<div class="kp-point-code">{paired_c}</div>' if paired_c else "")
            )
            kp_body.append(f'<div class="{cls}">{inner}</div>')
            if (ih := _pop_imgs(m_key)):
                kp_body.append(ih)
        _emit("", "mechanism")
    elif (mech_html := render_rich_block(mech_val)):
        head = f'<div class="kp-subhead">{esc(mech_title or "原理与要点")}</div>' if (def_html or mech_title) else ""
        _emit(f'<div class="kp-block">{head}<div class="kp-block-body">{mech_html}</div></div>', "mechanism")

    if (steps_list := kp.get("steps") or []):
        st_title = strip_rich_markup(kp.get("steps_title") or "").strip() or "执行步骤"
        st_lis = []
        for st_i, st_item in enumerate(steps_list):
            if isinstance(st_item, dict):
                st_t = render_rich_inline(st_item.get("title", ""), preserve_br=False)
                st_d = render_rich_inline(st_item.get("desc", "")) if st_item.get("desc") else ""
                st_txt = f"<strong>{st_t}</strong>" + (f"：{st_d}" if st_d else "")
                in_c = render_code_card_html(st_item.get("code"), for_pdf=for_pdf) if st_item.get("code") else ""
            else:
                st_txt, in_c = render_rich_inline(st_item), ""
            an_c = render_code_card_html(code_buckets.pop(f"steps:{st_i}", []), for_pdf=for_pdf)
            st_img = _pop_imgs(f"steps:{st_i}")
            extra = "".join(f'<div class="step-code-inline">{x}</div>' for x in (in_c, an_c, st_img) if x)
            st_lis.append(f'<li><span class="step-num">{st_i + 1}</span><div class="step-txt">{st_txt}{extra}</div></li>')
        _emit(f'<div class="kp-block"><div class="kp-subhead">{esc(st_title)}</div><ul class="steps-list">{"".join(st_lis)}</ul></div>', "steps")

    # Ordered `blocks` stream: automatically thread contiguous `text` + `code` items together
    blocks = [b for b in (kp.get("blocks") or []) if isinstance(b, dict)]
    bi = 0
    while bi < len(blocks):
        blk = blocks[bi]
        btype = str(blk.get("type") or "").strip().lower()
        if btype == "text":
            t_head = f'<div class="kp-point-title">{render_rich_inline(blk["title"], preserve_br=False)}</div>' if blk.get("title") else ""
            t_body = render_rich_block(blk.get("content") or blk.get("text"))
            code_parts: List[str] = []
            while bi + 1 < len(blocks) and str(blocks[bi + 1].get("type") or "").strip().lower() == "code":
                bi += 1
                if (ch := render_code_card_html(blocks[bi], for_pdf=for_pdf)):
                    code_parts.append(ch)
            if t_head or t_body or code_parts:
                cls = "kp-point-group kp-thread" if code_parts else "kp-point-group"
                inner = t_head + (f'<div class="kp-block-body">{t_body}</div>' if t_body else "") + (f'<div class="kp-point-code">{"".join(code_parts)}</div>' if code_parts else "")
                kp_body.append(f'<div class="{cls}">{inner}</div>')
        elif btype == "code":
            if (ch := render_code_card_html(blk, for_pdf=for_pdf)):
                kp_body.append(f'<div class="kp-point-group kp-thread"><div class="kp-point-code">{ch}</div></div>')
        elif btype == "heading":
            kp_body.append(f'<div class="kp-subhead">{render_rich_inline(blk.get("text") or blk.get("title") or "", preserve_br=False)}</div>')
        elif btype == "table":
            if blk.get("title"):
                kp_body.append(f'<div class="tbl-title">表：{render_rich_inline(blk["title"], preserve_br=False)}</div>')
            kp_body.append(render_table_html(blk.get("headers") or [], blk.get("rows") or []))
        elif btype == "formula":
            if (fh := _render_formulas_html(blk.get("title") or "", blk.get("items") or ([blk["content"]] if blk.get("content") else []))):
                kp_body.append(fh)
        elif btype == "image":
            o_l = [] if (blk.get("is_aux") or isinstance(blk.get("svg_spec"), dict)) else [blk]
            if (ih := render_image_list_html(o_l, [] if o_l else [blk], img_meta, svg_salt_seq=svg_salt_seq)):
                kp_body.append(ih)
        elif btype == "callout":
            if (ch := _render_callout_html(blk.get("style"), blk.get("heading"), blk.get("content"))):
                kp_body.append(ch)
        elif btype == "pitfall":
            if (ph := _render_pitfalls_html(blk.get("items") or ([blk["content"]] if blk.get("content") else []))):
                kp_body.append(ph)
        bi += 1

    if (def_ih := _pop_imgs("_default")):
        kp_body.append(def_ih)
    if kp.get("formulas"):
        _emit(_render_formulas_html("", kp["formulas"]), "formulas")

    rem_codes = code_buckets.pop("code", [])
    for k in list(code_buckets.keys()):
        rem_codes.extend(code_buckets.pop(k))
    if rem_codes and (ch := render_code_card_html(rem_codes, for_pdf=for_pdf)):
        _emit(f'<div class="kp-block">{ch}</div>', "code")

    if kp.get("fields"):
        f_rows = [[f.get("name", ""), f.get("size_or_type", f.get("size", "")), f.get("meaning", "")] for f in kp["fields"]]
        _emit(render_table_html(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows), "fields")

    for t_idx, tbl in enumerate(kp.get("tables", []) or []):
        t_html = (f'<div class="tbl-title">表：{render_rich_inline(tbl["title"], preserve_br=False)}</div>' if tbl.get("title") else "") + (render_table_html(tbl["headers"], tbl.get("rows", [])) if tbl.get("headers") else "")
        if t_html:
            _emit(t_html, f"tables:{t_idx}")
    if kp.get("tables"):
        _emit("", "tables")

    ex_valid = [b for t in (kp.get("examples", []) or []) if (b := render_rich_block(t))]
    for ex_i, ex_b in enumerate(ex_valid, 1):
        lbl = "实例说明" if len(ex_valid) == 1 else f"实例说明 {ex_i}"
        kp_body.append(f'<div class="ex-box"><div class="ex-title">{lbl}</div><div class="ex-body">{ex_b}</div></div>')
    if ex_valid:
        _emit("", "examples")

    if img_buckets:
        ro, ra = [], []
        for bo, ba in img_buckets.values():
            ro.extend(bo)
            ra.extend(ba)
        if (ih := render_image_list_html(ro, ra, img_meta, svg_salt_seq=svg_salt_seq)):
            kp_body.append(ih)

    if kp.get("pitfalls"):
        kp_body.append(_render_pitfalls_html(kp["pitfalls"]))
    for co in kp.get("callouts", []) or []:
        if isinstance(co, dict) and (ch := _render_callout_html(co.get("style"), co.get("heading"), co.get("content"))):
            kp_body.append(ch)
    if (tnotes := kp.get("teacher_notes")):
        tn_clean = [str(x).strip() for x in ([tnotes] if isinstance(tnotes, str) else list(tnotes)) if str(x or "").strip()]
        if tn_clean:
            kp_body.append(f'<div class="callout-box callout-teacher"><div class="callout-head">讲师备注与课堂提示</div><div class="kp-block-body">{render_rich_block(tn_clean)}</div></div>')
    return [x for x in kp_body if x]


def render_exercise_refs_html(
    refs: Sequence[Any],
    heading: str = "大纲点名 · 书本自查题（原题见教材，自行翻书）",
    is_chapter: bool = False,
    crumb: str = "",
    dom_id: str = "",
    kp_link_badges: str = "",
) -> str:
    items_html = []
    for item in refs or []:
        if isinstance(item, str) and item.strip():
            title, src, note = item.strip(), "", ""
        elif isinstance(item, dict) and str(item.get("title") or item.get("number") or "").strip():
            title, src, note = str(item.get("title") or item.get("number")).strip(), str(item.get("source") or "").strip(), str(item.get("syllabus_note") or item.get("note") or "").strip()
        else:
            continue
        items_html.append(
            f'<li class="ex-ref-item"><span class="ex-ref-title">{render_rich_inline(title, preserve_br=False)}</span>'
            + (f'<span class="ex-ref-src">{esc(src)}</span>' if src else "")
            + (f'<span class="ex-ref-note"> {render_rich_inline(note, preserve_br=False)}</span>' if note else "") + "</li>"
        )
    if not items_html:
        return ""
    cls = ("ex-ref-box ex-ref-chapter" if is_chapter else "ex-ref-box") + (" search-unit" if crumb else "")
    id_attr = f' id="{esc(dom_id)}"' if dom_id else ""
    s_attr = f' data-title="{esc(heading)}" data-crumb="{esc(crumb)}"' if crumb else ""
    return f'<div class="{cls}"{id_attr}{s_attr}><div class="ex-ref-head">{esc(heading)}{(" " + kp_link_badges) if kp_link_badges else ""}</div><ul class="ex-ref-list">{"".join(items_html)}</ul></div>'


def _infer_origin_bucket(ex: Dict[str, Any], is_inline: bool = False) -> str:
    exp = str(ex.get("origin") or "").strip().lower()
    if exp in ("ppt_original", "bank_original", "teacher_qa"):
        return "original"
    if exp in ("mock_inline", "mock_chapter", "mock_exam"):
        return "mock"
    if exp == "textbook_ref" or ex.get("ref_only"):
        return "ref"
    lbl = f"{ex.get('type') or ''} {ex.get('number') or ''}"
    return "original" if "原题" in lbl else ("mock" if "模拟" in lbl else ("original" if is_inline else "mock"))


def render_exercise_card_html(
    ex: Dict[str, Any],
    dom_id: str,
    default_num: str,
    img_meta: Dict[str, Dict[str, Any]],
    kp_link_badges: str = "",
    is_inline: bool = False,
    crumb: str = "",
    for_pdf: bool = False,
    chapter_num: Any = "",
    svg_salt_seq: Optional[List[int]] = None,
) -> str:
    if ex.get("ref_only"):
        return render_exercise_refs_html([ex], is_chapter=False, crumb=crumb, dom_id=dom_id, kp_link_badges=kp_link_badges)
    num_lbl = str(ex.get("number") or default_num).strip()
    q_type = str(ex.get("type") or ("随堂练习" if is_inline else "模拟练习")).strip()
    syl_badge = '<span class="badge badge-core">★ 大纲点名</span>' if ex.get("syllabus_named") else ""
    slides_pill = format_source_pill(ex.get("ppt_source"), ex.get("source_slides"))
    origin_bucket = _infer_origin_bucket(ex, is_inline=is_inline)
    ch_attr = f' data-ch="{esc(chapter_num)}"' if str(chapter_num) != "" else ""

    stem_txt, opts = ex.get("stem") or ex.get("question") or "", ex.get("options") or []
    q_body_inner = f'<div class="q-stem">{render_rich_inline(stem_txt)}</div>' + (f'<ul class="q-options">{"".join(f"<li>{render_rich_inline(o)}</li>" for o in opts)}</ul>' if opts else "")

    orig_figs, aux_figs = [], []
    for fig in ex.get("figures", []) or []:
        if isinstance(fig, dict):
            is_a = isinstance(fig.get("svg_spec"), dict) or bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", ""))
            (aux_figs if is_a else orig_figs).append(fig)
    has_svg = any(isinstance(f.get("svg_spec"), dict) for f in aux_figs)
    valid_figs = [(f, False) for f in orig_figs if str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta] + [
        (f, True) for f in aux_figs if not isinstance(f.get("svg_spec"), dict) and str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta
    ]
    if opts and len(valid_figs) == 1 and not has_svg:
        fo, f_aux = valid_figs[0]
        fm = img_meta[str(fo.get("file", "") or "").replace("\\", "/").strip()]
        q_body_html = (
            f'<div class="q-body-split"><div>{q_body_inner}</div><div>{render_figure_card(fm["src"], strip_rich_markup(fo.get("caption") or "题干配图"), is_aux=f_aux, cls_extra="q-fig-card")}</div></div>'
            if fm["w"] / max(1.0, float(fm["h"])) <= 1.75
            else q_body_inner + render_image_list_html(orig_figs, aux_figs, img_meta, svg_salt_seq=svg_salt_seq)
        )
    else:
        q_body_html = q_body_inner + (render_image_list_html(orig_figs, aux_figs, img_meta, svg_salt_seq=svg_salt_seq) if (valid_figs or has_svg) else "")

    ppt_expl, base_expl = str(ex.get("ppt_explanation", "") or "").strip(), str(ex.get("explanation", "") or "").strip()
    supp_expl, hint_txt = str(ex.get("supplement_explanation", "") or "").strip(), str(ex.get("teacher_hint", "") or "").strip()
    expl_rows = []
    if ppt_expl:
        expl_rows.append(f'<div class="ans-row"><span class="ans-label">【原课件解析】</span>{render_rich_inline(ppt_expl)}</div>')
    elif base_expl:
        expl_rows.append(f'<div class="ans-row"><span class="ans-label">【解析】</span>{"<span class=\"ai-badge\">【AI补充解析】</span>" if ex.get("ai_supplemented") else ""}{render_rich_inline(base_expl)}</div>')
    if supp_expl:
        badge = '<span class="ai-badge">【AI补充解析】</span>' if (ex.get("ai_supplemented") and not ppt_expl and not base_expl) else '<span class="sup-badge">【补充解析】</span>'
        expl_rows.append(f'<div class="ans-row">{badge}{render_rich_inline(supp_expl)}</div>')
    if hint_txt:
        expl_rows.append(f'<div class="ans-row"><span class="teacher-badge">【讲师提示】</span>{render_rich_inline(hint_txt)}</div>')

    ctrl_html = (
        '<button type="button" class="toggle-answer-btn no-print">查看参考答案与解析</button>' if for_pdf else
        f'<div class="q-ctrl-group no-print"><button type="button" class="btn-grade" data-grade-ex="{esc(dom_id)}" data-state="mastered">✓ 会了</button>'
        f'<button type="button" class="btn-grade" data-grade-ex="{esc(dom_id)}" data-state="wrong">✗ 标错题</button>'
        '<button type="button" class="toggle-answer-btn">查看参考答案与解析</button></div>'
    )
    title_plain = f"{num_lbl} {strip_rich_markup(stem_txt)[:36]}"
    return (
        f'<div class="question-card{" q-inline" if is_inline else ""} search-unit nav-unit" id="{esc(dom_id)}" data-ex-id="{esc(dom_id)}" '
        f'data-origin="{esc(origin_bucket)}"{ch_attr} tabindex="-1" data-title="{esc(title_plain)}" data-crumb="{esc(crumb)}">'
        f'<div class="question-head"><div class="q-badges"><span class="q-num">{esc(num_lbl)}</span><span class="q-type">{esc(q_type)}</span>{syl_badge}{slides_pill}{kp_link_badges}</div>{ctrl_html}</div>'
        f'{q_body_html}<div class="answer-panel"><div class="ans-row"><span class="ans-label">【参考答案】</span>{render_rich_inline(ex.get("answer", ""))}</div>{"".join(expl_rows)}</div></div>'
    )


def _render_inline_ex_block(
    exs: Sequence[Any], refs: Sequence[Any], head_with_cards: str, head_refs_only: str,
    crumb: str, cnum: Any, img_meta: Dict[str, Dict[str, Any]], id_alloc: DOMIdAllocator,
    for_pdf: bool, svg_salt_seq: List[int], seq_ref: List[int],
) -> str:
    cards = []
    for i, iex in enumerate(exs or [], 1):
        if isinstance(iex, dict):
            seq_ref[0] += 1
            edom = id_alloc.alloc(str(iex.get("id") or f"ex-in-{seq_ref[0]}"), "ex")
            cards.append(render_exercise_card_html(iex, edom, f"随堂练习 {i}", img_meta, is_inline=True, crumb=crumb, for_pdf=for_pdf, chapter_num=cnum, svg_salt_seq=svg_salt_seq))
    r_html = render_exercise_refs_html(refs or [], heading="本节大纲点名 · 书本自查题（原题见教材，自行翻书）" if "本节" in head_refs_only else "大纲点名 · 书本自查题（原题见教材，自行翻书）", crumb=crumb) if refs else ""
    return f'<div class="inline-ex-block"><div class="inline-ex-head">{head_with_cards if cards else head_refs_only}</div>{"".join(cards)}{r_html}</div>' if (cards or r_html) else ""


def _build_appendix_html(
    appendix: Dict[str, Any], sec_id_map: Dict[str, str], outline_spec: List[Dict[str, Any]], outline_depth: str,
    kp_id_flat_map: Optional[Dict[str, str]] = None, for_pdf: bool = False, page_map: Optional[Dict[str, int]] = None, id_alloc: Optional[DOMIdAllocator] = None,
) -> Tuple[str, Optional[Dict[str, Any]], int]:
    if not isinstance(appendix, dict) or not any(appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms")):
        return "", None, 0
    alloc, kp_map = id_alloc or DOMIdAllocator(), kp_id_flat_map or {}
    app_title = strip_rich_markup(appendix.get("title") or "复习大纲考前速查专题")
    app_sec_id = alloc.alloc("sec-appendix", "app")
    toc_node: Dict[str, Any] = {"id": app_sec_id, "title": f"★ {app_title}", "core": True, "children": []}
    outline_spec.append({"level": 1, "title": f"★ {app_title}", "token": app_sec_id, "match": app_title})
    parts = [f'<section id="{esc(app_sec_id)}" class="chapter-block" data-toc-id="{esc(app_sec_id)}" data-has-ex="0">', anchor_div(app_sec_id), f'<h1 class="ch-title">★ {esc(app_title)}</h1>']
    if appendix.get("intro"):
        parts.append(f'<div class="syl-intro">{render_rich_inline(appendix["intro"])}</div>')

    def _app_sec(raw_id: str, toc_t: str, heading: str, body: str, kids: Optional[List[Dict[str, Any]]] = None, head_extra: str = "") -> None:
        sid = alloc.alloc(raw_id, "app")
        outline_spec.append({"level": 2, "title": toc_t, "token": sid, "match": heading})
        parts.append(f'<div class="sec-block" id="{esc(sid)}" data-toc-id="{esc(sid)}" data-core="1" data-has-core-kp="1">{anchor_div(sid)}<h2 class="sum-sec">{heading}{head_extra}</h2>{body}</div>')
        toc_node["children"].append({"id": sid, "title": toc_t, "core": True, "children": kids or []})

    if appendix.get("syllabus_outline"):
        syl_body = []
        for idx_s, grp in enumerate(appendix["syllabus_outline"], 1):
            if not isinstance(grp, dict) or not grp.get("items"):
                continue
            ch_head, rows = strip_rich_markup(grp.get("chapter") or f"第 {idx_s} 章"), []
            for it in grp["items"]:
                if not isinstance(it, dict):
                    continue
                chips = []
                for tgt in it.get("targets") or []:
                    if not isinstance(tgt, dict):
                        continue
                    ref, lbl = str(tgt.get("ref", "") or "").strip(), str(tgt.get("label", tgt.get("ref", "")) or "").strip()
                    dom_id = kp_map.get(ref) or sec_id_map.get(ref) or ""
                    if not dom_id:
                        chips.append(f'<span>{esc(lbl)}</span>')
                    else:
                        pg_lbl = f"P.[[PG:{dom_id}]] {lbl}" if for_pdf else (f"P.{page_map[dom_id]} {lbl}" if (page_map and dom_id in page_map) else lbl)
                        chips.append(f'<a class="jump-link" href="#{esc(dom_id)}">{esc(pg_lbl)} →</a>')
                rows.append([it.get("num", ""), it.get("text", ""), " ".join(chips) if chips else "-"])
            if rows:
                t_rows = "".join(f'<tr><td>{esc(r[0])}</td><td>{render_rich_inline(r[1])}</td><td>{r[2]}</td></tr>' for r in rows)
                syl_body.append(f'<div class="search-unit" data-title="{esc(ch_head)}" data-crumb="{esc(app_title)}"><h3 class="sub-title">{esc(ch_head)}</h3><div class="table-wrap"><table><thead><tr><th>序号</th><th>大纲考点内容</th><th>页码与快速跳转</th></tr></thead><tbody>{t_rows}</tbody></table></div></div>')
        _app_sec("app-syllabus", "★ 复习大纲正文与页码索引", "复习大纲正文与页码索引", "".join(syl_body))

    chk_count = 0
    if appendix.get("checklist"):
        chk_rows = []
        for idx, it in enumerate(appendix["checklist"], 1):
            if not isinstance(it, dict):
                continue
            chk_id = alloc.alloc(str(it.get("id") or f"chk-{idx:02d}"), "chk")
            tsec = str(it.get("target_sec", "") or "").strip()
            dom_sid = sec_id_map.get(tsec) or kp_map.get(tsec) or ""
            jump = f'<a class="jump-link" href="#{esc(dom_sid)}">定位 {esc(tsec)} →</a>' if dom_sid else (esc(tsec) or "-")
            chk_rows.append(f'<tr id="{esc(chk_id)}"><td class="no-print" style="text-align:center;"><input type="checkbox" class="ex-chk" data-chk-id="{esc(chk_id)}"></td><td class="print-only" style="text-align:center;">□</td><td>{esc(it.get("chapter", ""))}</td><td>{esc(it.get("item", it.get("label", "")))}</td><td>{render_rich_inline(it.get("points", it.get("desc", "")))}</td><td>{jump}</td></tr>')
            chk_count += 1
        if chk_rows:
            tbl = f'<div class="table-wrap"><table><thead><tr><th class="no-print">打卡</th><th class="print-only">打卡</th><th>章节</th><th>点名习题 / 实验</th><th>核心考点与答题关键</th><th>跳转</th></tr></thead><tbody>{"".join(chk_rows)}</tbody></table></div>'
            _app_sec("app-checklist", "★ 考前点名习题打卡表", "考前点名习题与实验打卡表", tbl, head_extra=f' <span class="no-print" id="chkProgress" style="font-size:var(--fs-sm);color:var(--text-muted);margin-left:auto;">已打卡 0 / {chk_count}</span>')

    if appendix.get("comparisons"):
        cmp_kids, cmp_body = [], []
        for idx, comp in enumerate(appendix["comparisons"], 1):
            if not isinstance(comp, dict):
                continue
            ctitle, cid = strip_rich_markup(comp.get("title") or f"横向对比 {idx}"), alloc.alloc(f"app-cmp-{idx}", "cmp")
            cmp_kids.append({"id": cid, "title": ctitle, "core": True})
            if outline_depth != "2":
                outline_spec.append({"level": 3, "title": ctitle, "token": cid, "match": ctitle})
            cmp_body.append(f'<div class="search-unit" id="{esc(cid)}" data-toc-id="{esc(cid)}" data-title="{esc(ctitle)}" data-crumb="{esc(app_title)}">{anchor_div(cid) if outline_depth != "2" else ""}<h3 class="sub-title">{esc(ctitle)}</h3>{render_table_html(comp.get("headers") or [], comp.get("rows") or [])}</div>')
        _app_sec("app-comparisons", "★ 横向归纳比较", "横向归纳比较详解", "".join(cmp_body), kids=cmp_kids)

    if (cmds := appendix.get("commands")):
        tbl = render_table_html(cmds["headers"], cmds.get("rows") or []) if isinstance(cmds, dict) and cmds.get("headers") else render_table_html(["类别", "命令 / 工具", "常用法与考点说明"], [[c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))] for c in (cmds if isinstance(cmds, list) else []) if isinstance(c, dict)])
        _app_sec("app-commands", "★ 核心命令速查", "核心命令 / 工具速查", tbl)

    if appendix.get("terms"):
        t_rows = [[t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))] for t in appendix["terms"] if isinstance(t, dict)]
        _app_sec("app-terms", "★ 必知术语速记", "必知核心术语速记", render_table_html(["术语", "全称 / 缩写", "核心释义与考点"], t_rows))

    parts.append("</section>")
    return "\n".join(parts), toc_node, chk_count


def _build_toc_nav_html(toc_tree: Sequence[Dict[str, Any]]) -> str:
    parts: List[str] = []
    for l1 in toc_tree:
        l1_id, kids = l1["id"], l1.get("children") or []
        tog = '<button class="toc-tog" type="button" aria-label="展开或折叠">▸</button>' if kids else '<span class="toc-dot">·</span>'
        parts.append(f'<div class="toc-l1" data-group="{esc(l1_id)}"><div class="toc-row toc-row-1">{tog}<a class="toc-link" href="#{esc(l1_id)}" data-target="{esc(l1_id)}">{esc(l1["title"])}</a></div>')
        if kids:
            parts.append('<div class="toc-l1-body">')
            for l2 in kids:
                l2_id, l2_kids = l2["id"], l2.get("children") or []
                tog2 = '<button class="toc-tog" type="button" aria-label="展开或折叠小节">▸</button>' if l2_kids else '<span class="toc-dot">·</span>'
                parts.append(f'<div class="toc-l2" data-core="{"1" if l2.get("core") else "0"}" data-has-core-kp="{"1" if l2.get("has_core_kp") else "0"}"><div class="toc-row toc-row-2">{tog2}<a class="toc-link" href="#{esc(l2_id)}" data-target="{esc(l2_id)}">{esc(l2["title"])}</a></div>')
                if l2_kids:
                    parts.append('<div class="toc-l2-body">' + "".join(f'<div class="toc-row toc-row-3" data-core="{"1" if l3.get("core") else "0"}"><a class="toc-link" href="#{esc(l3["id"])}" data-target="{esc(l3["id"])}">{esc(l3["title"])}</a></div>' for l3 in l2_kids) + "</div>")
                parts.append("</div>")
            parts.append("</div>")
        parts.append("</div>")
    return "\n".join(parts)


def build_html_document(
    chapters: Sequence[Dict[str, Any]], summaries: Dict[str, Any], cfg: Dict[str, Any], workspace: Path,
    out_prefix: str, res_dir: Optional[Path] = None, res_folder_name: str = "", for_pdf: bool = False,
    single_file: bool = False, outline_depth: str = "auto", include_cover: bool = True,
    include_globals: bool = True, include_appendix: bool = True, page_map: Optional[Dict[str, int]] = None,
    pdf_img_max_w: Optional[int] = None, pdf_img_quality: Optional[int] = None,
) -> Dict[str, Any]:
    workspace = Path(workspace).resolve()
    img_meta, missing_imgs = export_web_images(
        chapters=chapters, workspace=workspace, res_dir=res_dir, res_folder_name=res_folder_name,
        single_file=single_file, for_pdf=for_pdf, pdf_img_max_w=pdf_img_max_w, pdf_img_quality=pdf_img_quality,
    )
    course_name = str(cfg.get("course_name") or out_prefix)
    subtitle = str(cfg.get("subtitle") or "精选配图 · 重点高亮 · 教练合一复习笔记")
    outline_spec: List[Dict[str, Any]] = []
    toc_tree: List[Dict[str, Any]] = []
    main_parts: List[str] = []
    sec_id_map: Dict[str, str] = {}
    id_alloc = DOMIdAllocator()
    focus_index = analyze_course_focus(chapters)

    # Pass 1 & 2: Allocate global unique DOM IDs for chapters/sections/KPs/mock exercises
    ch_dom_ids: Dict[int, str] = {}
    sec_dom_ids: Dict[Tuple[int, int], str] = {}
    kp_dom_ids: Dict[Tuple[int, str], str] = {}
    kp_id_flat_map: Dict[str, str] = {}
    kp_index_dom: Dict[Tuple[int, int, int], str] = {}
    ch_ex_dom_ids: Dict[Tuple[int, int], Tuple[str, str]] = {}
    kp_dom_to_related_exs: Dict[str, List[Tuple[str, str]]] = {}

    kp_seq = 0
    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        ch_dom_ids[ch_idx] = id_alloc.alloc(f"ch-{cnum}", "ch")
        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sid = str(sec.get("sec_id", "")).strip()
            dom_sid = id_alloc.alloc(f"sec-{cnum}-{slug(raw_sid)}", "sec")
            sec_dom_ids[(ch_idx, sec_idx)] = dom_sid
            if raw_sid and raw_sid not in sec_id_map:
                sec_id_map[raw_sid] = dom_sid
            for kp_idx, kp in enumerate(sec.get("knowledge_points", []) or []):
                kp_seq += 1
                kid = id_alloc.alloc(f"kp-{kp_seq}", "kp")
                kp_index_dom[(ch_idx, sec_idx, kp_idx)] = kid
                if (rkid := str(kp.get("kp_id", "")).strip()):
                    kp_dom_ids[(cnum, rkid)] = kid
                    kp_id_flat_map.setdefault(rkid, kid)

    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        for ex_idx, ex in enumerate(list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])):
            if not isinstance(ex, dict):
                continue
            ex_dom = id_alloc.alloc(str(ex.get("id") or f"ex-ch{cnum}-{ex_idx + 1}"), "ex")
            ex_lbl = str(ex.get("number") or ex.get("title") or f"模拟练习 {ex_idx + 1}").strip()
            ch_ex_dom_ids[(ch_idx, ex_idx)] = (ex_dom, ex_lbl)
            rkp = ex.get("related_kp")
            for rk in ([rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])):
                if (rk_s := str(rk).strip()) and (target := kp_dom_ids.get((cnum, rk_s)) or kp_id_flat_map.get(rk_s)):
                    kp_dom_to_related_exs.setdefault(target, []).append((ex_dom, ex_lbl))

    total_secs = sum(len(ch.get("sections", []) or []) for ch in chapters)
    total_exercises = sum(
        len(ch.get("mock_exercises", []) or []) + len(ch.get("exercises", []) or [])
        + sum(len(s.get("exercises", []) or []) + sum(len(k.get("exercises", []) or []) for k in (s.get("knowledge_points") or [])) for s in (ch.get("sections") or []))
        for ch in chapters
    )
    has_any_ex_refs = any(
        bool(ch.get("exercise_refs")) or any(bool(s.get("exercise_refs")) or any(bool(k.get("exercise_refs")) for k in (s.get("knowledge_points") or [])) for s in (ch.get("sections") or []))
        for ch in chapters
    )

    if include_cover:
        cover_id = id_alloc.alloc("sec-cover", "sec")
        outline_spec.append({"level": 1, "title": "封面与概览", "token": cover_id, "match": out_prefix})
        toc_tree.append({"id": cover_id, "title": "封面 · 概览", "core": False, "children": []})
        guide = "" if for_pdf else '<div class="cover-guide no-print">快捷键：<code>★</code> 聚焦核心，<code>盲刷</code> 逐题自测，<code>/</code> 全文搜索，点击代码块右上角一键复制。</div>'
        main_parts.append(
            f'<section id="{esc(cover_id)}" class="cover-hero chapter-block" data-toc-id="{esc(cover_id)}">{anchor_div(cover_id)}'
            f'<h1 class="cover-title">{esc(out_prefix)}</h1><div class="cover-sub">{esc(subtitle)}</div>'
            f'<div class="cover-meta"><strong>{esc(course_name)}</strong> · {len(chapters)} 章 {total_secs} 节 · {kp_seq} 个知识点 · {len(img_meta)} 张配图 · {total_exercises} 道练习</div>'
            f'{guide}</section>'
        )

    has_any_core, inline_ex_seq, svg_salt_seq = False, [0], [0]
    chapter_filter_opts = ['<option value="all">全部章节</option>']

    for ch_idx, ch in enumerate(chapters):
        cnum, cid = ch["chapter_num"], ch_dom_ids[ch_idx]
        ch_title = format_chapter_heading(cnum, ch["chapter_title"])
        chapter_filter_opts.append(f'<option value="{esc(cnum)}">{esc(ch_title)}</option>')
        outline_spec.append({"level": 1, "title": ch_title, "token": cid, "match": ch_title})
        ch_toc: Dict[str, Any] = {"id": cid, "title": ch_title, "core": False, "children": []}
        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        ch_refs = ch.get("exercise_refs") or []
        ch_has_ex = bool(ch_mock_exs or ch_refs) or any(bool(s.get("exercises") or s.get("exercise_refs")) or any(bool(k.get("exercises") or k.get("exercise_refs")) for k in (s.get("knowledge_points") or [])) for s in (ch.get("sections") or []))

        first_cls = " is-first-block" if (ch_idx == 0 and not include_cover) else ""
        ch_html = [f'<section id="{esc(cid)}" class="chapter-block{first_cls}" data-toc-id="{esc(cid)}" data-ch="{esc(cnum)}" data-has-ex="{"1" if ch_has_ex else "0"}">', anchor_div(cid), f'<h1 class="ch-title">{esc(ch_title)}</h1>']
        if ch.get("ppt_range"):
            ch_html.append(f'<div class="ppt-range-line">课件范围：{esc(ch["ppt_range"])}</div>')

        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named")):
            sc_t = strip_rich_markup(sc.get("title") or f"第{cnum}章 复习大纲高频考点")
            ch_html.append(
                f'<div class="ch-syllabus-card search-unit" data-title="{esc(sc_t)}" data-crumb="{esc(ch_title)}"><div class="ch-syl-head">★ {esc(sc_t)}</div>'
                + (f'<ul class="ch-syl-ul">{"".join(f"<li>{render_rich_inline(x)}</li>" for x in sc["core"])}</ul>' if sc.get("core") else "")
                + (f'<div><strong>一般考点：</strong>{render_rich_inline("；".join(sc["exam"]))}</div>' if sc.get("exam") else "")
                + (f'<div style="margin-top:6px;">点名习题 / 实验：{" · ".join(f"<span class=badge-ex>{esc(x)}</span>" for x in sc["named"])}</div>' if sc.get("named") else "") + "</div>"
            )
        if ch_refs and (rh := render_exercise_refs_html(ch_refs, heading="本章大纲点名 · 书本自查题（原题见教材，自行翻书）", is_chapter=True, crumb=ch_title)):
            ch_html.append(rh)

        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sid, sid = str(sec.get("sec_id", "")).strip(), sec_dom_ids[(ch_idx, sec_idx)]
            sec_title_clean = strip_rich_markup(sec["sec_title"])
            sec_title_full = f"{raw_sid} {sec_title_clean}".strip()
            s_lvl = str(sec.get("exam_level", "") or "").strip().lower()
            s_core, s_named = s_lvl == "core", sec.get("named_exercises") or []
            has_any_core = has_any_core or s_core or bool(s_named)

            s_badges = ('<span class="badge badge-core">★ 考纲考点</span>' if s_core else ('<span class="badge badge-exam">考纲考点</span>' if s_lvl == "exam" else ""))
            s_badges += "".join(f'<span class="badge badge-ex">{esc(x)}</span>' for x in s_named if str(x).strip()) + format_source_pill(sec.get("ppt_source"), sec.get("source_slides"))
            outline_spec.append({"level": 2, "title": ("★ " if s_core else "") + sec_title_full, "token": sid, "match": sec_title_full})
            sec_toc: Dict[str, Any] = {"id": sid, "title": ("★ " if s_core else "") + sec_title_full, "core": s_core, "children": []}
            sec_units, sec_has_core_child, sec_has_ex = [], False, False
            kps_list = sec.get("knowledge_points", []) or []

            for kp_idx, kp in enumerate(kps_list):
                kid = kp_index_dom[(ch_idx, sec_idx, kp_idx)]
                raw_kid, kp_t_clean = str(kp.get("kp_id", "")).strip(), strip_rich_markup(kp["kp_title"])
                kp_t_base = f"{raw_kid} {kp_t_clean}".strip()
                k_lvl = str(kp.get("exam_level", "") or "").strip().lower()
                k_core, k_named = k_lvl == "core", kp.get("named_exercises") or []
                is_kp_hi = k_core or bool(k_named)
                if is_kp_hi:
                    sec_has_core_child = has_any_core = True
                emit_l3 = (outline_depth == "3") or (outline_depth == "auto" and (len(kps_list) > 1 or kp_t_clean != sec_title_clean))
                if emit_l3:
                    outline_spec.append({"level": 3, "title": ("★ " if k_core else "") + kp_t_base, "token": kid, "match": kp_t_base})

                k_badges = ('<span class="badge badge-core">★ 考纲核心重点</span>' if k_core else ('<span class="badge badge-exam">考纲考点</span>' if k_lvl == "exam" else ""))
                k_badges += "".join(f'<span class="badge badge-ex">{esc(x)}</span>' for x in k_named if str(x).strip()) + format_source_pill(kp.get("ppt_source"), kp.get("source_slides"))
                kp_body = _render_kp_body(kp, img_meta, for_pdf=for_pdf, svg_salt_seq=svg_salt_seq)
                kp_body_html = annotate_html_highlights("\n".join(kp_body), focus_index, kp_context=kp)
                kp_has_ex = bool(kp.get("exercises") or kp.get("exercise_refs"))
                kp_extra: List[str] = []
                if kp_has_ex and (ex_blk := _render_inline_ex_block(kp.get("exercises") or [], kp.get("exercise_refs") or [], "随堂练习与解析", "随堂练习与书本自查", f"{ch_title} / {kp_t_base}", cnum, img_meta, id_alloc, for_pdf, svg_salt_seq, inline_ex_seq)):
                    sec_has_ex = True
                    kp_extra.append(annotate_html_highlights(ex_blk, focus_index, kp_context=None))
                if (rel_exs := kp_dom_to_related_exs.get(kid, [])):
                    kp_extra.append('<div class="rel-ex-bar"><span>对应模拟练习：</span>' + " ".join(f'<a class="jump-link" href="#{esc(ed)}">{esc(el)}</a>' for ed, el in rel_exs) + "</div>")
                kp_mastery = "" if for_pdf else f'<span class="kp-mastery-bar no-print"><button type="button" class="btn-kp-state" data-kp-mastery="{esc(kid)}">○ 标记掌握</button></span>'
                sec_units.append(
                    f'<div class="kp-wrap search-unit nav-unit" id="{esc(kid)}" data-toc-id="{esc(kid)}" data-kp-id="{esc(kid)}" data-exam-level="{esc(k_lvl)}" data-ch="{esc(cnum)}" tabindex="-1" data-core="{"1" if is_kp_hi else "0"}" data-has-ex="{"1" if kp_has_ex else "0"}" data-title="{esc(kp_t_base)}" data-crumb="{esc(ch_title + " / " + sec_title_full)}">'
                    + (anchor_div(kid) if (emit_l3 or for_pdf) else "")
                    + f'<h3 class="kp-title"><span>{esc(kp_t_base)}</span>{k_badges}{kp_mastery}</h3>' + kp_body_html + (("\n" + "\n".join(kp_extra)) if kp_extra else "") + "</div>"
                )
                if emit_l3:
                    sec_toc["children"].append({"id": kid, "title": ("★ " if k_core else "") + kp_t_base, "core": is_kp_hi})

            if (sec.get("exercises") or sec.get("exercise_refs")) and (s_blk := _render_inline_ex_block(sec.get("exercises") or [], sec.get("exercise_refs") or [], "本节随堂练习与解析", "本节随堂练习与书本自查", f"{ch_title} / {sec_title_full}", cnum, img_meta, id_alloc, for_pdf, svg_salt_seq, inline_ex_seq)):
                sec_has_ex = True
                sec_units.append(annotate_html_highlights(s_blk, focus_index, kp_context=None))

            keep_core = s_core or sec_has_core_child or bool(s_named)
            sec_toc["core"], sec_toc["has_core_kp"] = keep_core, sec_has_core_child
            sec_sum = render_rich_block(sec.get("summary"))
            ch_html.append(
                f'<div class="sec-block{" sec-is-core" if s_core else ""}" id="{esc(sid)}" data-toc-id="{esc(sid)}" data-core="{"1" if keep_core else "0"}" data-has-core-kp="{"1" if sec_has_core_child else "0"}" data-has-ex="{"1" if sec_has_ex else "0"}">'
                + anchor_div(sid) + f'<h2 class="sec-title{" is-core" if s_core else ""}"><span>{esc(sec_title_full)}</span>{s_badges}</h2>'
                + (f'<div class="sec-summary">{sec_sum}</div>' if sec_sum else "") + "\n".join(sec_units) + "</div>"
            )
            ch_toc["children"].append(sec_toc)

        if ch_mock_exs:
            ex_sid = id_alloc.alloc(f"sec-{cnum}-exercises", "sec")
            ex_stitle = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            ex_sout = f"本章模拟练习与解析 ({len(ch_mock_exs)}题)"
            outline_spec.append({"level": 2, "title": ex_sout, "token": ex_sid, "match": ex_stitle})
            ex_cards = []
            for ex_idx, ex in enumerate(ch_mock_exs):
                if not isinstance(ex, dict):
                    continue
                edom, elbl = ch_ex_dom_ids[(ch_idx, ex_idx)]
                rkp = ex.get("related_kp")
                links = [f'<a class="jump-link" href="#{esc(tgt)}">关联 {esc(rk_s)}</a>' if (tgt := kp_dom_ids.get((cnum, rk_s)) or kp_id_flat_map.get(rk_s)) else f'<span class="badge-exam">关联 {esc(rk_s)}</span>' for rk in ([rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])) if (rk_s := str(rk).strip())]
                ex_cards.append(annotate_html_highlights(render_exercise_card_html(ex, edom, elbl, img_meta, "".join(links), False, f"{ch_title} / 模拟练习", for_pdf, cnum, svg_salt_seq), focus_index, kp_context=None))
            ch_html.append(f'<div class="sec-block ch-exercises-sec" id="{esc(ex_sid)}" data-toc-id="{esc(ex_sid)}" data-core="1" data-has-core-kp="1" data-has-ex="1">{anchor_div(ex_sid)}<h2 class="sec-title"><span>{esc(ex_stitle)}</span></h2>{"".join(ex_cards)}</div>')
            ch_toc["children"].append({"id": ex_sid, "title": ex_sout, "core": True, "children": []})

        ch_html.append("</section>")
        main_parts.append("\n".join(ch_html))
        toc_tree.append(ch_toc)

    if include_globals and any(summaries.get(k) for k in ("terms", "formulas", "protocols", "comparisons")):
        sm_id = id_alloc.alloc("sum-main", "sum")
        outline_spec.append({"level": 1, "title": "全书精华汇总", "token": sm_id, "match": "全书精华汇总"})
        sum_toc: Dict[str, Any] = {"id": sm_id, "title": "全书精华汇总", "core": True, "children": []}
        s_parts = [f'<section id="{esc(sm_id)}" class="chapter-block" data-toc-id="{esc(sm_id)}" data-has-ex="0">', anchor_div(sm_id), '<h1 class="ch-title">全书精华汇总（术语 · 公式 · 机制 · 对比）</h1>']
        for key, label, headers, row_fn in (
            ("terms", "核心术语汇总", ["章节", "术语", "缩写", "精确释义"], lambda x: [x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")]),
            ("formulas", "核心公式汇总", ["章节", "公式", "表达式", "变量与条件"], lambda x: [x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()]),
            ("protocols", "核心机制与协议汇总", ["章节", "名称", "层次 / 范围", "要点"], lambda x: [x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")]),
        ):
            if summaries.get(key):
                sub_id = id_alloc.alloc(f"sum-{key}", "sum")
                outline_spec.append({"level": 2, "title": label, "token": sub_id, "match": label})
                s_parts.append(f'<div class="sec-block" id="{esc(sub_id)}" data-toc-id="{esc(sub_id)}" data-core="1" data-has-core-kp="1">{anchor_div(sub_id)}<h2 class="sum-sec">{label}</h2>{render_table_html(headers, [row_fn(x) for x in summaries[key]])}</div>')
                sum_toc["children"].append({"id": sub_id, "title": label, "core": True, "children": []})
        if summaries.get("comparisons"):
            sc_id = id_alloc.alloc("sum-comp", "sum")
            outline_spec.append({"level": 2, "title": "重要对比辨析汇总", "token": sc_id, "match": "重要对比辨析汇总"})
            s_parts.append(f'<div class="sec-block" id="{esc(sc_id)}" data-toc-id="{esc(sc_id)}" data-core="1" data-has-core-kp="1">{anchor_div(sc_id)}<h2 class="sum-sec">重要对比辨析汇总</h2>')
            for i_c, comp in enumerate(summaries["comparisons"], 1):
                s_parts.append(f'<h3 class="sub-title">[{esc(comp.get("chapter", ""))}] {esc(strip_rich_markup(comp.get("title") or f"对比辨析 {i_c}"))}</h3>{render_table_html(comp.get("headers") or [], comp.get("rows") or [])}')
            s_parts.append("</div>")
            sum_toc["children"].append({"id": sc_id, "title": "重要对比辨析汇总", "core": True, "children": []})
        s_parts.append("</section>")
        main_parts.append("\n".join(s_parts))
        toc_tree.append(sum_toc)

    app_html, app_toc, chk_count = _build_appendix_html(
        cfg.get("appendix") or {} if include_appendix else {}, sec_id_map, outline_spec, outline_depth,
        kp_id_flat_map=kp_id_flat_map, for_pdf=for_pdf, page_map=page_map, id_alloc=id_alloc,
    )
    if app_html and app_toc:
        main_parts.append(app_html)
        toc_tree.append(app_toc)

    key_hash = hashlib.md5(out_prefix.encode("utf-8")).hexdigest()[:10]
    quiz_btns = ('<button class="btn" id="quizOnlyBtn" type="button" title="只看习题">题<span class="hide-xs">目</span></button>' if (total_exercises > 0 or has_any_ex_refs) else "") + (
        '<button class="btn" id="blindQuizBtn" type="button" title="进入盲刷卡片">盲<span class="hide-xs">刷</span></button><button class="btn hide-xs" id="toggleAllAnsBtn" type="button">展开答案</button>' if total_exercises > 0 else ""
    )
    full_html = substitute_template(
        TEMPLATE_HTML,
        {
            "<!--__BODY_CLASS__-->": ' class="pdf-export"' if for_pdf else "",
            "<!--__PAGE_TITLE__-->": esc(out_prefix if for_pdf else f"{out_prefix}（网页版）"),
            "<!--__BRAND_TEXT__-->": esc(course_name),
            "<!--__QUIZ_BTNS__-->": quiz_btns,
            "<!--__CHAPTER_OPTS__-->": "".join(chapter_filter_opts),
            "<!--__CORE_BANNER_TEXT__-->": esc("★ 当前处于考前冲刺重点模式：已聚焦大纲核心重点与练习" if has_any_core else "★ 当前未标注核心重点（exam_level='core'），点击右侧恢复全书"),
            "<!--__TOC_NAV__-->": _build_toc_nav_html(toc_tree),
            "<!--__MAIN_CONTENT__-->": "\n".join(main_parts),
            "__STORE_KEY_JS__": _safe_js_json(f"starnote_web_state_{key_hash}_v3"),
            "__CHK_KEY_JS__": _safe_js_json(f"starnote_web_chk_{key_hash}_v3"),
            "__FOCUS_TERMS_JS__": _safe_js_json(focus_index.get("top_terms") or []),
        },
    )
    return {"html": full_html, "outline_spec": outline_spec, "image_count": len(img_meta), "missing_images": missing_imgs, "checklist_count": chk_count, "exercise_count": total_exercises}


def export_web_reader(
    chapters: Sequence[Dict[str, Any]], summaries: Dict[str, Any], cfg: Dict[str, Any], workspace: Path,
    out_prefix: str, out_dir: Optional[Path] = None, single_file: bool = True, outline_depth: str = "auto",
    include_globals: bool = False, page_map: Optional[Dict[str, int]] = None,
) -> Dict[str, Any]:
    workspace = Path(workspace).resolve()
    target_dir = Path(out_dir).resolve() if out_dir is not None else workspace
    target_dir.mkdir(parents=True, exist_ok=True)
    res_folder_name = f"{out_prefix}_网页版资源"
    res_dir = None if single_file else (target_dir / res_folder_name)
    out_html = target_dir / f"{out_prefix}_网页版.html"
    res = build_html_document(
        chapters=chapters, summaries=summaries, cfg=cfg, workspace=workspace, out_prefix=out_prefix,
        res_dir=res_dir, res_folder_name=res_folder_name, for_pdf=False, single_file=single_file,
        outline_depth=outline_depth, include_cover=True, include_globals=include_globals, include_appendix=True, page_map=page_map,
    )
    out_html.write_text(res["html"], encoding="utf-8")
    print(f"[WEB] 已生成：{out_html.name}（{out_html.stat().st_size / 1024:.1f} KB，{'单文件内嵌' if single_file else res_folder_name}，图片 {res['image_count']} 张，练习 {res['exercise_count']} 道）")
    return {"html_path": out_html, "res_dir": res_dir or target_dir, "image_count": res["image_count"], "missing_images": res["missing_images"], "checklist_count": res["checklist_count"], "exercise_count": res["exercise_count"]}


def verify_web_output(html_path: Path) -> List[str]:
    errs: List[str] = []
    if not html_path.exists():
        return [f"{html_path.name}: 网页版 HTML 文件不存在"]
    content = html_path.read_text(encoding="utf-8")
    if len(content) < 500:
        errs.append(f"{html_path.name}: HTML 内容异常过短")
    base_dir = html_path.parent
    broken = [
        src for src in re.findall(r'<img\b[^>]*\bsrc="([^"]+)"', content)
        if src and not src.startswith(("http://", "https://", "data:", "file://")) and not (base_dir / unquote(src).lstrip("./")).is_file()
    ]
    if broken:
        errs.append(f"{html_path.name}: 存在 {len(broken)} 处图片死链 -> {broken[:5]}")
    if "<script>" not in content or "</script>" not in content:
        errs.append(f"{html_path.name}: 缺少内嵌交互脚本 <script>")
    ext_cdn = re.findall(r'<(?:script|link)\b[^>]+(?:src|href)=["\'](https?://[^"\']+)["\']', content, re.IGNORECASE)
    if ext_cdn:
        errs.append(f"{html_path.name}: 检测到外部 CDN 引用（违反 100% 离线要求）-> {ext_cdn[:5]}")
    dom_only = re.sub(r"<script\b[^>]*>.*?</script>", "", content, flags=re.I | re.S)
    dom_ids = re.findall(r'(?<![\w-])id="([^"]+)"', dom_only)
    dup_ids = sorted({i for i in dom_ids if dom_ids.count(i) > 1})
    if dup_ids:
        errs.append(f"{html_path.name}: 存在重复 DOM id -> {dup_ids[:5]}")
    id_set = set(dom_ids)
    broken_h = [h for h in re.findall(r'<a\b[^>]*\bhref="#([^"]+)"', dom_only) if h not in id_set]
    if broken_h:
        errs.append(f"{html_path.name}: 存在 {len(broken_h)} 处内部锚点死链 -> {broken_h[:5]}")
    return errs
