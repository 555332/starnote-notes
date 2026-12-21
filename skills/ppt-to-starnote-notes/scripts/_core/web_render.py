#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified HTML/Web renderer for ppt-to-starnote-notes v4.5:
- Single-pass template substitution (no placeholder collisions with user content)
- Global unique + CSS-safe DOM ID allocator across cover/chapters/sections/KPs/exercises/appendix/checklist
- DOM IDs assigned to reference-only exercises so KP <-> exercise links never dangle
- Cross-chapter bidirectional related_kp resolution
- Safe workspace-relative image resolution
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


def slug(text: str) -> str:
    s = re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "-", str(text)).strip("-")
    return s or "sec"


class DOMIdAllocator:
    """Global unique + CSS-safe HTML DOM ID allocator."""

    _RE_UNSAFE = re.compile(r"[^A-Za-z0-9_-]+")

    def __init__(self, reserved: Iterable[str] = STATIC_TEMPLATE_IDS) -> None:
        self._used: set[str] = set(reserved)

    def _sanitize(self, raw: str, fallback_prefix: str = "id") -> str:
        s = str(raw or "").strip()
        cleaned = self._RE_UNSAFE.sub("-", s).strip("-_")
        if not cleaned:
            digest = hashlib.md5(s.encode("utf-8")).hexdigest()[:8] if s else "item"
            cleaned = f"{fallback_prefix}-{digest}"
        if not cleaned[0].isalpha():
            cleaned = f"{fallback_prefix}-{cleaned}"
        return cleaned

    def alloc(self, raw_base: str, fallback_prefix: str = "id") -> str:
        base = self._sanitize(raw_base, fallback_prefix=fallback_prefix)
        cand = base
        n = 2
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
    ranges: List[str] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"P{start}" if start == prev else f"P{start}–P{prev}")
            start = prev = n
    ranges.append(f"P{start}" if start == prev else f"P{start}–P{prev}")
    return f'<span class="badge badge-src">{", ".join(ranges)}</span>'


def format_source_pill(ppt_source: Any, slides: Any) -> str:
    """Prefer human-readable original PPT source (e.g. 'L4-2 P4–P10') over bare slide numbers."""
    src = str(ppt_source or "").strip()
    if src:
        return f'<span class="badge badge-src">{esc(src)}</span>'
    return format_slides_pill(slides)


def _supports_webp() -> bool:
    try:
        from PIL import features

        return bool(features.check("webp"))
    except Exception:
        return False


def _collect_needed_images(chapters: Sequence[Dict[str, Any]]) -> Dict[str, bool]:
    """Return map of workspace-relative image path -> is_aux across all KPs & exercises."""
    needed: Dict[str, bool] = {}

    def _scan_ex_list(ex_list: Any) -> None:
        for ex in ex_list or []:
            if not isinstance(ex, dict):
                continue
            for fig in ex.get("figures", []) or []:
                if not isinstance(fig, dict):
                    continue
                if isinstance(fig.get("svg_spec"), dict) and not str(fig.get("file", "") or "").strip():
                    continue
                rel = str(fig.get("file", "") or "").replace("\\", "/").strip()
                if rel:
                    is_aux = bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", ""))
                    needed[rel] = needed.get(rel, False) or is_aux

    for ch in chapters:
        for sec in ch.get("sections", []) or []:
            for kp in sec.get("knowledge_points", []) or []:
                for oimg in kp.get("original_images", []) or []:
                    if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
                        continue
                    rel = str(oimg.get("file", "") or "").replace("\\", "/").strip()
                    if rel:
                        needed[rel] = needed.get(rel, False)
                for aimg in kp.get("aux_figures", []) or []:
                    if not isinstance(aimg, dict):
                        continue
                    if isinstance(aimg.get("svg_spec"), dict) and not str(aimg.get("file", "") or "").strip():
                        continue
                    rel = str(aimg.get("file", "") or "").replace("\\", "/").strip()
                    if rel:
                        needed[rel] = True
                _scan_ex_list(kp.get("exercises"))
            _scan_ex_list(sec.get("exercises"))
        _scan_ex_list(ch.get("mock_exercises"))
        _scan_ex_list(ch.get("exercises"))
    return needed


def _encode_image_bytes(
    src_full: Path,
    max_w: int,
    quality: int,
    prefer_webp: bool,
) -> Tuple[bytes, str, int, int]:
    """Return (encoded_bytes, ext_without_dot, orig_w, orig_h)."""
    with Image.open(src_full) as im:
        orig_w, orig_h = im.size
        work = im
        if work.width > max_w:
            new_h = max(1, int(round(work.height * max_w / work.width)))
            work = work.resize((max_w, new_h), Image.Resampling.LANCZOS)

        buf = io.BytesIO()
        if prefer_webp:
            try:
                if work.mode == "P":
                    work = work.convert("RGBA")
                elif work.mode not in ("RGB", "RGBA"):
                    work = work.convert("RGB")
                work.save(buf, "WEBP", quality=quality, method=4)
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
    total_bytes = 0
    exported_new = 0
    fallback_to_jpeg = False

    out_img_dir: Optional[Path] = None
    if not single_file:
        assert res_dir is not None
        out_img_dir = res_dir / "imgs"
        out_img_dir.mkdir(parents=True, exist_ok=True)

    # Pre-resolve tasks deterministically before parallel encoding
    tasks: List[Tuple[int, str, Path, int, int, bool]] = []
    for idx, (rel_path, is_aux) in enumerate(sorted(needed.items()), 1):
        src_full, path_err = safe_workspace_relpath(workspace, rel_path)
        if path_err or src_full is None or not src_full.exists() or not src_full.is_file():
            missing.append(rel_path)
            continue

        if for_pdf:
            if pdf_img_max_w is not None and pdf_img_max_w > 0:
                max_w = max(pdf_img_max_w, 1200) if is_aux else pdf_img_max_w
            else:
                max_w = 1600 if is_aux else 1300
            if pdf_img_quality is not None and pdf_img_quality > 0:
                quality = max(pdf_img_quality, 80) if is_aux else pdf_img_quality
            else:
                quality = 88 if is_aux else 84
        else:
            max_w = 1500 if is_aux else 1100
            quality = 85 if is_aux else 80
        tasks.append((idx, rel_path, src_full, max_w, quality, is_aux))

    has_custom_pdf_opts = bool(
        for_pdf
        and (
            (pdf_img_max_w is not None and pdf_img_max_w > 0)
            or (pdf_img_quality is not None and pdf_img_quality > 0)
        )
    )
    _SAFE_STEM_RE = re.compile(r"[^0-9a-zA-Z_-]+")

    def _process_one(
        item: Tuple[int, str, Path, int, int, bool],
    ) -> Tuple[str, Dict[str, Any], int, int, bool]:
        idx, rel_path, src_full, max_w, quality, _is_aux = item
        if single_file:
            data, ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            mime = "image/webp" if ext == "webp" else "image/jpeg"
            b64 = base64.b64encode(data).decode("ascii")
            return (
                rel_path,
                {
                    "src": f"data:{mime};base64,{b64}",
                    "raw_rel": rel_path,
                    "w": orig_w,
                    "h": orig_h,
                    "out_file": None,
                },
                len(data),
                1,
                use_webp and ext != "webp",
            )

        assert out_img_dir is not None
        hash_src = f"{rel_path}|w={max_w}|q={quality}" if has_custom_pdf_opts else rel_path
        short_hash = hashlib.md5(hash_src.encode("utf-8")).hexdigest()[:8]
        safe_stem = _SAFE_STEM_RE.sub("_", src_full.stem).strip("_")[:28] or f"fig{idx:03d}"
        ext = "webp" if use_webp else "jpg"
        out_name = f"{safe_stem}_{short_hash}.{ext}"
        out_full = out_img_dir / out_name
        src_mtime = src_full.stat().st_mtime

        is_fresh = out_full.exists() and out_full.stat().st_size > 0 and out_full.stat().st_mtime >= src_mtime
        used_fallback = False
        is_new = 0
        if is_fresh:
            # Header-only read (no full pixel decode) when reusing cached output file
            with Image.open(src_full) as im0:
                orig_w, orig_h = im0.size
        else:
            # Single open+decode+encode path (eliminates prior double Image.open)
            data, actual_ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            if actual_ext != ext:
                used_fallback = use_webp
                ext = actual_ext
                out_name = f"{safe_stem}_{short_hash}.{ext}"
                out_full = out_img_dir / out_name
            out_full.write_bytes(data)
            is_new = 1

        fsize = out_full.stat().st_size
        web_src = (
            out_full.resolve().as_uri()
            if for_pdf
            else f"./{quote(res_folder_name, safe='')}/imgs/{quote(out_name, safe='')}"
        )
        return (
            rel_path,
            {
                "src": web_src,
                "raw_rel": f"{res_folder_name}/imgs/{out_name}",
                "w": orig_w,
                "h": orig_h,
                "out_file": out_full,
            },
            fsize,
            is_new,
            used_fallback,
        )

    if len(tasks) >= 4:
        workers = min(8, max(2, os.cpu_count() or 2), len(tasks))
        with ThreadPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(_process_one, tasks))
    else:
        results = [_process_one(t) for t in tasks]

    for rel_path, meta, fsize, is_new, used_fallback in results:
        img_meta[rel_path] = meta
        total_bytes += fsize
        exported_new += is_new
        if used_fallback:
            fallback_to_jpeg = True

    if fallback_to_jpeg:
        use_webp = False

    mode_lbl = "PDF-IMG" if for_pdf else ("WEB-SINGLE" if single_file else "WEB-IMG")
    fmt_lbl = "WEBP" if use_webp else "JPEG"
    print(
        f"[{mode_lbl}] 已就绪 {len(img_meta)} 张图片（格式={fmt_lbl}，新转换={exported_new}，"
        f"总计={total_bytes / 1024 / 1024:.2f} MB）"
    )
    return img_meta, missing


def render_table_html(headers: Sequence[Any], rows: Sequence[Sequence[Any]]) -> str:
    if not headers and not rows:
        return ""
    parts = ['<div class="table-wrap"><table>']
    if headers:
        parts.append("<thead><tr>" + "".join(f"<th>{render_rich_inline(h, preserve_br=False)}</th>" for h in headers) + "</tr></thead>")
    parts.append("<tbody>")
    n_cols = len(headers) if headers else (max((len(r) for r in rows), default=0))
    for r in rows:
        cells = []
        for ci in range(n_cols):
            val = r[ci] if ci < len(r) else ""
            cells.append(f"<td>{render_rich_inline(val)}</td>")
        parts.append("<tr>" + "".join(cells) + "</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def render_figure_card(
    web_src: str,
    caption: str,
    is_aux: bool = False,
    cls_extra: str = "",
) -> str:
    aux_lbl = "辅助理解图" if is_aux else ""
    aux_badge = '<span class="aux-tag">辅助理解图</span>' if is_aux else ""
    cap_plain = strip_rich_markup(caption)
    cap_e = esc(cap_plain)
    cls = "fig-card" + (f" {cls_extra}" if cls_extra else "")
    return (
        f'<figure class="{cls}">'
        f'<img src="{esc(web_src)}" alt="{cap_e}" loading="lazy" decoding="async" '
        f'data-cap="{cap_e}" data-aux="{esc(aux_lbl)}">'
        f'<figcaption class="fig-cap">{aux_badge}{cap_e}</figcaption>'
        f"</figure>"
    )


def render_svg_figure_card(
    svg_spec: Dict[str, Any],
    caption: str,
    uid_salt: str = "",
) -> str:
    """Render a declarative inline SVG auxiliary figure card (zero raster loss, unique marker IDs)."""
    svg_html = render_svg_diagram(svg_spec, uid_salt=uid_salt)
    cap_plain = strip_rich_markup(caption or "非原图｜结构辅助图")
    cap_e = esc(cap_plain)
    return (
        '<figure class="fig-card fig-full is-aux svg-fig-card">'
        f"{svg_html}"
        f'<figcaption class="fig-cap"><span class="aux-tag">辅助理解图</span>{cap_e}</figcaption>'
        "</figure>"
    )


def render_image_list_html(
    orig_imgs: Sequence[Dict[str, Any]],
    aux_imgs: Sequence[Dict[str, Any]],
    img_meta: Dict[str, Dict[str, Any]],
    svg_salt_seq: Optional[List[int]] = None,
) -> str:
    parts: List[str] = []
    normal_buf: List[Tuple[str, str, float]] = []

    def flush_normal() -> None:
        nonlocal normal_buf
        if not normal_buf:
            return
        idx = 0
        while idx + 1 < len(normal_buf):
            s1, c1, _ = normal_buf[idx]
            s2, c2, _ = normal_buf[idx + 1]
            parts.append(
                '<div class="fig-row fig-grid-2">'
                + render_figure_card(s1, c1, is_aux=False)
                + render_figure_card(s2, c2, is_aux=False)
                + "</div>"
            )
            idx += 2
        if idx < len(normal_buf):
            s1, c1, r1 = normal_buf[idx]
            cls_single = "fig-single-compact" if r1 <= 1.35 else "fig-single-normal"
            parts.append(
                '<div class="fig-row">'
                + render_figure_card(s1, c1, is_aux=False, cls_extra=cls_single)
                + "</div>"
            )
        normal_buf = []

    for oimg in orig_imgs or []:
        if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
            continue
        rel = str(oimg.get("file", "") or "").replace("\\", "/").strip()
        meta = img_meta.get(rel)
        if not meta:
            continue
        cap = compact_orig_caption(oimg)
        ratio = meta["w"] / max(1.0, float(meta["h"]))
        force_full = str(oimg.get("layout", "") or "").strip().lower() == "full"
        if ratio > 2.3 or force_full:
            flush_normal()
            parts.append(
                '<div class="fig-row">'
                + render_figure_card(meta["src"], cap, is_aux=False, cls_extra="fig-full")
                + "</div>"
            )
        else:
            normal_buf.append((meta["src"], cap, ratio))

    flush_normal()

    for aimg in aux_imgs or []:
        if not isinstance(aimg, dict):
            continue
        cap = strip_rich_markup(aimg.get("caption", "非原图｜辅助理解图") or "")
        if aimg.get("legend") and len(str(aimg["legend"])) <= 60:
            cap = f"{cap}（{strip_rich_markup(aimg['legend'])}）"
        if isinstance(aimg.get("svg_spec"), dict):
            if svg_salt_seq is not None:
                svg_salt_seq[0] += 1
                salt = f"s{svg_salt_seq[0]}"
            else:
                salt = ""
            parts.append('<div class="fig-row">' + render_svg_figure_card(aimg["svg_spec"], cap, uid_salt=salt) + "</div>")
            continue
        rel = str(aimg.get("file", "") or "").replace("\\", "/").strip()
        meta = img_meta.get(rel)
        if not meta:
            continue
        parts.append(
            '<div class="fig-row">'
            + render_figure_card(meta["src"], cap, is_aux=True, cls_extra="fig-full is-aux")
            + "</div>"
        )

    return "\n".join(parts)


def render_kp_images_html(
    kp: Dict[str, Any],
    img_meta: Dict[str, Dict[str, Any]],
) -> str:
    return render_image_list_html(
        kp.get("original_images", []) or [],
        kp.get("aux_figures", []) or [],
        img_meta,
    )


def _norm_img_anchor(img: Dict[str, Any], kp: Dict[str, Any]) -> str:
    raw = str(img.get("after") or img.get("anchor") or img.get("position") or "").strip().lower()
    if not raw or raw in ("default", "auto", "inline"):
        return "_default"
    return raw


def _bucket_kp_images(
    kp: Dict[str, Any],
) -> Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]]:
    buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
    for oimg in kp.get("original_images", []) or []:
        if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
            continue
        key = _norm_img_anchor(oimg, kp)
        buckets.setdefault(key, ([], []))[0].append(oimg)
    for aimg in kp.get("aux_figures", []) or []:
        if not isinstance(aimg, dict):
            continue
        key = _norm_img_anchor(aimg, kp)
        buckets.setdefault(key, ([], []))[1].append(aimg)
    return buckets


def render_exercise_refs_html(
    refs: Sequence[Any],
    heading: str = "大纲点名 · 书本自查题（原题见教材，自行翻书）",
    is_chapter: bool = False,
    crumb: str = "",
    dom_id: str = "",
    kp_link_badges: str = "",
) -> str:
    items_html: List[str] = []
    for item in refs or []:
        if isinstance(item, str):
            title = item.strip()
            source = ""
            note = ""
        elif isinstance(item, dict):
            title = str(item.get("title") or item.get("number") or "").strip()
            source = str(item.get("source") or "").strip()
            note = str(item.get("syllabus_note") or item.get("note") or "").strip()
        else:
            continue
        if not title:
            continue
        src_html = f'<span class="ex-ref-src">{esc(source)}</span>' if source else ""
        note_html = f'<span class="ex-ref-note">{render_rich_inline(note, preserve_br=False)}</span>' if note else ""
        items_html.append(
            f'<li class="ex-ref-item">'
            f'<span class="ex-ref-title">{render_rich_inline(title, preserve_br=False)}</span>'
            f"{src_html}{note_html}"
            f"</li>"
        )
    if not items_html:
        return ""
    cls = "ex-ref-box ex-ref-chapter" if is_chapter else "ex-ref-box"
    if crumb:
        cls += " search-unit"
    id_attr = f' id="{esc(dom_id)}"' if dom_id else ""
    search_attrs = f' data-title="{esc(heading)}" data-crumb="{esc(crumb)}"' if crumb else ""
    badges_html = f" {kp_link_badges}" if kp_link_badges else ""
    return (
        f'<div class="{cls}"{id_attr}{search_attrs}>'
        f'<div class="ex-ref-head">📖 {esc(heading)}{badges_html}</div>'
        f'<ul class="ex-ref-list">{"".join(items_html)}</ul>'
        f"</div>"
    )


def _infer_origin_bucket(ex: Dict[str, Any], is_inline: bool = False) -> str:
    explicit = str(ex.get("origin") or "").strip().lower()
    if explicit in ("ppt_original", "bank_original", "teacher_qa"):
        return "original"
    if explicit in ("mock_inline", "mock_chapter", "mock_exam"):
        return "mock"
    if explicit == "textbook_ref" or ex.get("ref_only"):
        return "ref"
    lbl = f"{ex.get('type') or ''} {ex.get('number') or ''}"
    if "【原题" in lbl or "原题" in str(ex.get("type") or ""):
        return "original"
    if "【模拟题" in lbl or "模拟" in str(ex.get("type") or ""):
        return "mock"
    return "original" if is_inline else "mock"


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
        return render_exercise_refs_html(
            [ex],
            heading="大纲点名 · 书本自查题（原题见教材，自行翻书）",
            is_chapter=False,
            crumb=crumb,
            dom_id=dom_id,
            kp_link_badges=kp_link_badges,
        )
    num_lbl = str(ex.get("number") or default_num).strip()
    q_type = str(ex.get("type") or ("随堂练习" if is_inline else "模拟练习")).strip()
    syl_badge = '<span class="badge badge-core">★ 大纲点名</span>' if ex.get("syllabus_named") else ""
    slides_pill = format_source_pill(ex.get("ppt_source"), ex.get("source_slides"))
    origin_bucket = _infer_origin_bucket(ex, is_inline=is_inline)
    ch_attr = f' data-ch="{esc(chapter_num)}"' if str(chapter_num) != "" else ""

    stem_txt = ex.get("stem") or ex.get("question") or ""
    stem_html = render_rich_inline(stem_txt)

    opts = ex.get("options") or []
    opts_html = (
        '<ul class="q-options">'
        + "".join(f"<li>{render_rich_inline(o)}</li>" for o in opts)
        + "</ul>"
    ) if opts else ""

    orig_figs = []
    aux_figs = []
    for fig in ex.get("figures", []) or []:
        if not isinstance(fig, dict):
            continue
        if isinstance(fig.get("svg_spec"), dict) or bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", "")):
            aux_figs.append(fig)
        else:
            orig_figs.append(fig)

    side_fig_html = ""
    below_figs_html = ""
    has_svg_fig = any(isinstance(f.get("svg_spec"), dict) for f in aux_figs)
    all_valid_figs = [
        (f, False) for f in orig_figs if str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta
    ] + [
        (f, True) for f in aux_figs if not isinstance(f.get("svg_spec"), dict) and str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta
    ]
    if opts and len(all_valid_figs) == 1 and not has_svg_fig:
        f_obj, f_is_aux = all_valid_figs[0]
        f_rel = str(f_obj.get("file", "") or "").replace("\\", "/").strip()
        f_meta = img_meta[f_rel]
        f_ratio = f_meta["w"] / max(1.0, float(f_meta["h"]))
        if f_ratio <= 1.75:
            f_cap = strip_rich_markup(f_obj.get("caption", "") or "题干配图")
            side_fig_html = '<div class="q-side-fig">' + render_figure_card(f_meta["src"], f_cap, is_aux=f_is_aux, cls_extra="q-fig-card") + "</div>"
        else:
            below_figs_html = render_image_list_html(orig_figs, aux_figs, img_meta, svg_salt_seq=svg_salt_seq)
    elif all_valid_figs or has_svg_fig:
        below_figs_html = render_image_list_html(orig_figs, aux_figs, img_meta, svg_salt_seq=svg_salt_seq)

    ans_html = render_rich_inline(ex.get("answer", ""))
    ppt_expl = str(ex.get("ppt_explanation", "") or "").strip()
    base_expl = str(ex.get("explanation", "") or "").strip()
    supp_expl = str(ex.get("supplement_explanation", "") or "").strip()
    hint_txt = str(ex.get("teacher_hint", "") or "").strip()
    is_ai = bool(ex.get("ai_supplemented"))

    expl_rows: List[str] = []
    if ppt_expl:
        expl_rows.append(
            f'<div class="ans-row"><span class="ans-label">【原课件解析】</span>{render_rich_inline(ppt_expl)}</div>'
        )
        if supp_expl:
            expl_rows.append(
                f'<div class="ans-row"><span class="sup-badge">【补充解析】</span>{render_rich_inline(supp_expl)}</div>'
            )
    elif base_expl:
        badge = '<span class="ai-badge">【AI补充解析】</span>' if is_ai else ""
        expl_rows.append(
            f'<div class="ans-row"><span class="ans-label">【解析】</span>{badge}{render_rich_inline(base_expl)}</div>'
        )
        if supp_expl:
            expl_rows.append(
                f'<div class="ans-row"><span class="sup-badge">【补充解析】</span>{render_rich_inline(supp_expl)}</div>'
            )
    elif supp_expl:
        badge = '<span class="ai-badge">【AI补充解析】</span>' if is_ai else '<span class="sup-badge">【补充解析】</span>'
        expl_rows.append(f'<div class="ans-row">{badge}{render_rich_inline(supp_expl)}</div>')
    if hint_txt:
        expl_rows.append(
            f'<div class="ans-row ex-teacher-hint"><span class="teacher-badge">【讲师提示】</span>{render_rich_inline(hint_txt)}</div>'
        )

    inline_cls = " q-inline" if is_inline else ""
    title_plain = f"{num_lbl} {strip_rich_markup(stem_txt)[:36]}"
    q_body_inner = f'<div class="q-stem">{stem_html}</div>{opts_html}'
    if side_fig_html:
        q_body_html = f'<div class="q-body-split"><div class="q-body-main">{q_body_inner}</div>{side_fig_html}</div>'
    else:
        q_body_html = f"{q_body_inner}{below_figs_html}"
    ctrl_html = (
        '<button type="button" class="toggle-answer-btn no-print">查看参考答案与解析</button>'
        if for_pdf
        else (
            '<div class="q-ctrl-group no-print">'
            f'<button type="button" class="btn-grade btn-grade-ok" data-grade-ex="{esc(dom_id)}" data-state="mastered">✓ 会了</button>'
            f'<button type="button" class="btn-grade btn-grade-wrong" data-grade-ex="{esc(dom_id)}" data-state="wrong">✗ 标错题</button>'
            '<button type="button" class="toggle-answer-btn">查看参考答案与解析</button>'
            "</div>"
        )
    )
    return (
        f'<div class="question-card{inline_cls} search-unit nav-unit" id="{esc(dom_id)}" '
        f'data-ex-id="{esc(dom_id)}" data-origin="{esc(origin_bucket)}"{ch_attr} tabindex="-1" '
        f'data-title="{esc(title_plain)}" data-crumb="{esc(crumb)}">'
        f'<div class="question-head">'
        f'<div class="q-badges">'
        f'<span class="q-num">{esc(num_lbl)}</span>'
        f'<span class="q-type">{esc(q_type)}</span>'
        f"{syl_badge}{slides_pill}{kp_link_badges}"
        f"</div>"
        f"{ctrl_html}"
        f"</div>"
        f"{q_body_html}"
        f'<div class="answer-panel">'
        f'<div class="ans-row"><span class="ans-label">【参考答案】</span>{ans_html}</div>'
        f'{"".join(expl_rows)}'
        f"</div></div>"
    )


def _build_appendix_html(
    appendix: Dict[str, Any],
    sec_id_map: Dict[str, str],
    outline_spec: List[Dict[str, Any]],
    outline_depth: str,
    kp_id_flat_map: Optional[Dict[str, str]] = None,
    for_pdf: bool = False,
    page_map: Optional[Dict[str, int]] = None,
    id_alloc: Optional[DOMIdAllocator] = None,
) -> Tuple[str, Optional[Dict[str, Any]], int]:
    if not isinstance(appendix, dict):
        return "", None, 0
    has_any = any(appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms"))
    if not has_any:
        return "", None, 0

    alloc = id_alloc or DOMIdAllocator()
    kp_map = kp_id_flat_map or {}
    app_title = strip_rich_markup(appendix.get("title") or "复习大纲考前速查专题")
    app_sec_id = alloc.alloc("sec-appendix", fallback_prefix="app")
    toc_node: Dict[str, Any] = {"id": app_sec_id, "title": f"★ {app_title}", "core": True, "children": []}
    outline_spec.append({"level": 1, "title": f"★ {app_title}", "token": app_sec_id, "match": app_title})

    parts: List[str] = [
        f'<section id="{esc(app_sec_id)}" class="chapter-block" data-toc-id="{esc(app_sec_id)}" data-has-ex="0">',
        anchor_div(app_sec_id),
        f'<h1 class="ch-title">★ {esc(app_title)}</h1>',
    ]
    if appendix.get("intro"):
        parts.append(f'<div class="syl-intro">{render_rich_inline(appendix["intro"])}</div>')

    syllabus_outline = appendix.get("syllabus_outline") or []
    if syllabus_outline:
        syl_id = alloc.alloc("app-syllabus", fallback_prefix="app")
        outline_spec.append({
            "level": 2,
            "title": "★ 复习大纲正文与页码索引",
            "token": syl_id,
            "match": "复习大纲正文与页码索引",
        })
        parts.append(
            f'<div class="sec-block" id="{esc(syl_id)}" data-toc-id="{esc(syl_id)}" data-core="1" data-has-core-kp="1">'
            + anchor_div(syl_id)
            + '<h2 class="sum-sec">复习大纲正文与页码索引</h2>'
        )
        for ch_idx_s, ch_grp in enumerate(syllabus_outline, 1):
            if not isinstance(ch_grp, dict):
                continue
            ch_head = strip_rich_markup(ch_grp.get("chapter") or f"第 {ch_idx_s} 章")
            items = ch_grp.get("items") or []
            if not items:
                continue
            row_htmls: List[str] = []
            for it in items:
                if not isinstance(it, dict):
                    continue
                num_str = str(it.get("num", "") or "").strip()
                txt_str = str(it.get("text", "") or "").strip()
                targets = it.get("targets") or []
                chips: List[str] = []
                for tgt in targets:
                    if not isinstance(tgt, dict):
                        continue
                    ref = str(tgt.get("ref", "") or "").strip()
                    lbl = str(tgt.get("label", ref) or ref).strip()
                    dom_id = kp_map.get(ref) or sec_id_map.get(ref) or ""
                    if not dom_id:
                        chips.append(f'<span class="syl-pg-missing">{esc(lbl)}</span>')
                        continue
                    if for_pdf:
                        pg_lbl = f"P.[[PG:{dom_id}]] {lbl}"
                    elif page_map and dom_id in page_map:
                        pg_lbl = f"P.{page_map[dom_id]} {lbl}"
                    else:
                        pg_lbl = f"{lbl}"
                    chips.append(
                        f'<a class="jump-link syl-pg-link" href="#{esc(dom_id)}">{esc(pg_lbl)} →</a>'
                    )
                jump_cell = '<div class="syl-links">' + "".join(chips) + "</div>" if chips else "—"
                row_htmls.append(
                    f"<tr>"
                    f'<td class="syl-col-num">{esc(num_str)}</td>'
                    f'<td class="syl-col-txt">{render_rich_inline(txt_str)}</td>'
                    f'<td class="syl-col-jump">{jump_cell}</td>'
                    f"</tr>"
                )
            if row_htmls:
                parts.append(
                    f'<div class="search-unit" data-title="{esc(ch_head)}" data-crumb="{esc(app_title)}">'
                    + f'<h3 class="sub-title">{esc(ch_head)}</h3>'
                    + '<div class="table-wrap syl-outline-wrap"><table class="syl-outline-tbl">'
                    + '<thead><tr><th class="syl-th-num">序号</th><th>大纲考点内容</th><th class="syl-th-jump">页码与快速跳转</th></tr></thead>'
                    + "<tbody>"
                    + "".join(row_htmls)
                    + "</tbody></table></div></div>"
                )
        parts.append("</div>")
        toc_node["children"].append({
            "id": syl_id,
            "title": "★ 复习大纲正文与页码索引",
            "core": True,
            "children": [],
        })

    chk_count = 0
    checklist = appendix.get("checklist") or []
    if checklist:
        chk_rows: List[str] = []
        for idx, it in enumerate(checklist, 1):
            if not isinstance(it, dict):
                continue
            chk_id = alloc.alloc(str(it.get("id") or f"chk-{idx:02d}"), fallback_prefix="chk")
            ch_lbl = str(it.get("chapter", "") or "")
            item_lbl = str(it.get("item", it.get("label", "")) or "")
            pts = str(it.get("points", it.get("desc", "")) or "")
            tsec = str(it.get("target_sec", "") or "").strip()
            dom_sid = sec_id_map.get(tsec) or kp_map.get(tsec) or ""
            jump_html = (
                f'<a class="jump-link" href="#{esc(dom_sid)}">定位 {esc(tsec)} →</a>'
                if dom_sid
                else (esc(tsec) if tsec else "—")
            )
            chk_rows.append(
                f'<tr class="chk-row" id="{esc(chk_id)}" data-chk-id="{esc(chk_id)}">'
                f'<td class="no-print" style="text-align:center;"><input type="checkbox" class="ex-chk" data-chk-id="{esc(chk_id)}"></td>'
                f'<td class="print-only" style="text-align:center;">□</td>'
                f"<td>{esc(ch_lbl)}</td>"
                f'<td><span class="ex">{esc(item_lbl)}</span></td>'
                f"<td>{render_rich_inline(pts)}</td>"
                f"<td>{jump_html}</td>"
                f"</tr>"
            )
            chk_count += 1
        if chk_rows:
            chk_sec_id = alloc.alloc("app-checklist", fallback_prefix="app")
            outline_spec.append({"level": 2, "title": "★ 考前点名习题打卡表", "token": chk_sec_id, "match": "考前点名习题与实验打卡表"})
            parts.append(
                f'<div class="sec-block" id="{esc(chk_sec_id)}" data-toc-id="{esc(chk_sec_id)}" data-core="1" data-has-core-kp="1">'
                + anchor_div(chk_sec_id)
                + '<div class="sum-head-bar"><h2 class="sum-sec" style="margin:0;">考前点名习题与实验打卡表</h2>'
                + f'<span class="chk-progress no-print" id="chkProgress">已打卡 0 / {chk_count}</span></div>'
                + '<div class="search-unit" data-title="考前点名习题与实验打卡表" data-crumb="' + esc(app_title) + '">'
                + '<div class="table-wrap"><table>'
                + '<thead><tr><th class="no-print" style="width:46px;text-align:center;">打卡</th><th class="print-only" style="width:38px;text-align:center;">打卡</th><th style="width:68px;">章节</th><th style="width:140px;">点名习题 / 实验</th><th>核心考点与答题关键</th><th style="width:92px;">跳转</th></tr></thead>'
                + "<tbody>"
                + "".join(chk_rows)
                + "</tbody></table></div></div></div>"
            )
            toc_node["children"].append({"id": chk_sec_id, "title": "★ 考前点名习题打卡表", "core": True, "children": []})

    comparisons = appendix.get("comparisons") or []
    if comparisons:
        cmp_sec_id = alloc.alloc("app-comparisons", fallback_prefix="app")
        cmp_kids: List[Dict[str, Any]] = []
        outline_spec.append({"level": 2, "title": "★ 横向归纳比较", "token": cmp_sec_id, "match": "横向归纳比较详解"})
        parts.append(f'<div class="sec-block" id="{esc(cmp_sec_id)}" data-toc-id="{esc(cmp_sec_id)}" data-core="1" data-has-core-kp="1">')
        parts.append(anchor_div(cmp_sec_id))
        parts.append('<h2 class="sum-sec">横向归纳比较详解</h2>')
        for idx, comp in enumerate(comparisons, 1):
            if not isinstance(comp, dict):
                continue
            ctitle = strip_rich_markup(comp.get("title") or f"横向对比 {idx}")
            cid = alloc.alloc(f"app-cmp-{idx}", fallback_prefix="cmp")
            cmp_kids.append({"id": cid, "title": ctitle, "core": True})
            if outline_depth != "2":
                outline_spec.append({"level": 3, "title": ctitle, "token": cid, "match": ctitle})
            parts.append(
                f'<div class="search-unit" id="{esc(cid)}" data-toc-id="{esc(cid)}" data-title="{esc(ctitle)}" data-crumb="{esc(app_title)}">'
                + (anchor_div(cid) if outline_depth != "2" else "")
                + f'<h3 class="sub-title">{esc(ctitle)}</h3>'
                + render_table_html(comp.get("headers") or [], comp.get("rows") or [])
                + "</div>"
            )
        parts.append("</div>")
        toc_node["children"].append({"id": cmp_sec_id, "title": "★ 横向归纳比较", "core": True, "children": cmp_kids})

    commands = appendix.get("commands")
    if commands:
        cmd_sec_id = alloc.alloc("app-commands", fallback_prefix="app")
        outline_spec.append({"level": 2, "title": "★ 核心命令速查", "token": cmd_sec_id, "match": "核心命令"})
        if isinstance(commands, dict) and commands.get("headers"):
            tbl_html = render_table_html(commands["headers"], commands.get("rows") or [])
        else:
            c_rows = [
                [c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))]
                for c in (commands if isinstance(commands, list) else [])
                if isinstance(c, dict)
            ]
            tbl_html = render_table_html(["类别", "命令 / 工具", "常用法与考点说明"], c_rows)
        parts.append(
            f'<div class="sec-block" id="{esc(cmd_sec_id)}" data-toc-id="{esc(cmd_sec_id)}" data-core="1" data-has-core-kp="1">'
            + anchor_div(cmd_sec_id)
            + '<h2 class="sum-sec">核心命令 / 工具速查</h2>'
            + '<div class="search-unit" data-title="核心命令与工具速查" data-crumb="' + esc(app_title) + '">'
            + tbl_html
            + "</div></div>"
        )
        toc_node["children"].append({"id": cmd_sec_id, "title": "★ 核心命令速查", "core": True, "children": []})

    terms = appendix.get("terms") or []
    if terms:
        terms_sec_id = alloc.alloc("app-terms", fallback_prefix="app")
        outline_spec.append({"level": 2, "title": "★ 必知术语速记", "token": terms_sec_id, "match": "必知核心术语速记"})
        t_rows = [
            [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))]
            for t in terms
            if isinstance(t, dict)
        ]
        parts.append(
            f'<div class="sec-block" id="{esc(terms_sec_id)}" data-toc-id="{esc(terms_sec_id)}" data-core="1" data-has-core-kp="1">'
            + anchor_div(terms_sec_id)
            + '<h2 class="sum-sec">必知核心术语速记</h2>'
            + '<div class="search-unit" data-title="必知核心术语速记" data-crumb="' + esc(app_title) + '">'
            + render_table_html(["术语", "全称 / 缩写", "核心释义与考点"], t_rows)
            + "</div></div>"
        )
        toc_node["children"].append({"id": terms_sec_id, "title": "★ 必知术语速记", "core": True, "children": []})

    parts.append("</section>")
    return "\n".join(parts), toc_node, chk_count


def build_html_document(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    cfg: Dict[str, Any],
    workspace: Path,
    out_prefix: str,
    res_dir: Optional[Path] = None,
    res_folder_name: str = "",
    for_pdf: bool = False,
    single_file: bool = False,
    outline_depth: str = "auto",
    include_cover: bool = True,
    include_globals: bool = True,
    include_appendix: bool = True,
    page_map: Optional[Dict[str, int]] = None,
    pdf_img_max_w: Optional[int] = None,
    pdf_img_quality: Optional[int] = None,
) -> Dict[str, Any]:
    workspace = Path(workspace).resolve()
    img_meta, missing_imgs = export_web_images(
        chapters=chapters,
        workspace=workspace,
        res_dir=res_dir,
        res_folder_name=res_folder_name,
        single_file=single_file,
        for_pdf=for_pdf,
        pdf_img_max_w=pdf_img_max_w,
        pdf_img_quality=pdf_img_quality,
    )

    course_name = str(cfg.get("course_name") or out_prefix)
    subtitle = str(cfg.get("subtitle") or "精选配图 · 重点高亮 · 教练合一复习笔记")
    st = summaries.get("stats", {})

    outline_spec: List[Dict[str, Any]] = []
    toc_tree: List[Dict[str, Any]] = []
    main_parts: List[str] = []
    sec_id_map: Dict[str, str] = {}

    id_alloc = DOMIdAllocator()

    def _alloc_id(base: str, fallback_prefix: str = "id") -> str:
        return id_alloc.alloc(base, fallback_prefix=fallback_prefix)

    ch_dom_ids: Dict[int, str] = {}
    sec_dom_ids: Dict[Tuple[int, int], str] = {}
    kp_dom_ids: Dict[Tuple[int, str], str] = {}
    kp_id_flat_map: Dict[str, str] = {}
    kp_index_dom: Dict[Tuple[int, int, int], str] = {}
    ch_ex_dom_ids: Dict[Tuple[int, int], Tuple[str, str]] = {}
    kp_dom_to_related_exs: Dict[str, List[Tuple[str, str]]] = {}

    # Pass 1: Pre-allocate chapter, section, and KP DOM IDs so cross-chapter links resolve globally
    kp_seq = 0
    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        ch_dom_ids[ch_idx] = _alloc_id(f"ch-{cnum}", fallback_prefix="ch")
        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sec_id = str(sec.get("sec_id", "")).strip()
            dom_sid = _alloc_id(f"sec-{cnum}-{slug(raw_sec_id)}", fallback_prefix="sec")
            sec_dom_ids[(ch_idx, sec_idx)] = dom_sid
            if raw_sec_id and raw_sec_id not in sec_id_map:
                sec_id_map[raw_sec_id] = dom_sid
            for kp_idx, kp in enumerate(sec.get("knowledge_points", []) or []):
                kp_seq += 1
                kid = _alloc_id(f"kp-{kp_seq}", fallback_prefix="kp")
                kp_index_dom[(ch_idx, sec_idx, kp_idx)] = kid
                raw_kp_id = str(kp.get("kp_id", "")).strip()
                if raw_kp_id:
                    kp_dom_ids[(cnum, raw_kp_id)] = kid
                    if raw_kp_id not in kp_id_flat_map:
                        kp_id_flat_map[raw_kp_id] = kid

    # Pass 2: Pre-allocate chapter-end mock exercise DOM IDs and attach bidirectional cross-chapter KP links
    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        for ex_idx, ex in enumerate(ch_mock_exs):
            if not isinstance(ex, dict):
                continue
            ex_dom = _alloc_id(str(ex.get("id") or f"ex-ch{cnum}-{ex_idx + 1}"), fallback_prefix="ex")
            ex_lbl = str(ex.get("number") or ex.get("title") or f"模拟练习 {ex_idx + 1}").strip()
            ch_ex_dom_ids[(ch_idx, ex_idx)] = (ex_dom, ex_lbl)
            rkp = ex.get("related_kp")
            rkp_list = [rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])
            for rk in rkp_list:
                rk_s = str(rk).strip()
                if not rk_s:
                    continue
                target_kp_dom = kp_dom_ids.get((cnum, rk_s)) or kp_id_flat_map.get(rk_s)
                if target_kp_dom:
                    kp_dom_to_related_exs.setdefault(target_kp_dom, []).append((ex_dom, ex_lbl))

    total_secs = sum(len(ch.get("sections", []) or []) for ch in chapters)
    total_kps = st.get("kps", kp_seq)
    total_orig = sum(
        sum(
            1
            for oimg in (kp.get("original_images", []) or [])
            if isinstance(oimg, dict) and not is_dir_or_cover_slide(oimg) and str(oimg.get("file", "")).replace("\\", "/").strip() in img_meta
        )
        for ch in chapters
        for sec in (ch.get("sections", []) or [])
        for kp in (sec.get("knowledge_points", []) or [])
    )
    total_aux = sum(
        sum(
            1
            for aimg in (kp.get("aux_figures", []) or [])
            if isinstance(aimg, dict) and (
                isinstance(aimg.get("svg_spec"), dict)
                or str(aimg.get("file", "")).replace("\\", "/").strip() in img_meta
            )
        )
        for ch in chapters
        for sec in (ch.get("sections", []) or [])
        for kp in (sec.get("knowledge_points", []) or [])
    )
    total_exercises = sum(
        len(ch.get("mock_exercises", []) or [])
        + len(ch.get("exercises", []) or [])
        + sum(
            len(sec.get("exercises", []) or [])
            + sum(
                len(kp.get("exercises", []) or [])
                for kp in (sec.get("knowledge_points", []) or [])
            )
            for sec in (ch.get("sections", []) or [])
        )
        for ch in chapters
    )
    has_any_ex_refs = any(
        bool(ch.get("exercise_refs"))
        or any(
            bool(sec.get("exercise_refs"))
            or any(bool(kp.get("exercise_refs")) for kp in (sec.get("knowledge_points", []) or []))
            for sec in (ch.get("sections", []) or [])
        )
        for ch in chapters
    )

    appendix_cfg = cfg.get("appendix") or {} if include_appendix else {}

    # 1. Cover / Overview Banner
    if include_cover:
        cover_id = _alloc_id("sec-cover", fallback_prefix="sec")
        outline_spec.append({"level": 1, "title": "封面与概览", "token": cover_id, "match": out_prefix})
        toc_tree.append({"id": cover_id, "title": "封面 · 概览", "core": False, "children": []})
        stat_3_v = (
            f"{total_exercises} 道随堂与模拟练习题"
            if total_exercises
            else (
                f"{len(summaries.get('terms', []))} 术语 · {len(summaries.get('formulas', []))} 公式"
                if (summaries.get("terms") or summaries.get("formulas"))
                else "大纲书本自查清单"
            )
        )
        stat_3_d = "PPT 随堂题就地精讲 · 模拟题按需互跳" if total_exercises else "内置重点高亮与大纲索引"
        web_guide_html = ""
        if not for_pdf:
            res_hint = (
                "本文件已单文件内嵌全部图片，可直接单发传阅。"
                if single_file
                else f"跨设备拷贝时请将本 HTML 与同级 <code>{esc(res_folder_name)}/</code> 一同复制。"
            )
            web_guide_html = f"""
      <div class="cover-guide no-print">
        <div class="cover-guide-title">高效复习与刷题指引</div>
        <ul>
          <li><strong>重点与刷题双模式</strong>：点击顶部 <code>★ 只看重点</code> 聚焦大纲核心；点击 <code>📝 只看习题</code> 一键串刷全书练习；按 <code>/</code> 或 <code>Ctrl+K</code> 秒搜全文。</li>
          <li><strong>三层克制高亮</strong>：<strong>加粗</strong>为关键术语/定义（适度点缀），<span class="hl-underline">琥珀下划线</span>为完整踩分句/易考机制（主力高亮），<span class="hl-red">标红高亮</span>仅用于极少数核心结论/数字陷阱。</li>
          <li><strong>多端离线阅读</strong>：支持清爽 / 护眼 / 暗黑三档主题与图片全屏灯箱缩放；{res_hint}</li>
        </ul>
      </div>"""

        cover_html = f"""
    <section id="{esc(cover_id)}" class="cover-hero chapter-block" data-toc-id="{esc(cover_id)}">
      {anchor_div(cover_id)}
      <div class="cover-eyebrow">{esc(course_name)} · STARNOTE 精选复习全书</div>
      <h1 class="cover-title">{esc(out_prefix)}</h1>
      <div class="cover-sub">{esc(subtitle)}</div>
      <div class="cover-stats">
        <div class="stat-card"><div class="stat-k">知识架构</div><div class="stat-v">共 {len(chapters)} 章（{total_secs} 节）</div><div class="stat-d">{total_kps} 个结构化知识点</div></div>
        <div class="stat-card"><div class="stat-k">精选图解</div><div class="stat-v">{total_orig} 精选原图 + {total_aux} 自绘辅助图</div><div class="stat-d">拒绝整页塞图 · 关键图示高清直达</div></div>
        <div class="stat-card"><div class="stat-k">实战演练</div><div class="stat-v">{esc(stat_3_v)}</div><div class="stat-d">{esc(stat_3_d)}</div></div>
      </div>{web_guide_html}
    </section>
    """
        main_parts.append(cover_html)

    # 2. Chapters
    has_any_core = False
    inline_ex_seq = 0
    svg_salt_seq = [0]
    chapter_filter_opts = ['<option value="all">全部章节</option>']

    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        cid = ch_dom_ids[ch_idx]
        ch_title = format_chapter_heading(cnum, ch["chapter_title"])
        chapter_filter_opts.append(f'<option value="{esc(cnum)}">{esc(ch_title)}</option>')
        outline_spec.append({"level": 1, "title": ch_title, "token": cid, "match": ch_title})
        ch_toc: Dict[str, Any] = {"id": cid, "title": ch_title, "core": False, "children": []}

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        ch_refs = ch.get("exercise_refs") or []
        ch_has_ex = bool(ch_mock_exs) or bool(ch_refs) or any(
            bool(sec.get("exercises"))
            or bool(sec.get("exercise_refs"))
            or any(
                bool(kp.get("exercises")) or bool(kp.get("exercise_refs"))
                for kp in (sec.get("knowledge_points", []) or [])
            )
            for sec in (ch.get("sections", []) or [])
        )

        first_cls = " is-first-block" if (ch_idx == 0 and not include_cover) else ""
        ch_html: List[str] = [
            f'<section id="{esc(cid)}" class="chapter-block{first_cls}" data-toc-id="{esc(cid)}" data-ch="{esc(cnum)}" data-has-ex="{"1" if ch_has_ex else "0"}">',
            anchor_div(cid),
            f'<h1 class="ch-title">{esc(ch_title)}</h1>',
        ]
        if ch.get("ppt_range"):
            ch_html.append(f'<div class="ppt-range-line">课件范围：{esc(ch["ppt_range"])}</div>')

        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named")):
            sc_title = strip_rich_markup(sc.get("title") or f"第{cnum}章 复习大纲高频考点")
            core_lis = "".join(f"<li>{render_rich_inline(x)}</li>" for x in (sc.get("core") or []))
            exam_list = sc.get("exam") or []
            named_list = sc.get("named") or []
            ch_html.append(
                f'<div class="ch-syllabus-card search-unit" data-title="{esc(sc_title)}" data-crumb="{esc(ch_title)}">'
                f'  <div class="ch-syl-head">★ {esc(sc_title)}</div>'
                + (f'  <ul class="ch-syl-ul">{core_lis}</ul>' if core_lis else "")
                + (f'  <div class="ch-syl-exam"><strong>一般考点：</strong>{render_rich_inline("；".join(exam_list))}</div>' if exam_list else "")
                + (
                    '  <div class="ch-syl-named"><span class="named-lbl">点名习题 / 实验 / 图表：</span>'
                    + "".join(f'<span class="badge badge-ex">{esc(x)}</span>' for x in named_list)
                    + "</div>"
                    if named_list
                    else ""
                )
                + "</div>"
            )
        if ch_refs:
            ch_refs_html = render_exercise_refs_html(
                ch_refs,
                heading="本章大纲点名 · 书本自查题（原题见教材，自行翻书）",
                is_chapter=True,
                crumb=ch_title,
            )
            if ch_refs_html:
                ch_html.append(ch_refs_html)
                ch_has_ex = True

        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sec_id = str(sec.get("sec_id", "")).strip()
            sid = sec_dom_ids[(ch_idx, sec_idx)]
            sec_title_clean = strip_rich_markup(sec["sec_title"])
            sec_title_full = f"{raw_sec_id} {sec_title_clean}".strip()
            s_lvl = str(sec.get("exam_level", "") or "").strip().lower()
            s_core = s_lvl == "core"
            s_named = sec.get("named_exercises") or []
            if s_core or s_named:
                has_any_core = True

            s_badges = ""
            if s_core:
                s_badges += '<span class="badge badge-core">★ 考纲考点</span>'
            elif s_lvl == "exam":
                s_badges += '<span class="badge badge-exam">考纲考点</span>'
            for ex_lbl in s_named:
                if str(ex_lbl).strip():
                    s_badges += f'<span class="badge badge-ex">{esc(ex_lbl)}</span>'
            sec_sp = format_source_pill(sec.get("ppt_source"), sec.get("source_slides"))
            if sec_sp:
                s_badges += sec_sp

            outline_spec.append({
                "level": 2,
                "title": ("★ " if s_core else "") + sec_title_full,
                "token": sid,
                "match": sec_title_full,
            })

            sec_toc: Dict[str, Any] = {
                "id": sid,
                "title": ("★ " if s_core else "") + sec_title_full,
                "core": s_core,
                "children": [],
            }
            sec_units_html: List[str] = []

            sec_has_core_child = False
            sec_has_ex = False
            kps_list = sec.get("knowledge_points", []) or []

            for kp_idx, kp in enumerate(kps_list):
                kid = kp_index_dom[(ch_idx, sec_idx, kp_idx)]
                raw_kp_id = str(kp.get("kp_id", "")).strip()
                kp_title_clean = strip_rich_markup(kp["kp_title"])
                kp_title_base = f"{raw_kp_id} {kp_title_clean}".strip()
                k_lvl = str(kp.get("exam_level", "") or "").strip().lower()
                k_core = k_lvl == "core"
                k_named = kp.get("named_exercises") or []
                is_kp_highlight = k_core or bool(k_named)
                if is_kp_highlight:
                    sec_has_core_child = True
                    has_any_core = True

                emit_l3 = (outline_depth == "3") or (
                    outline_depth == "auto"
                    and (len(kps_list) > 1 or kp_title_clean != sec_title_clean)
                )
                if emit_l3:
                    outline_spec.append({
                        "level": 3,
                        "title": ("★ " if k_core else "") + kp_title_base,
                        "token": kid,
                        "match": kp_title_base,
                    })

                k_badges = ""
                if k_core:
                    k_badges += '<span class="badge badge-core">★ 考纲核心重点</span>'
                elif k_lvl == "exam":
                    k_badges += '<span class="badge badge-exam">考纲考点</span>'
                for ex_lbl in k_named:
                    if str(ex_lbl).strip():
                        k_badges += f'<span class="badge badge-ex">{esc(ex_lbl)}</span>'
                sp = format_source_pill(kp.get("ppt_source"), kp.get("source_slides"))
                if sp:
                    k_badges += sp

                kp_body: List[str] = []
                img_buckets = _bucket_kp_images(kp)

                def _pop_imgs(key: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
                    return img_buckets.pop(key, ([], []))

                def _emit_with_anchor(block_html: str, anchor_key: str) -> None:
                    o_list, a_list = _pop_imgs(anchor_key)
                    kp_body.append(block_html)
                    if o_list or a_list:
                        imgs_html = render_image_list_html(o_list, a_list, img_meta, svg_salt_seq=svg_salt_seq)
                        if imgs_html:
                            kp_body.append(imgs_html)

                def_html = render_rich_block(kp.get("definition"))
                if def_html:
                    _emit_with_anchor(f'<div class="kp-lead">{def_html}</div>', "definition")

                mech_val = kp.get("mechanism")
                mech_title_custom = strip_rich_markup(kp.get("mechanism_title") or "").strip()
                has_mech_idx_anchors = isinstance(mech_val, list) and any(
                    k.startswith("mechanism:") for k in img_buckets
                )
                if has_mech_idx_anchors:
                    mech_items = [x for x in mech_val if str(x if x is not None else "").strip()]
                    if mech_items:
                        if def_html or mech_title_custom:
                            kp_body.append(
                                f'<div class="kp-block"><div class="kp-subhead">{esc(mech_title_custom or "原理与要点")}</div></div>'
                            )
                        for m_idx, m_item in enumerate(mech_items):
                            m_html = render_rich_block(m_item)
                            if not m_html:
                                continue
                            _emit_with_anchor(f'<div class="kp-block-body">{m_html}</div>', f"mechanism:{m_idx}")
                        o_m, a_m = _pop_imgs("mechanism")
                        m_tail_imgs = render_image_list_html(o_m, a_m, img_meta, svg_salt_seq=svg_salt_seq)
                        if m_tail_imgs:
                            kp_body.append(m_tail_imgs)
                else:
                    mech_html = render_rich_block(mech_val)
                    if mech_html:
                        if def_html or mech_title_custom:
                            mech_head = f'<div class="kp-subhead">{esc(mech_title_custom or "原理与要点")}</div>'
                            mech_block = f'<div class="kp-block">{mech_head}<div class="kp-block-body">{mech_html}</div></div>'
                        else:
                            mech_block = f'<div class="kp-block"><div class="kp-block-body">{mech_html}</div></div>'
                        _emit_with_anchor(mech_block, "mechanism")

                steps_list = kp.get("steps") or []
                if steps_list:
                    st_lis = []
                    for st_i, st_item in enumerate(steps_list, 1):
                        if isinstance(st_item, dict):
                            st_t = render_rich_inline(st_item.get("title", ""), preserve_br=False)
                            st_d = render_rich_inline(st_item.get("desc", "")) if st_item.get("desc") else ""
                            st_txt = f"<strong>{st_t}</strong>" + (f"：{st_d}" if st_d else "")
                        else:
                            st_txt = render_rich_inline(st_item)
                        st_lis.append(f'<li><span class="step-num">{st_i}</span><div class="step-txt">{st_txt}</div></li>')
                    st_title = strip_rich_markup(kp.get("steps_title") or "").strip() or "执行步骤"
                    steps_block = (
                        f'<div class="kp-block"><div class="kp-subhead">{esc(st_title)}</div>'
                        f'<div class="steps-box"><ul class="steps-list">{"".join(st_lis)}</ul></div></div>'
                    )
                    _emit_with_anchor(steps_block, "steps")

                def_o, def_a = _pop_imgs("_default")
                def_imgs_html = render_image_list_html(def_o, def_a, img_meta, svg_salt_seq=svg_salt_seq)
                if def_imgs_html:
                    kp_body.append(def_imgs_html)

                if kp.get("formulas"):
                    flis = "".join(f"<li>{render_rich_inline(f, preserve_br=False)}</li>" for f in kp["formulas"])
                    _emit_with_anchor(
                        f'<div class="formula-box"><div class="formula-lbl">公式与定量关系</div><ul>{flis}</ul></div>',
                        "formulas",
                    )

                code_blk = kp.get("code")
                if code_blk:
                    if isinstance(code_blk, dict):
                        c_raw = str(code_blk.get("code", ""))
                        c_note = str(code_blk.get("notes", "") or "")
                        c_title = strip_rich_markup(code_blk.get("title") or "代码与配置") or "代码与配置"
                    else:
                        c_raw = str(code_blk)
                        c_note = ""
                        c_title = "代码与配置"
                    if c_raw.strip():
                        c_html, has_red = render_code_with_lab_highlights(c_raw)
                        legend_txt = (
                            "红字 + 【实验必填】标记 = 实验要求填写的代码"
                            if os.environ.get("STARNOTE_LAB_TEXT_MARKERS", "").strip() == "1"
                            else "红字 = 实验要求填写的代码"
                        )
                        legend_html = f'<span class="code-lab-legend">{legend_txt}</span>' if has_red else ""
                        note_html = f'<div class="code-notes">{render_rich_inline(c_note)}</div>' if c_note else ""
                        _emit_with_anchor(
                            f'<div class="kp-block"><div class="kp-subhead">{esc(c_title)}{legend_html}</div>'
                            f'<div class="code-block"><pre><code>{c_html}</code></pre></div>{note_html}</div>',
                            "code",
                        )

                if kp.get("fields"):
                    f_rows = [
                        [f.get("name", ""), f.get("size_or_type", f.get("size", "")), f.get("meaning", "")]
                        for f in kp["fields"]
                    ]
                    _emit_with_anchor(render_table_html(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows), "fields")

                tbl_list = kp.get("tables", []) or []
                for t_idx, tbl in enumerate(tbl_list):
                    t_parts: List[str] = []
                    if tbl.get("title"):
                        t_parts.append(f'<div class="tbl-title">表：{render_rich_inline(tbl["title"], preserve_br=False)}</div>')
                    if tbl.get("headers"):
                        t_parts.append(render_table_html(tbl["headers"], tbl.get("rows", [])))
                    if t_parts:
                        _emit_with_anchor("".join(t_parts), f"tables:{t_idx}")
                if tbl_list:
                    t_o, t_a = _pop_imgs("tables")
                    t_imgs = render_image_list_html(t_o, t_a, img_meta, svg_salt_seq=svg_salt_seq)
                    if t_imgs:
                        kp_body.append(t_imgs)

                ex_list_valid = [
                    ex_body for ex_txt in (kp.get("examples", []) or [])
                    if (ex_body := render_rich_block(ex_txt))
                ]
                for ex_i, ex_body in enumerate(ex_list_valid, 1):
                    ex_lbl = "实例说明" if len(ex_list_valid) == 1 else f"实例说明 {ex_i}"
                    kp_body.append(
                        f'<div class="ex-box"><div class="ex-title">{ex_lbl}</div>'
                        f'<div class="ex-body">{ex_body}</div></div>'
                    )
                if ex_list_valid:
                    ex_o, ex_a = _pop_imgs("examples")
                    ex_imgs = render_image_list_html(ex_o, ex_a, img_meta, svg_salt_seq=svg_salt_seq)
                    if ex_imgs:
                        kp_body.append(ex_imgs)

                if img_buckets:
                    rem_o_all: List[Dict[str, Any]] = []
                    rem_a_all: List[Dict[str, Any]] = []
                    for _k, (bo, ba) in img_buckets.items():
                        rem_o_all.extend(bo)
                        rem_a_all.extend(ba)
                    img_buckets.clear()
                    rem_all_html = render_image_list_html(rem_o_all, rem_a_all, img_meta, svg_salt_seq=svg_salt_seq)
                    if rem_all_html:
                        kp_body.append(rem_all_html)

                if kp.get("pitfalls"):
                    plis = "".join(f"<li>{render_rich_inline(p)}</li>" for p in kp["pitfalls"])
                    kp_body.append(f'<div class="warn-box"><div class="warn-lbl">易错点提醒</div><ul class="warn-ul">{plis}</ul></div>')

                for co in kp.get("callouts", []) or []:
                    if not isinstance(co, dict):
                        continue
                    raw_style = co.get("style")
                    if raw_style is None or str(raw_style).strip() == "":
                        co_style = "exam"
                    else:
                        s_cand = str(raw_style).strip().lower()
                        co_style = s_cand if s_cand in ("exam", "tip", "warn", "note") else "tip"
                    co_body = render_rich_block(co.get("content"))
                    if not co_body:
                        continue
                    co_head = str(co.get("heading") or "").strip()
                    head_html = f'<div class="callout-head">{render_rich_inline(co_head, preserve_br=False)}</div>' if co_head else ""
                    kp_body.append(
                        f'<div class="callout-box callout-{co_style}">{head_html}'
                        f'<div class="kp-block-body">{co_body}</div></div>'
                    )

                tnotes_raw = kp.get("teacher_notes")
                if tnotes_raw:
                    tnotes_list = [tnotes_raw] if isinstance(tnotes_raw, str) else list(tnotes_raw)
                    tnotes_clean = [str(x).strip() for x in tnotes_list if str(x or "").strip()]
                    if tnotes_clean:
                        t_body = render_rich_block(tnotes_clean)
                        kp_body.append(
                            '<div class="callout-box callout-teacher">'
                            '<div class="callout-head">🎙 讲师备注与课堂提示</div>'
                            f'<div class="kp-block-body">{t_body}</div></div>'
                        )

                kp_exs = kp.get("exercises") or []
                kp_refs = kp.get("exercise_refs") or []
                kp_has_ex = bool(kp_exs or kp_refs)
                if kp_has_ex:
                    sec_has_ex = True
                    inline_cards = []
                    for iex_idx, iex in enumerate(kp_exs, 1):
                        if not isinstance(iex, dict):
                            continue
                        inline_ex_seq += 1
                        ex_dom = _alloc_id(str(iex.get("id") or f"ex-in-{inline_ex_seq}"), fallback_prefix="ex")
                        inline_cards.append(
                            render_exercise_card_html(
                                iex,
                                dom_id=ex_dom,
                                default_num=f"随堂练习 {iex_idx}",
                                img_meta=img_meta,
                                is_inline=True,
                                crumb=f"{ch_title} / {kp_title_base}",
                                for_pdf=for_pdf,
                                chapter_num=cnum,
                                svg_salt_seq=svg_salt_seq,
                            )
                        )
                    kp_refs_html = (
                        render_exercise_refs_html(
                            kp_refs,
                            heading="大纲点名 · 书本自查题（原题见教材，自行翻书）",
                            is_chapter=False,
                            crumb=f"{ch_title} / {kp_title_base}",
                        )
                        if kp_refs
                        else ""
                    )
                    if inline_cards or kp_refs_html:
                        kp_ex_head = "随堂练习与解析" if inline_cards else "随堂练习与书本自查"
                        kp_body.append(
                            '<div class="inline-ex-block">'
                            f'<div class="inline-ex-head">{kp_ex_head}</div>'
                            + "".join(inline_cards)
                            + kp_refs_html
                            + "</div>"
                        )

                rel_exs = kp_dom_to_related_exs.get(kid, [])
                if rel_exs:
                    links_html = " ".join(
                        f'<a class="rel-ex-chip jump-link" href="#{esc(edom)}">{esc(elbl)}</a>'
                        for edom, elbl in rel_exs
                    )
                    kp_body.append(
                        f'<div class="rel-ex-bar"><span class="rel-ex-lbl">📎 对应模拟练习：</span>{links_html}</div>'
                    )

                kp_mastery_ui = (
                    ""
                    if for_pdf
                    else (
                        '<span class="kp-mastery-bar no-print">'
                        f'<button type="button" class="btn-kp-state" data-kp-mastery="{esc(kid)}">○ 标记掌握</button>'
                        "</span>"
                    )
                )
                w_cls = "kp-wrap search-unit nav-unit"
                sec_units_html.append(
                    f'<div class="{w_cls}" id="{esc(kid)}" data-toc-id="{esc(kid)}" '
                    f'data-kp-id="{esc(kid)}" data-exam-level="{esc(k_lvl)}" data-ch="{esc(cnum)}" tabindex="-1" '
                    f'data-core="{"1" if is_kp_highlight else "0"}" '
                    f'data-has-ex="{"1" if kp_has_ex else "0"}" '
                    f'data-title="{esc(kp_title_base)}" data-crumb="{esc(ch_title + " / " + sec_title_full)}">'
                    + (anchor_div(kid) if (emit_l3 or for_pdf) else "")
                    + f'<h3 class="kp-title"><span>{esc(kp_title_base)}</span>{k_badges}{kp_mastery_ui}</h3>'
                    + "\n".join(kp_body)
                    + "</div>"
                )
                if emit_l3:
                    sec_toc["children"].append({
                        "id": kid,
                        "title": ("★ " if k_core else "") + kp_title_base,
                        "core": is_kp_highlight,
                    })

            sec_exs = sec.get("exercises") or []
            sec_refs = sec.get("exercise_refs") or []
            if sec_exs or sec_refs:
                sec_inline_cards = []
                for sex_idx, sex in enumerate(sec_exs, 1):
                    if not isinstance(sex, dict):
                        continue
                    inline_ex_seq += 1
                    ex_dom = _alloc_id(str(sex.get("id") or f"ex-in-{inline_ex_seq}"), fallback_prefix="ex")
                    sec_inline_cards.append(
                        render_exercise_card_html(
                            sex,
                            dom_id=ex_dom,
                            default_num=f"随堂练习 {sex_idx}",
                            img_meta=img_meta,
                            is_inline=True,
                            crumb=f"{ch_title} / {sec_title_full}",
                            for_pdf=for_pdf,
                            chapter_num=cnum,
                            svg_salt_seq=svg_salt_seq,
                        )
                    )
                sec_refs_html = (
                    render_exercise_refs_html(
                        sec_refs,
                        heading="本节大纲点名 · 书本自查题（原题见教材，自行翻书）",
                        is_chapter=False,
                        crumb=f"{ch_title} / {sec_title_full}",
                    )
                    if sec_refs
                    else ""
                )
                if sec_inline_cards or sec_refs_html:
                    sec_has_ex = True
                    ch_has_ex = True
                    sec_ex_head = "本节随堂练习与解析" if sec_inline_cards else "本节随堂练习与书本自查"
                    sec_units_html.append(
                        '<div class="inline-ex-block">'
                        f'<div class="inline-ex-head">{sec_ex_head}</div>'
                        + "".join(sec_inline_cards)
                        + sec_refs_html
                        + "</div>"
                    )

            keep_in_core = s_core or sec_has_core_child or bool(s_named)
            sec_toc["core"] = keep_in_core
            sec_toc["has_core_kp"] = sec_has_core_child
            sec_cls = "sec-block" + (" sec-is-core" if s_core else "")
            h2_cls = "sec-title" + (" is-core" if s_core else "")
            sec_sum_html = render_rich_block(sec.get("summary"))
            sec_sum_div = f'<div class="sec-summary">{sec_sum_html}</div>' if sec_sum_html else ""
            ch_html.append(
                f'<div class="{sec_cls}" id="{esc(sid)}" data-toc-id="{esc(sid)}" '
                f'data-core="{"1" if keep_in_core else "0"}" '
                f'data-has-core-kp="{"1" if sec_has_core_child else "0"}" '
                f'data-has-ex="{"1" if sec_has_ex else "0"}">'
                + anchor_div(sid)
                + f'<h2 class="{h2_cls}"><span>{esc(sec_title_full)}</span>{s_badges}</h2>'
                + sec_sum_div
                + "\n".join(sec_units_html)
                + "</div>"
            )
            ch_toc["children"].append(sec_toc)

        if ch_mock_exs:
            ex_sec_id = _alloc_id(f"sec-{cnum}-exercises", fallback_prefix="sec")
            ex_sec_title = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            ex_sec_outline = f"本章模拟练习与解析 ({len(ch_mock_exs)}题)"
            outline_spec.append({"level": 2, "title": ex_sec_outline, "token": ex_sec_id, "match": ex_sec_title})

            ex_cards_html: List[str] = []
            for ex_idx, ex in enumerate(ch_mock_exs):
                if not isinstance(ex, dict):
                    continue
                ex_dom, ex_lbl = ch_ex_dom_ids[(ch_idx, ex_idx)]
                rkp = ex.get("related_kp")
                rkp_list = [rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])
                kp_links = []
                for rk in rkp_list:
                    rk_s = str(rk).strip()
                    if not rk_s:
                        continue
                    target_kp_dom = kp_dom_ids.get((cnum, rk_s)) or kp_id_flat_map.get(rk_s)
                    if target_kp_dom:
                        kp_links.append(
                            f'<a class="rel-kp-chip jump-link" href="#{esc(target_kp_dom)}">关联 {esc(rk_s)}</a>'
                        )
                    else:
                        kp_links.append(f'<span class="rel-kp-chip">关联 {esc(rk_s)}</span>')
                ex_cards_html.append(
                    render_exercise_card_html(
                        ex,
                        dom_id=ex_dom,
                        default_num=ex_lbl,
                        img_meta=img_meta,
                        kp_link_badges="".join(kp_links),
                        is_inline=False,
                        crumb=f"{ch_title} / 模拟练习",
                        for_pdf=for_pdf,
                        chapter_num=cnum,
                        svg_salt_seq=svg_salt_seq,
                    )
                )

            ch_html.append(
                f'<div class="sec-block ch-exercises-sec" id="{esc(ex_sec_id)}" data-toc-id="{esc(ex_sec_id)}" '
                f'data-core="1" data-has-core-kp="1" data-has-ex="1">'
                + anchor_div(ex_sec_id)
                + f'<h2 class="sec-title sec-ex-head"><span>{esc(ex_sec_title)}</span></h2>'
                + "".join(ex_cards_html)
                + "</div>"
            )
            ch_toc["children"].append({"id": ex_sec_id, "title": ex_sec_outline, "core": True, "children": []})

        ch_html.append("</section>")
        main_parts.append("\n".join(ch_html))
        toc_tree.append(ch_toc)

    # 3. Global core summaries
    has_summaries = include_globals and any(summaries.get(k) for k in ("terms", "formulas", "protocols", "comparisons"))
    if has_summaries:
        sum_main_id = _alloc_id("sum-main", fallback_prefix="sum")
        outline_spec.append({"level": 1, "title": "全书精华汇总", "token": sum_main_id, "match": "全书精华汇总"})
        sum_toc: Dict[str, Any] = {"id": sum_main_id, "title": "全书精华汇总（术语·公式·机制·对比）", "core": True, "children": []}
        sum_html = [
            f'<section id="{esc(sum_main_id)}" class="chapter-block" data-toc-id="{esc(sum_main_id)}" data-has-ex="0">',
            anchor_div(sum_main_id),
            '<h1 class="ch-title">全书精华汇总（术语 · 公式 · 机制 · 对比）</h1>',
        ]
        if summaries.get("terms"):
            st_id = _alloc_id("sum-terms", fallback_prefix="sum")
            outline_spec.append({"level": 2, "title": "核心术语汇总", "token": st_id, "match": "核心术语汇总"})
            t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
            sum_html.append(
                f'<div class="sec-block" id="{esc(st_id)}" data-toc-id="{esc(st_id)}" data-core="1" data-has-core-kp="1">'
                + anchor_div(st_id)
                + '<h2 class="sum-sec">核心术语汇总</h2>'
                + '<div class="search-unit" data-title="核心术语汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "术语", "缩写", "精确释义"], t_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": st_id, "title": "核心术语汇总", "core": True, "children": []})
        if summaries.get("formulas"):
            sf_id = _alloc_id("sum-formulas", fallback_prefix="sum")
            outline_spec.append({"level": 2, "title": "核心公式汇总", "token": sf_id, "match": "核心公式汇总"})
            f_rows = [
                [x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()]
                for x in summaries["formulas"]
            ]
            sum_html.append(
                f'<div class="sec-block" id="{esc(sf_id)}" data-toc-id="{esc(sf_id)}" data-core="1" data-has-core-kp="1">'
                + anchor_div(sf_id)
                + '<h2 class="sum-sec">核心公式汇总</h2>'
                + '<div class="search-unit" data-title="核心公式汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "公式", "表达式", "变量与条件"], f_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": sf_id, "title": "核心公式汇总", "core": True, "children": []})
        if summaries.get("protocols"):
            sp_id = _alloc_id("sum-proto", fallback_prefix="sum")
            outline_spec.append({"level": 2, "title": "核心机制与协议汇总", "token": sp_id, "match": "核心机制与协议汇总"})
            p_rows = [
                [x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")]
                for x in summaries["protocols"]
            ]
            sum_html.append(
                f'<div class="sec-block" id="{esc(sp_id)}" data-toc-id="{esc(sp_id)}" data-core="1" data-has-core-kp="1">'
                + anchor_div(sp_id)
                + '<h2 class="sum-sec">核心机制与协议汇总</h2>'
                + '<div class="search-unit" data-title="核心机制与协议汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "名称", "层次 / 范围", "要点"], p_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": sp_id, "title": "核心机制与协议汇总", "core": True, "children": []})
        if summaries.get("comparisons"):
            sc_sec_id = _alloc_id("sum-comp", fallback_prefix="sum")
            outline_spec.append({"level": 2, "title": "重要对比辨析汇总", "token": sc_sec_id, "match": "重要对比辨析汇总"})
            cmp_kids: List[Dict[str, Any]] = []
            sum_html.append(f'<div class="sec-block" id="{esc(sc_sec_id)}" data-toc-id="{esc(sc_sec_id)}" data-core="1" data-has-core-kp="1">')
            sum_html.append(anchor_div(sc_sec_id))
            sum_html.append('<h2 class="sum-sec">重要对比辨析汇总</h2>')
            for idx_c, comp in enumerate(summaries["comparisons"], 1):
                ctitle = strip_rich_markup(comp.get("title") or f"对比辨析 {idx_c}")
                sc_id = _alloc_id(f"sum-comp-{idx_c}", fallback_prefix="sum")
                cmp_kids.append({"id": sc_id, "title": ctitle, "core": True})
                if outline_depth != "2":
                    outline_spec.append({"level": 3, "title": ctitle, "token": sc_id, "match": ctitle})
                sum_html.append(
                    f'<div class="search-unit" id="{esc(sc_id)}" data-toc-id="{esc(sc_id)}" data-title="{esc(ctitle)}" data-crumb="重要对比辨析汇总">'
                    + (anchor_div(sc_id) if outline_depth != "2" else "")
                    + f'<h3 class="sub-title">[{esc(comp.get("chapter", ""))}] {esc(ctitle)}</h3>'
                    + render_table_html(comp.get("headers") or [], comp.get("rows") or [])
                    + "</div>"
                )
            sum_html.append("</div>")
            sum_toc["children"].append({"id": sc_sec_id, "title": "重要对比辨析汇总", "core": True, "children": cmp_kids})
        sum_html.append("</section>")
        main_parts.append("\n".join(sum_html))
        toc_tree.append(sum_toc)

    # 4. Optional Syllabus Appendix (sharing the exact same global DOMIdAllocator)
    app_html, app_toc, chk_count = _build_appendix_html(
        appendix_cfg,
        sec_id_map,
        outline_spec,
        outline_depth,
        kp_id_flat_map=kp_id_flat_map,
        for_pdf=for_pdf,
        page_map=page_map,
        id_alloc=id_alloc,
    )
    if app_html and app_toc:
        main_parts.append(app_html)
        toc_tree.append(app_toc)

    # 5. Sidebar TOC HTML
    nav_parts: List[str] = []
    for l1 in toc_tree:
        has_ch = bool(l1.get("children"))
        l1_id = l1["id"]
        tog = '<button class="toc-tog" type="button" aria-label="展开或折叠">▸</button>' if has_ch else '<span class="toc-dot">•</span>'
        nav_parts.append(f'<div class="toc-l1" data-group="{esc(l1_id)}">')
        nav_parts.append(
            f'<div class="toc-row toc-row-1">{tog}<a class="toc-link" href="#{esc(l1_id)}" data-target="{esc(l1_id)}">{esc(l1["title"])}</a></div>'
        )
        if has_ch:
            nav_parts.append('<div class="toc-l1-body">')
            for l2 in l1["children"]:
                l2_id = l2["id"]
                l2_core = "1" if l2.get("core") else "0"
                l2_has_core_kp = "1" if l2.get("has_core_kp") else "0"
                l2_kids = l2.get("children") or []
                tog2 = '<button class="toc-tog" type="button" aria-label="展开或折叠小节">▸</button>' if l2_kids else '<span class="toc-dot">·</span>'
                nav_parts.append(f'<div class="toc-l2" data-core="{l2_core}" data-has-core-kp="{l2_has_core_kp}">')
                nav_parts.append(
                    f'<div class="toc-row toc-row-2">{tog2}<a class="toc-link" href="#{esc(l2_id)}" data-target="{esc(l2_id)}">{esc(l2["title"])}</a></div>'
                )
                if l2_kids:
                    nav_parts.append('<div class="toc-l2-body">')
                    for l3 in l2_kids:
                        l3_id = l3["id"]
                        l3_core = "1" if l3.get("core") else "0"
                        nav_parts.append(
                            f'<div class="toc-row toc-row-3" data-core="{l3_core}">'
                            f'<a class="toc-link" href="#{esc(l3_id)}" data-target="{esc(l3_id)}">{esc(l3["title"])}</a>'
                            f"</div>"
                        )
                    nav_parts.append("</div>")
                nav_parts.append("</div>")
            nav_parts.append("</div>")
        nav_parts.append("</div>")

    key_hash = hashlib.md5(out_prefix.encode("utf-8")).hexdigest()[:10]
    store_key_js = json.dumps(f"starnote_web_state_{key_hash}_v3")
    chk_key_js = json.dumps(f"starnote_web_chk_{key_hash}_v3")
    core_banner_msg = (
        "★ 当前处于「考前冲刺重点模式」：已隐藏非核心重点小节与拓展知识点（保留章首导读卡、核心重点、练习与精华汇总）"
        if has_any_core
        else "★ 当前课程未标注大纲核心重点（exam_level='core'），仅保留精华汇总与练习；点击右侧恢复全书"
    )
    quiz_btns_html = ""
    if total_exercises > 0 or has_any_ex_refs:
        quiz_btns_html += '<button class="btn" id="quizOnlyBtn" type="button" title="仅显示全书随堂与模拟练习题">📝 只看习题</button>'
    if total_exercises > 0:
        quiz_btns_html += '<button class="btn" id="blindQuizBtn" type="button" title="盲刷自测模式：默认隐藏答案直到手动点击或按 Space">🎯 盲刷</button>'
        quiz_btns_html += '<button class="btn" id="toggleAllAnsBtn" type="button" title="一键展开或隐藏全部参考答案">展开答案</button>'
    body_cls = ' class="pdf-export"' if for_pdf else ""

    full_html = substitute_template(
        TEMPLATE_HTML,
        {
            "<!--__BODY_CLASS__-->": body_cls,
            "<!--__PAGE_TITLE__-->": esc(out_prefix if for_pdf else f"{out_prefix}（网页版）"),
            "<!--__BRAND_TEXT__-->": esc(course_name),
            "<!--__QUIZ_BTNS__-->": quiz_btns_html,
            "<!--__CHAPTER_OPTS__-->": "".join(chapter_filter_opts),
            "<!--__CORE_BANNER_TEXT__-->": esc(core_banner_msg),
            "<!--__TOC_NAV__-->": "\n".join(nav_parts),
            "<!--__MAIN_CONTENT__-->": "\n".join(main_parts),
            "__STORE_KEY_JS__": store_key_js,
            "__CHK_KEY_JS__": chk_key_js,
        },
    )

    return {
        "html": full_html,
        "outline_spec": outline_spec,
        "image_count": len(img_meta),
        "missing_images": missing_imgs,
        "checklist_count": chk_count,
        "exercise_count": total_exercises,
    }


def export_web_reader(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    cfg: Dict[str, Any],
    workspace: Path,
    out_prefix: str,
    out_dir: Optional[Path] = None,
    single_file: bool = True,
    outline_depth: str = "auto",
    include_globals: bool = False,
    page_map: Optional[Dict[str, int]] = None,
) -> Dict[str, Any]:
    workspace = Path(workspace).resolve()
    target_dir = Path(out_dir).resolve() if out_dir is not None else workspace
    target_dir.mkdir(parents=True, exist_ok=True)
    res_folder_name = f"{out_prefix}_网页版资源"
    res_dir = None if single_file else (target_dir / res_folder_name)
    out_html = target_dir / f"{out_prefix}_网页版.html"

    res = build_html_document(
        chapters=chapters,
        summaries=summaries,
        cfg=cfg,
        workspace=workspace,
        out_prefix=out_prefix,
        res_dir=res_dir,
        res_folder_name=res_folder_name,
        for_pdf=False,
        single_file=single_file,
        outline_depth=outline_depth,
        include_cover=True,
        include_globals=include_globals,
        include_appendix=True,
        page_map=page_map,
    )
    out_html.write_text(res["html"], encoding="utf-8")
    mode_tag = "单文件内嵌" if single_file else f"外置资源目录 {res_folder_name}"
    print(
        f"[WEB] 已生成：{out_html.name}（{out_html.stat().st_size / 1024:.1f} KB，{mode_tag}，"
        f"图片 {res['image_count']} 张，练习 {res['exercise_count']} 道）"
    )
    return {
        "html_path": out_html,
        "res_dir": res_dir if res_dir is not None else target_dir,
        "image_count": res["image_count"],
        "missing_images": res["missing_images"],
        "checklist_count": res["checklist_count"],
        "exercise_count": res["exercise_count"],
    }


def verify_web_output(html_path: Path) -> List[str]:
    """Validate generated HTML exists, has zero broken local image links, valid script, and unique DOM ids."""
    errs: List[str] = []
    if not html_path.exists():
        return [f"{html_path.name}: 网页版 HTML 文件不存在"]
    content = html_path.read_text(encoding="utf-8")
    if len(content) < 500:
        errs.append(f"{html_path.name}: HTML 内容异常过短")

    base_dir = html_path.parent
    img_srcs = re.findall(r'<img\b[^>]*\bsrc="([^"]+)"', content)
    broken = []
    for src in img_srcs:
        if not src or src.startswith(("http://", "https://", "data:", "file://")):
            continue
        rel = unquote(src).lstrip("./")
        p = base_dir / rel
        if not p.exists() or p.stat().st_size <= 0:
            broken.append(src)
    if broken:
        errs.append(f"{html_path.name}: 存在 {len(broken)} 处图片死链 -> {broken[:5]}")

    if "<script>" not in content or "</script>" not in content:
        errs.append(f"{html_path.name}: 缺少内嵌交互脚本 <script>")

    ext_cdn = re.findall(r'<(?:script|link)\b[^>]+(?:src|href)=["\'](https?://[^"\']+)["\']', content, re.IGNORECASE)
    if ext_cdn:
        errs.append(f"{html_path.name}: 检测到外部 CDN 引用（违反 100% 离线要求）-> {ext_cdn[:5]}")

    dom_ids = re.findall(r'(?<![\w-])id="([^"]+)"', content)
    dup_ids = sorted({i for i in dom_ids if dom_ids.count(i) > 1})
    if dup_ids:
        errs.append(f"{html_path.name}: 存在重复 DOM id -> {dup_ids[:5]}")

    # Check internal hash jump targets exist
    id_set = set(dom_ids)
    broken_hashes: List[str] = []
    for href in re.findall(r'<a\b[^>]*\bhref="#([^"]+)"', content):
        if href not in id_set:
            broken_hashes.append(href)
    if broken_hashes:
        errs.append(f"{html_path.name}: 存在 {len(broken_hashes)} 处内部锚点死链 -> {broken_hashes[:5]}")

    return errs
