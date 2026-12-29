#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPTX/PPT/PDF slide preprocessor for course ppt v6.5 (PyMuPDF + python-pptx + parallel PIL pipeline)."""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
import io
import json
import os
import re
import statistics
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from PIL import Image

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _core.focus_engine import _norm as _focus_norm, rank_slide_focus  # noqa: E402
from _core.imaging import (  # noqa: E402,F401
    cap_image_width, find_cjk_font_path, image_color_complexity, make_contact_sheets, make_strip, trim_near_white,
)
from _core.ppt_convert import convert_ppts_to_pdf  # noqa: E402
from _core.pptx_native import PPTX_AVAILABLE, Presentation as _PptxPresentation, extract_pptx  # noqa: E402
from _core.state_io import (  # noqa: E402,F401
    atomic_write_json, load_build_state, natural_sort_key, now_iso, rel_to_workspace, save_build_state, setup_win32_utf8_stdio,
)

try:
    import numpy as np
except Exception:  # pragma: no cover
    np = None  # type: ignore

try:
    import pymupdf as fitz  # type: ignore
except Exception:
    try:
        import fitz  # type: ignore
    except Exception:
        fitz = None  # type: ignore

setup_win32_utf8_stdio()

EXCLUDED_PDF_KEYWORDS = ("复习笔记", "复习全书", "速查小册子", "待确认与遗漏清单", "索引", "study_guide")
EXCLUDED_DIR_NAMES = {".tmp", ".git", "chapters_data", "assets", "figures", "scripts", "outputs", "__pycache__", "复习手册"}
_rel_to_workspace = rel_to_workspace
_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_RE_BASE64_DATA_URI = re.compile(r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=]+(?:[\r\n]+[A-Za-z0-9+/=]+)*")
_RE_SLIDE_NUM_LINE = re.compile(r"^\s*(?:[-—·]*\s*\d{1,3}\s*[-—·]*|\d{1,3}\s*/\s*\d{1,3}|[Pp]\.?\s*\d{1,3}|第\s*\d{1,3}\s*页)\s*$")
# Tech-version tokens guarded in fallback digit extraction (JDK_17, Java 8, UTF-8, HTTP-2, DB2, Go1.18, Tomcat 10, etc.)
_RE_TECH_VER = re.compile(
    r"(?<![A-Za-z0-9])(?:jdk|jre|jvm|java|http|https|utf|html|css|ecmascript|python|py|node|vue|react|"
    r"tomcat|mysql|redis|spring(?:\s+boot)?|maven|gradle|docker|k8s|ubuntu|centos|ipv|tls|ssl|oauth|"
    r"rfc|gbk|sha|md|base|log4j|servlet|jsp|jdbc|junit|nginx|es|js|ts|ec|db|go|h|s|v)[\s_\-]*\d{1,2}(?:\.\d+)?(?![A-Za-z0-9])",
    re.I,
)
_TECH_SHORT_PREFIX = frozenset({"es", "js", "ts", "ec", "db", "go", "h", "s", "v"})


def _parse_cn_or_int(token: str) -> Optional[int]:
    s = str(token or "").strip()
    if not s: return None
    if s.isdigit(): return int(s)
    if s in _CN_DIGITS: return _CN_DIGITS[s]
    if "十" in s:
        a, b = s.split("十", 1)
        t, o = (1 if not a else _CN_DIGITS.get(a)), (0 if not b else _CN_DIGITS.get(b))
        return None if (t is None or o is None) else t * 10 + o
    return None

def infer_chapter_num(rel_path: str, fallback: int = 1) -> int:
    """Infer chapter number cleanly (Chinese numerals, word boundaries, preserves Ch 0, ignores JDK17/Java_8/HTTP-2/DB2/Go1.18)."""
    norm, stem = rel_path.replace("\\", "/"), Path(rel_path.replace("\\", "/")).stem
    if (m := re.search(r"第\s*([0-9零〇一二两三四五六七八九十]{1,3})\s*章", norm)) and (v := _parse_cn_or_int(m.group(1))) is not None and 0 <= v <= 99: return v
    if (m := re.search(r"(?<![A-Za-z0-9])(?:ch|chap|chapter|unit|lec|lecture|module|part)[_\-\s]*0*(\d{1,2})\b", norm, re.I)) and 0 <= int(m.group(1)) <= 99: return int(m.group(1))
    if (m := re.search(r"(?:^|/)0*(\d{1,2})(?:\.\d+)?[_\-\s\.]", norm)) and 0 <= int(m.group(1)) <= 99: return int(m.group(1))
    if (m := re.match(r"^([A-Za-z]{1,2})0*(\d{1,2})(?:[_\-\s\.]|$)", stem)) and m.group(1).lower() not in _TECH_SHORT_PREFIX and 0 <= int(m.group(2)) <= 99: return int(m.group(2))
    if re.fullmatch(r"0*(\d{1,2})", stem) and 0 <= int(stem) <= 99: return int(stem)
    for d in re.findall(r"(?<![A-Za-z0-9])\d{1,2}(?![A-Za-z0-9])", _RE_TECH_VER.sub(" ", stem)):
        if 1 <= int(d) <= 99: return int(d)
    return fallback

def make_safe_slug(stem: str) -> str:
    return (re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", stem).strip("_")[:60]) or "slide"

def make_unique_slug(stem: str, rel_file: str, used_slugs: Set[str]) -> str:
    base = make_safe_slug(stem)
    if base not in used_slugs: used_slugs.add(base); return base
    h, n = hashlib.md5(rel_file.encode("utf-8")).hexdigest()[:6], 2
    cand = f"{base[:53]}_{h}"
    while cand in used_slugs: cand, n = f"{base[:50]}_{h}_{n}", n + 1
    used_slugs.add(cand); return cand

def parse_chapter_filter(spec: Optional[str]) -> Optional[Set[int]]:
    if not spec: return None
    out: Set[int] = set()
    for part in (p.strip() for p in spec.split(",") if p.strip()):
        if "-" in part: a, b = part.split("-", 1); out.update(range(int(a.strip()), int(b.strip()) + 1))
        else: out.add(int(part))
    return out

def strip_legacy_base64_jsons(legacy_dir: Path, out_dir: Path, chapter_filter: Optional[Set[int]] = None) -> int:
    out_dir.mkdir(parents=True, exist_ok=True); count = before = after = 0
    for src in sorted(legacy_dir.glob("ch*.json")):
        if chapter_filter is not None and not ((m := re.search(r"(\d+)", src.stem)) and int(m.group(1)) in chapter_filter): continue
        before += src.stat().st_size; dst = out_dir / src.name
        dst.write_text(_RE_BASE64_DATA_URI.sub("<BASE64_OMITTED>", src.read_text(encoding="utf-8")), encoding="utf-8")
        after += dst.stat().st_size; count += 1
    print(f"[STRIP] {count} files -> {out_dir} ({before / 1048576:.2f} MB -> {after / 1048576:.2f} MB)")
    return count

def discover_source_files(workspace: Path, pattern: str, recursive: bool, excluded_rel_paths: Optional[Set[str]] = None) -> Tuple[List[Path], List[Path]]:
    pdfs, ppts, excl = [], [], {p.replace("\\", "/") for p in (excluded_rel_paths or set())}
    for p in (workspace.rglob("*") if recursive else workspace.glob("*")):
        if not p.is_file(): continue
        rel = p.relative_to(workspace)
        if rel.as_posix() in excl or any(part in EXCLUDED_DIR_NAMES or part.startswith(".") or part.endswith("_网页版资源") for part in rel.parts[:-1]): continue
        ext = p.suffix.lower()
        if ext == ".pdf" and not any(kw in p.name for kw in EXCLUDED_PDF_KEYWORDS) and (pattern == "*.pdf" or p.match(pattern)): pdfs.append(p)
        elif ext in {".ppt", ".pptx"}: ppts.append(p)
    pdfs.sort(key=lambda p: natural_sort_key(str(p.relative_to(workspace))))
    ppts.sort(key=lambda p: natural_sort_key(str(p.relative_to(workspace))))
    return pdfs, ppts


def is_red_rgb(r: int, g: int, b: int) -> bool:
    return (r >= 150 and (r - g) >= 50 and (r - b) >= 50) or (r >= 185 and g <= 135 and b <= 85)


def rgb_int_to_tuple(color_int: int) -> Tuple[int, int, int]:
    return ((color_int >> 16) & 255, (color_int >> 8) & 255, color_int & 255)


def _save_fast_png_and_sha1(im: Image.Image, out_path: Path) -> str:
    buf = io.BytesIO()
    im.save(buf, format="PNG", compress_level=1, optimize=False)
    raw = buf.getvalue()
    out_path.write_bytes(raw)
    return "sha1:" + hashlib.sha1(raw).hexdigest()[:16]


def _text_blocks_from_dict(td: Dict[str, Any]) -> List[Tuple[float, float, float, float, str, int, int]]:
    out = []
    for idx, blk in enumerate(td.get("blocks") or ()):
        bb = blk.get("bbox", (0, 0, 0, 0))
        if blk.get("type") == 0 and len(bb) == 4:
            txt = "\n".join("".join(sp.get("text", "") for sp in ln.get("spans") or ()) for ln in blk.get("lines") or ())
            out.append((float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3]), txt, idx, 0))
    return out


def collect_underline_segments(page: Any, drawings: Optional[Sequence[Dict[str, Any]]] = None) -> List[Tuple[float, float, float]]:
    # get_drawings() returns unrotated mediabox coords in PyMuPDF, so use mediabox for Y-band gating.
    mb = getattr(page, "mediabox", page.rect)
    pw, ph = max(1.0, float(mb.width)), max(1.0, float(mb.height))
    segs: List[Tuple[float, float, float]] = []
    if drawings is None:
        try:
            drawings = page.get_drawings()
        except Exception:
            return segs

    def _add_rect(r: Any) -> None:
        if r is not None:
            ly = 0.5 * (float(r.y0) + float(r.y1))
            if 8.0 <= float(r.width) <= pw * 0.82 and float(r.height) <= 3.5 and (ph * 0.14 <= ly <= ph * 0.92):
                segs.append((float(r.x0), float(r.x1), ly))

    for d in drawings:
        _add_rect(d.get("rect"))
        for it in d.get("items", ()):
            if not it:
                continue
            if it[0] == "l" and len(it) >= 3:
                p1, p2 = it[1], it[2]
                ly = 0.5 * (float(p1.y) + float(p2.y))
                if abs(float(p1.y) - float(p2.y)) <= 2.0 and 8.0 <= abs(float(p2.x) - float(p1.x)) <= pw * 0.82 and (ph * 0.14 <= ly <= ph * 0.92):
                    segs.append((min(float(p1.x), float(p2.x)), max(float(p1.x), float(p2.x)), ly))
            elif it[0] == "re" and len(it) >= 2:
                _add_rect(it[1])
    return segs


def span_is_underlined(bbox: Tuple[float, float, float, float], segs: List[Tuple[float, float, float]], page_spans: Optional[List[Tuple[float, float, float, float]]] = None) -> bool:
    sx0, sy0, sx1, sy1 = bbox
    sw, sh, s_cx = max(1.0, sx1 - sx0), max(1.0, sy1 - sy0), 0.5 * (sx0 + sx1)
    for lx0, lx1, ly in segs:
        if not ((sy1 - 3.5) <= ly <= (sy1 + 5.0)):
            continue
        ov = min(sx1, lx1) - max(sx0, lx0)
        if not (ov >= 0.45 * sw or ov >= 10.0):
            continue
        seg_w, l_cx, gap_above = max(1.0, lx1 - lx0), 0.5 * (lx0 + lx1), ly - sy1
        hugs = gap_above <= max(2.4, sh * 0.20)
        wide_div = seg_w > max(sw * 1.65, sw + 60.0) and seg_w > 120.0
        if page_spans:
            blocked = False
            for ob in page_spans:
                if ob == bbox or ob[1] < ly - 1.5 or ob[1] > ly + 14.0:
                    continue
                ow = max(1.0, ob[2] - ob[0])
                if (min(lx1, ob[2]) - max(lx0, ob[0])) < 0.40 * min(seg_w, ow):
                    continue
                gap_below = ob[1] - ly
                if wide_div or (hugs and sw < 70 and ow < 70 and seg_w < 100 and gap_above >= 1.2 and gap_below >= 0.5 and abs(s_cx - l_cx) <= 8 and abs(0.5 * (ob[0] + ob[2]) - l_cx) <= 8) or (not hugs and gap_below <= 10.0 and gap_above >= gap_below * 0.75):
                    blocked = True
                    break
            if blocked:
                continue
        return True
    return False


def dedup_phrases(items: List[str], ignore_set: Optional[Set[str]] = None, max_items: int = 36) -> List[str]:
    seen, out, ign = set(), [], ignore_set or set()
    for raw in items:
        s = re.sub(r"\s+", " ", raw).strip()
        if len(s) >= 2 and s not in seen and s not in ign and not re.fullmatch(r"[\d\.\-/%]+", s):
            seen.add(s)
            out.append(s)
            if len(out) >= max_items:
                break
    return out


def _apply_pdf_image_transform(im: Image.Image, transform: Any, page_rotation: int = 0) -> Image.Image:
    if isinstance(transform, (tuple, list)) and len(transform) == 6:
        a, b, c, d = (float(v) for v in transform[:4])
        if abs(b) > abs(a) and abs(c) > abs(d):
            im = im.transpose(Image.Transpose.ROTATE_270 if (b > 0 and c < 0) else (Image.Transpose.ROTATE_90 if (b < 0 and c > 0) else (Image.Transpose.TRANSPOSE if (b > 0 and c > 0) else Image.Transpose.TRANSVERSE)))
        elif a < 0 and d < 0:
            im = im.transpose(Image.Transpose.ROTATE_180)
        else:
            if a < 0:
                im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
            if d < 0:
                im = im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
    op = {90: Image.Transpose.ROTATE_270, 180: Image.Transpose.ROTATE_180, 270: Image.Transpose.ROTATE_90}.get(int(page_rotation or 0) % 360)
    return im.transpose(op) if op is not None else im


def _display_bbox_for_page(page: Any, raw_bbox: Any) -> Any:
    rect = fitz.Rect(raw_bbox)
    if int(getattr(page, "rotation", 0) or 0) % 360 != 0:
        try:
            rect = rect * page.rotation_matrix
        except (AttributeError, TypeError, ValueError):
            pass
    return rect


def _detect_repeated_template_xrefs(doc: Any, img_infos_out: Optional[List[List[Dict[str, Any]]]] = None) -> Set[int]:
    placements: Dict[int, Dict[int, Tuple[float, float, float, float]]] = {}
    for p_idx in range(len(doc)):
        pg = doc[p_idx]
        pw, ph = max(1.0, float(pg.rect.width)), max(1.0, float(pg.rect.height))
        try:
            infos = pg.get_image_info(xrefs=True)
        except Exception:
            infos = []
        if img_infos_out is not None:
            img_infos_out.append(infos)
        for info in infos:
            xref = int(info.get("xref", 0) or 0)
            if xref > 0 and not (r := _display_bbox_for_page(pg, info.get("bbox", (0, 0, 0, 0))) & pg.rect).is_empty:
                placements.setdefault(xref, {})[p_idx + 1] = (float(r.x0) / pw, float(r.y0) / ph, float(r.x1) / pw, float(r.y1) / ph)
    repeated: Set[int] = set()
    for xref, pboxes in placements.items():
        if len(pboxes) < 3:
            continue
        boxes = list(pboxes.values())
        if max(max(b[k] for b in boxes) - min(b[k] for b in boxes) for k in range(4)) > 0.04:
            continue
        med_area = statistics.median(max(0.0, (b[2] - b[0]) * (b[3] - b[1])) for b in boxes)
        edge_ratio = sum(1 for b in boxes if b[3] <= 0.18 or b[1] >= 0.84 or b[2] <= 0.15 or b[0] >= 0.85) / len(boxes)
        if med_area < 0.06 or med_area >= 0.85 or edge_ratio >= 0.70:
            repeated.add(xref)
    return repeated


def _count_overlap_chars(clip_rect: Any, span_records: Optional[Sequence[Tuple[float, float, float, float, int]]]) -> Optional[int]:
    if span_records is None:
        return None
    x0, y0, x1, y1 = float(clip_rect.x0), float(clip_rect.y0), float(clip_rect.x1), float(clip_rect.y1)
    return sum(cl for sx0, sy0, sx1, sy1, cl in span_records if sx1 > x0 and sx0 < x1 and sy1 > y0 and sy0 < y1)


def _capture_embedded_raw(doc: Any, page: Any, info: Dict[str, Any], repeated_xrefs: Set[int], span_records: Optional[Sequence[Tuple[float, float, float, float, int]]] = None) -> Optional[Tuple[Image.Image, Any]]:
    xref = int(info.get("xref", 0) or 0)
    if xref <= 0 or xref in repeated_xrefs:
        return None
    clip = _display_bbox_for_page(page, info.get("bbox", (0, 0, 0, 0))) & page.rect
    if clip.is_empty:
        return None
    bw, bh = max(0.0, float(clip.width)), max(0.0, float(clip.height))
    area_ratio = (bw * bh) / (max(1.0, float(page.rect.width)) * max(1.0, float(page.rect.height)))
    if bw < 90 or bh < 70 or area_ratio < 0.025 or area_ratio >= 0.94 or clip.width < 20 or clip.height < 20:
        return None
    ov = _count_overlap_chars(clip, span_records)
    if ov is not None:
        if ov > 30:
            return None
    else:
        try:
            if len("".join((page.get_text("text", clip=clip) or "").split())) > 30:
                return None
        except Exception:
            pass
    try:
        sc = max(1.8, min(2.8, 1250.0 / max(clip.width, 1.0)))
        pix = page.get_pixmap(clip=clip, matrix=fitz.Matrix(sc, sc), alpha=False)
        return Image.frombytes("RGB", [pix.width, pix.height], pix.samples), clip
    except Exception:
        try:
            base = doc.extract_image(xref)
            if not base or not base.get("image"):
                return None
            with Image.open(io.BytesIO(base["image"])) as raw_im:
                if raw_im.mode in ("RGBA", "LA", "P"):
                    rgba = raw_im.convert("RGBA")
                    im = Image.new("RGB", rgba.size, (255, 255, 255))
                    im.paste(rgba, mask=rgba.split()[3])
                else:
                    im = raw_im.convert("RGB")
            return _apply_pdf_image_transform(im, info.get("transform"), getattr(page, "rotation", 0)), clip
        except Exception:
            return None


def _finalize_embedded_image(im: Image.Image, out_path: Optional[Path] = None, max_width_px: int = 1500) -> Optional[Tuple[Image.Image, Optional[str]]]:
    light, quant = image_color_complexity(im)
    if quant < 8 or light >= 0.94:
        return None
    out_im = cap_image_width(trim_near_white(im), max_width_px=max_width_px)
    return out_im, (_save_fast_png_and_sha1(out_im, out_path) if out_path is not None else None)


def is_meaningful_embedded_image(doc: Any, page: Any, info: Dict[str, Any], repeated_xrefs: Set[int]) -> Optional[Image.Image]:
    cap = _capture_embedded_raw(doc, page, info, repeated_xrefs)
    res = _finalize_embedded_image(cap[0]) if cap is not None else None
    return res[0] if res else None


def looks_like_vector_diagram_page(page: Any, text_char_count: int, drawings: Optional[Sequence[Dict[str, Any]]] = None) -> bool:
    if drawings is None:
        try:
            drawings = page.get_drawings()
        except Exception:
            return False
    if len(drawings) < 28:
        return False
    pw, ph = max(1.0, float(page.rect.width)), max(1.0, float(page.rect.height))
    pa, shapes, diag, xs, ys = pw * ph, 0, 0, [], []
    for d in drawings:
        raw_r = d.get("rect")
        if raw_r is None:
            continue
        r = _display_bbox_for_page(page, raw_r) & page.rect
        if r.is_empty or r.y1 < ph * 0.10 or r.y0 > ph * 0.94 or (r.width < 4 and r.height < 4) or (r.width * r.height) / pa > 0.85:
            continue
        shapes += 1
        xs.extend((r.x0, r.x1))
        ys.extend((r.y0, r.y1))
        for it in d.get("items", ()):
            if it and ((it[0] == "c" and r.width > 28 and r.height > 28 and (r.width * r.height) / pa < 0.25) or (it[0] == "l" and abs(it[2].x - it[1].x) > 8 and abs(it[2].y - it[1].y) > 8)):
                diag += 1
    return shapes >= 28 and bool(xs) and (max(xs) - min(xs)) / pw >= 0.30 and (max(ys) - min(ys)) / ph >= 0.25 and ((diag >= 12 and text_char_count < 220) or (shapes >= 60 and text_char_count < 110))


def _rects_close(a: Any, b: Any, m: float) -> bool:
    return not (a.x1 + m < b.x0 or b.x1 + m < a.x0 or a.y1 + m < b.y0 or b.y1 + m < a.y0)


def _rect_area(r: Any) -> float:
    return max(0.0, float(r.width)) * max(0.0, float(r.height))


def _rect_overlap_ratio(a: Any, b: Any) -> float:
    inter = a & b
    return 0.0 if inter.is_empty or (denom := min(_rect_area(a), _rect_area(b))) <= 0 else _rect_area(inter) / denom


def _identify_prose_text_rects(page: Any, text_blocks: Optional[Sequence[Any]] = None) -> List[Any]:
    pw, prose = max(1.0, float(page.rect.width)), []
    for blk in (text_blocks if text_blocks is not None else (page.get_text("blocks") or [])):
        if len(blk) >= 7 and blk[6] == 0:
            r, txt = _display_bbox_for_page(page, blk[:4]) & page.rect, str(blk[4] or "").strip()
            lines = [ln for ln in txt.splitlines() if ln.strip()]
            if not r.is_empty and ((len(lines) >= 3 and len(txt) >= 50) or (len(txt) >= 80 and r.width > pw * 0.42)):
                prose.append(r)
    return prose


def cluster_vector_diagrams(
    page: Any, merge_margin: float = 16.0, min_primitives: int = 3, min_width: float = 80.0,
    min_height: float = 50.0, padding: float = 8.0, drawings: Optional[Sequence[Dict[str, Any]]] = None,
    text_blocks: Optional[Sequence[Any]] = None,
) -> List[Any]:
    if fitz is None:
        return []
    pr = page.rect
    pw, ph = max(1.0, float(pr.width)), max(1.0, float(pr.height))
    pa, hy, fy = pw * ph, ph * 0.11, ph * 0.92
    blocks = text_blocks if text_blocks is not None else (page.get_text("blocks") or [])
    prose = _identify_prose_text_rects(page, text_blocks=blocks)
    if drawings is None:
        try:
            drawings = page.get_drawings() or []
        except Exception:
            return []
    cands: List[Tuple[Any, int]] = []
    for d in drawings:
        if (raw_r := d.get("rect")) is None:
            continue
        r = _display_bbox_for_page(page, raw_r) & pr
        if r.is_empty or _rect_area(r) > pa * 0.80 or (r.width > pw * 0.92 and r.height > ph * 0.85) or (r.y1 <= hy and r.height < 14) or (r.y0 >= fy and r.height < 18) or (r.width < 6 and r.height < 6):
            continue
        if (r.height < 4 and r.width < pw * 0.65 and any(_rects_close(r, p, 3.0) for p in prose)) or any(p.contains(r) and _rect_area(r) < _rect_area(p) * 0.35 for p in prose):
            continue
        cands.append((r, max(1, len(d.get("items") or []))))
    if not cands:
        return []
    parent = list(range(len(cands)))

    def _find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for i in range(len(cands)):
        for j in range(i + 1, len(cands)):
            if _rects_close(cands[i][0], cands[j][0], merge_margin):
                parent[_find(j)] = _find(i)
    groups: Dict[int, List[Tuple[Any, int]]] = {}
    for i, item in enumerate(cands):
        groups.setdefault(_find(i), []).append(item)
    labels = [
        r for blk in blocks if len(blk) >= 7 and blk[6] == 0
        and not (r := _display_bbox_for_page(page, blk[:4]) & pr).is_empty
        and r.y1 > hy and r.y0 < fy and (t := str(blk[4] or "").strip()) and len(t) <= 60 and not any(p == r for p in prose)
    ]
    res = []
    for items in groups.values():
        if sum(c for _, c in items) < min_primitives:
            continue
        bb = fitz.Rect(items[0][0])
        for r, _ in items[1:]:
            bb |= r
        if bb.width < min_width or bb.height < min_height or _rect_area(bb) > pa * 0.85:
            continue
        for lr in labels:
            if _rects_close(bb, lr, 10.0) and not any(p.intersects(lr) for p in prose):
                bb |= lr
        res.append(fitz.Rect(max(pr.x0, bb.x0 - padding), max(pr.y0, bb.y0 - padding), min(pr.x1, bb.x1 + padding), min(pr.y1, bb.y1 + padding)))
    return sorted(res, key=lambda r: (round(r.y0, 1), round(r.x0, 1)))


def extract_vector_diagram_crops(
    page: Any, out_dir: Path, prefix: str, dpi: int = 180, max_width_px: int = 1500,
    exclude_rects: Optional[Sequence[Any]] = None, drawings: Optional[Sequence[Dict[str, Any]]] = None,
    text_blocks: Optional[Sequence[Any]] = None, pool: Optional[ThreadPoolExecutor] = None,
) -> List[Dict[str, Any]]:
    regions = cluster_vector_diagrams(page, drawings=drawings, text_blocks=text_blocks)
    if exclude_rects:
        regions = [r for r in regions if all(_rect_overlap_ratio(r, er) < 0.25 for er in exclude_rects)]
    if not regions:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    mat = fitz.Matrix(dpi / 72.0, dpi / 72.0)

    def _finish(im: Image.Image, rect: Any, idx: int) -> Optional[Dict[str, Any]]:
        light, quant = image_color_complexity(im)
        if quant < 2 or light >= 0.99:
            return None
        im = cap_image_width(trim_near_white(im), max_width_px=max_width_px)
        fname = f"{prefix}_vec{idx}.png"
        sha = _save_fast_png_and_sha1(im, out_dir / fname)
        return {"file": fname, "kind": "pdf_vector_crop", "bbox": [round(rect.x0, 1), round(rect.y0, 1), round(rect.x1, 1), round(rect.y1, 1)], "width_px": im.width, "height_px": im.height, "sha1": sha}

    jobs = []
    for idx, rect in enumerate(regions, 1):
        pix = page.get_pixmap(matrix=mat, clip=rect, alpha=False)
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        jobs.append(pool.submit(_finish, im, rect, idx) if pool else _finish(im, rect, idx))
    return [r for r in (j.result() if pool else j for j in jobs) if r is not None]


def render_page_fitz_pil(page: Any, scale: float = 2.0) -> Image.Image:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)


def smart_crop_slide(img: Image.Image, max_width_px: int = 1600) -> Tuple[Image.Image, str]:
    if np is None or img.height < 40 or img.width < 40:
        return cap_image_width(trim_near_white(img), max_width_px=max_width_px), "light"
    arr = np.asarray(img.convert("RGB"), dtype=np.uint8)
    h, w, _ = arr.shape
    luma = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]
    samples = np.concatenate([luma[int(h * 0.78):int(h * 0.94), :max(1, int(w * 0.08))].ravel(), luma[int(h * 0.78):int(h * 0.94), min(w - 1, int(w * 0.92)):].ravel(), luma[int(h * 0.25):int(h * 0.75), :max(4, int(w * 0.03))].ravel()])
    bg = float(np.median(samples)) if samples.size else 255.0
    is_dark = bg < 80.0
    mask = (np.abs(luma - bg) > 20.0) if is_dark else ((arr.max(axis=2) < 242) | ((arr.max(axis=2) - arr.min(axis=2)) > 14))
    row_d = mask.mean(axis=1)
    top_cut, top_lim = 0, min(h - 1, int(h * 0.09))
    blank = np.where(row_d[:min(h, top_lim + 10)] < 0.02)[0]
    if blank.size and blank[-1] >= int(h * 0.02):
        for r in range(int(h * 0.03), min(h, top_lim + 8)):
            if row_d[r] < 0.015:
                top_cut = r
    active = mask.copy()
    if top_cut > 0:
        active[:top_cut, :] = False
    bot = min(h - 1, int(h * 0.97))
    if row_d[bot:].size and row_d[bot:].max() < 0.05:
        active[bot:, :] = False
    ys, xs = np.where(active)
    if ys.size and xs.size:
        px, py = max(14, int(w * 0.018)), max(14, int(h * 0.022))
        x1, y1, x2, y2 = max(0, int(xs.min()) - px), max(0, int(ys.min()) - py), min(w, int(xs.max()) + px), min(h, int(ys.max()) + py)
        cropped = img.crop((x1, y1, x2, y2)) if ((x2 - x1) >= int(w * 0.20) and (y2 - y1) >= int(h * 0.15)) else img.copy()
    else:
        cropped = img.copy()
    return cap_image_width(cropped, max_width_px=max_width_px), ("dark" if is_dark else "light")


def make_review_sheets(
    items: List[Tuple[Path, str]], out_dir: Path, prefix: str, cols: Optional[int] = None,
    rows: Optional[int] = None, cell_w: Optional[int] = None, cell_h: Optional[int] = None,
    grid: str = "auto", img_format: str = "jpg",
) -> List[Path]:
    if not items:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    eff = ("2x2" if len(items) <= 4 else "3x3") if grid == "auto" else grid
    cols, rows = ((3, 3) if eff == "3x3" else (2, 2)) if (cols is None or rows is None) else (cols, rows)
    is_3 = cols >= 3 or rows >= 3
    cell_w, cell_h = ((560, 360) if is_3 else (760, 480)) if (cell_w is None or cell_h is None) else (cell_w, cell_h)
    ext = "jpg" if img_format.lower() == "jpg" else "png"
    return make_contact_sheets(
        items, lambda n, _: out_dir / f"{prefix}_sheet_{n:02d}.{ext}", cols=cols, rows=rows, cell_w=cell_w, cell_h=cell_h,
        header_fill=(30, 41, 59), header_h=30 if is_3 else 34, font_size=16 if is_3 else 18,
        label_limit=64 if is_3 else 88, gap=18, pad=20, quality=85, shrink_last_sheet=False,
    )


_RE_SECTION_HDR = re.compile(
    r"^\s*(?:"
    r"(?:§\s*)?\d+\s*\.\s*\d+(?!\s*\.\s*\d)(?:\s|$|[、.．:：\-—])"
    r"|第\s*[一二三四五六七八九十百\d]+\s*[节部分讲篇]\b"
    r"|[一二三四五六七八九十]+[、.．]\s*\S"
    r"|(?:Part|Section|Module)\s+[IVX\d]+\b"
    r")",
    re.I,
)
_RE_SUBSECTION_HDR = re.compile(r"^\s*\d+\.\d+\.\d+\b")
_CONTINUATION_MARKERS = ("(续)", "（续）", "cont.", "continued", "(2)", "（2）", "（二）")
_FOLLOWUP_PREFIXES = (
    "例题", "例:", "例：", "例 ", "练习", "随堂练习", "思考题",
    "q:", "q：", "question", "代码", "源码", "实验", "解析", "答案",
)


def _is_continuation_or_followup(title: str) -> bool:
    s = (title or "").strip()
    if not s:
        return False
    low = s.lower()
    return any(m in low for m in _CONTINUATION_MARKERS) or any(low.startswith(p) for p in _FOLLOWUP_PREFIXES)


def _is_section_divider_slide(
    lines: List[str], prev_lines: List[str], next_lines: Optional[List[str]]
) -> bool:
    if not (1 <= len(lines) <= 2):
        return False
    if not (3 <= sum(len(x) for x in lines) <= 38):
        return False
    if _is_continuation_or_followup(lines[0]):
        return False
    if sum(len(x) for x in prev_lines) < 40:
        return False
    if next_lines is not None and set(lines) < set(next_lines):
        return False
    return True


def _find_best_slide_cut(slides: Sequence[Dict[str, Any]], pos: int, ideal: int, min_c: int, max_c: int) -> int:
    norm_cache: Dict[int, List[str]] = {}

    def _lines(idx: int) -> List[str]:
        if idx not in norm_cache:
            norm_cache[idx] = _norm_slide_lines_for_folding(slides[idx].get("text") or "")
        return norm_cache[idx]

    best_c = ideal
    best_key = (float("-inf"), -abs(ideal - ideal), -ideal)
    n_slides = len(slides)
    for c in range(min_c, max_c + 1):
        score = -abs(c - ideal) * 1.0
        prev_lines = _lines(c - 1)
        curr_lines = _lines(c)
        prev_title = prev_lines[0] if prev_lines else ""
        curr_title = curr_lines[0] if curr_lines else ""

        if curr_title and _RE_SECTION_HDR.match(curr_title):
            score += 65.0
        elif curr_title and _RE_SUBSECTION_HDR.match(curr_title):
            score += 18.0
        next_lines = _lines(c + 1) if c + 1 < n_slides else None
        if _is_section_divider_slide(curr_lines, prev_lines, next_lines):
            score += 45.0
        if curr_title and prev_title and curr_title != prev_title:
            score += 8.0

        if len(prev_lines) >= 2 and set(prev_lines) < set(curr_lines):
            score -= 130.0
        if (curr_title and curr_title == prev_title) or _is_continuation_or_followup(curr_title):
            score -= 80.0

        key = (score, -abs(c - ideal), -c)
        if key > best_key:
            best_key = key
            best_c = c
    return best_c


def _balanced_dp_pack_docs(
    norm: List[Dict[str, Any]], k: int, pdf_cap: int, max_pages: int
) -> Optional[List[List[Dict[str, Any]]]]:
    m = len(norm)
    pages = [int(d.get("pages", len(d.get("slides") or [])) or 0) for d in norm]
    pref = [0] * (m + 1)
    for i, p in enumerate(pages):
        pref[i + 1] = pref[i] + p
    target = pref[m] / float(k)

    dp: List[List[float]] = [[float("inf")] * (m + 1) for _ in range(k + 1)]
    prev_idx: List[List[int]] = [[-1] * (m + 1) for _ in range(k + 1)]
    for j in range(1, m + 1):
        if (pdf_cap == 0 or j <= pdf_cap) and (j == 1 or pref[j] <= max_pages):
            dp[1][j] = (pref[j] - target) ** 2
            prev_idx[1][j] = 0

    for t in range(2, k + 1):
        for j in range(t, m + 1):
            for a in range(j - 1, t - 2, -1):
                cnt = j - a
                if pdf_cap > 0 and cnt > pdf_cap:
                    break
                seg_p = pref[j] - pref[a]
                if cnt > 1 and seg_p > max_pages:
                    break
                if dp[t - 1][a] == float("inf"):
                    continue
                cost = dp[t - 1][a] + (seg_p - target) ** 2
                if cost < dp[t][j]:
                    dp[t][j] = cost
                    prev_idx[t][j] = a

    if dp[k][m] == float("inf"):
        return None
    slices: List[List[Dict[str, Any]]] = []
    cur_j = m
    for t in range(k, 0, -1):
        a = prev_idx[t][cur_j]
        if a < 0:
            return None
        slices.append(norm[a:cur_j])
        cur_j = a
    slices.reverse()
    return slices


def split_chapter_into_shards(raw_docs: List[Dict[str, Any]], max_pdfs: int = 0, max_pages: int = 156) -> List[List[Dict[str, Any]]]:
    if not raw_docs:
        return []
    pdf_cap = int(max_pdfs) if int(max_pdfs) > 0 else 0
    max_pages = max(1, int(max_pages))
    norm: List[Dict[str, Any]] = []
    for doc in raw_docs:
        slides, tot = list(doc.get("slides") or []), int(doc.get("pages", len(doc.get("slides") or [])) or 0)
        if len(slides) > max_pages:
            n_parts = (len(slides) + max_pages - 1) // max_pages
            pos = 0
            for rem_parts in range(n_parts, 1, -1):
                rem_len = len(slides) - pos
                min_c = max(pos + 1, len(slides) - (rem_parts - 1) * max_pages)
                max_c = min(len(slides) - (rem_parts - 1), pos + max_pages)
                ideal = min(max_c, max(min_c, pos + (rem_len + rem_parts // 2) // rem_parts))
                cut = _find_best_slide_cut(slides, pos, ideal, min_c, max_c)
                ck = slides[pos:cut]
                norm.append({
                    **doc,
                    "slides": ck,
                    "pages": len(ck),
                    "page_range": [int(ck[0].get("page", pos + 1)), int(ck[-1].get("page", pos + len(ck)))],
                    "source_pages_total": tot,
                })
                pos = cut
            ck = slides[pos:]
            norm.append({
                **doc,
                "slides": ck,
                "pages": len(ck),
                "page_range": [int(ck[0].get("page", pos + 1)), int(ck[-1].get("page", pos + len(ck)))],
                "source_pages_total": tot,
            })
        else:
            norm.append(doc)

    greedy: List[List[Dict[str, Any]]] = []
    cur: List[Dict[str, Any]] = []
    cur_p = 0
    for d in norm:
        dp = int(d.get("pages", len(d.get("slides") or [])) or 0)
        if cur and ((pdf_cap > 0 and len(cur) >= pdf_cap) or cur_p + dp > max_pages):
            greedy.append(cur)
            cur, cur_p = [d], dp
        else:
            cur.append(d)
            cur_p += dp
    if cur:
        greedy.append(cur)

    k = len(greedy)
    if k <= 1 or len(norm) <= k or len(norm) > 120:
        return greedy
    balanced = _balanced_dp_pack_docs(norm, k, pdf_cap, max_pages)
    return balanced if balanced is not None else greedy


def _format_shard_id(ch_key: str, idx: int, total: int) -> str:
    return f"ch{ch_key}" if total <= 1 else (f"ch{ch_key}{chr(ord('a') + idx)}" if total <= 26 else f"ch{ch_key}_s{idx + 1}")


def _norm_slide_lines_for_folding(text: str) -> List[str]:
    return [s for ln in (text or "").splitlines() if (s := re.sub(r"\s+", " ", ln).strip()) and not _RE_SLIDE_NUM_LINE.match(s)]


def extract_chapter_outline_hints(raw_docs: Sequence[Dict[str, Any]], max_items: int = 24) -> List[str]:
    hints: List[str] = []
    seen: Set[str] = set()
    multi = len(raw_docs) > 1
    for doc in raw_docs:
        slides = doc.get("slides") or []
        fname = Path(str(doc.get("file") or "")).name or str(doc.get("file") or "")
        norm_lines = [_norm_slide_lines_for_folding(sl.get("text") or "") for sl in slides]
        for idx, sl in enumerate(slides):
            lines = norm_lines[idx]
            if not lines:
                continue
            title = lines[0]
            is_hdr = bool(_RE_SECTION_HDR.match(title))
            is_div = idx > 0 and _is_section_divider_slide(
                lines, norm_lines[idx - 1], norm_lines[idx + 1] if idx + 1 < len(slides) else None
            )
            if not (is_hdr or is_div):
                continue
            heading = (title if is_hdr else " ".join(lines))[:60].strip()
            norm_h = re.sub(r"\s+", " ", heading)
            if not norm_h or norm_h in seen:
                continue
            seen.add(norm_h)
            p_no = sl.get("page", idx + 1)
            prefix = f"[{fname} P{p_no}]" if multi else f"[P{p_no}]"
            hints.append(f"{prefix} {norm_h}")
            if len(hints) >= max_items:
                return hints
    return hints


def _slide_fig_signatures(slide: Dict[str, Any], workspace: Path) -> Set[str]:
    if isinstance((pre := slide.get("figure_hashes")), list) and pre:
        return {str(h) for h in pre if h}
    sigs = set()
    for rel in (slide.get("extracted_figures") or []):
        fp = workspace / str(rel)
        try:
            sigs.add("sha1:" + hashlib.sha1(fp.read_bytes()).hexdigest()[:16] if fp.is_file() else str(rel))
        except OSError:
            sigs.add(str(rel))
    return sigs


def build_compact_shard_text(
    shard_docs: List[Dict[str, Any]],
    workspace: Path,
    shard_idx: int = 0,
    shard_total: int = 1,
    chapter_outline: Optional[Sequence[str]] = None,
) -> Tuple[str, int]:
    out, anim_folded = [], 0
    if shard_total > 1:
        shard_pages = sum(int(d.get("pages", len(d.get("slides") or [])) or 0) for d in shard_docs)
        out.append(f"!SHARD_SPAN: 第 {shard_idx + 1}/{shard_total} 片（共 {shard_pages} 页）")
        if chapter_outline:
            out.append(f"!CHAPTER_OUTLINE: {' | '.join(chapter_outline)}")
    for doc in shard_docs:
        pr = doc.get("page_range")
        out.append(f"=== {doc['file']} (P{pr[0]}-P{pr[1]} / 共{doc['source_pages_total']}页) ===" if (isinstance(pr, list) and len(pr) == 2 and doc.get("source_pages_total")) else f"=== {doc['file']} ({doc['pages']}页) ===")
        slides = doc.get("slides") or []
        boiler, core_focus = rank_slide_focus(slides)
        if core_focus: out.append(f"!CORE_FOCUS: {' | '.join(core_focus)}")
        for i, sl in enumerate(slides):
            p_no, figs_i = sl.get("page", i + 1), list(sl.get("extracted_figures") or [])
            lines_i = [ln.strip() for ln in (sl.get("text") or "").splitlines() if ln.strip()]
            if i + 1 < len(slides):
                nxt = slides[i + 1]
                ni, nn = _norm_slide_lines_for_folding(sl.get("text") or ""), _norm_slide_lines_for_folding(nxt.get("text") or "")
                if len(ni) >= 2 and sum(len(x) for x in ni) >= 15 and set(ni) < set(nn):
                    si, sn = _slide_fig_signatures(sl, workspace), _slide_fig_signatures(nxt, workspace)
                    ri, rn = set(dedup_phrases(list(sl.get("red_spans") or []), max_items=12)), set(dedup_phrases(list(nxt.get("red_spans") or []), max_items=12))
                    ui, un = set(dedup_phrases(list(sl.get("underline_spans") or []), max_items=12)), set(dedup_phrases(list(nxt.get("underline_spans") or []), max_items=12))
                    nti, ntn, ti, tn = str(sl.get("speaker_notes") or "").strip(), str(nxt.get("speaker_notes") or "").strip(), sl.get("tables") or [], nxt.get("tables") or []
                    if ((not si) or si.issubset(sn)) and ri.issubset(rn) and ui.issubset(un) and ((not nti) or (nti in ntn)) and ((not ti) or (ti == tn)):
                        out.append(f"[P{p_no}] (动画展开，完整见P{nxt.get('page', i + 2)})")
                        anim_folded += 1
                        continue
            out.append(f"[P{p_no}] " + "\n".join(lines_i) if lines_i else f"[P{p_no}]")
            for ti_idx, tbl in enumerate(sl.get("tables") or [], 1):
                if isinstance(tbl, dict):
                    out.append(f"!TABLE {ti_idx}: headers={tbl.get('headers', [])}")
                    out.extend(f"  | {' | '.join(str(c) for c in row)} |" for row in (tbl.get("rows") or []) if isinstance(row, list))
            reds = [s for s in dedup_phrases(list(sl.get("red_spans") or []), max_items=12) if _focus_norm(s) not in boiler]
            uls = [s for s in dedup_phrases(list(sl.get("underline_spans") or []), max_items=12) if _focus_norm(s) not in boiler]
            bolds = dedup_phrases(list(sl.get("bold_spans") or []), ignore_set=set(reds) | set(uls), max_items=10)
            for tag, vals in (("RED", reds), ("UL", uls), ("BOLD", bolds)):
                if vals:
                    out.append(f"!{tag}: {' | '.join(vals)}")
            if note := str(sl.get("speaker_notes") or "").strip():
                out.append(f"!NOTE: {note}")
            if figs_i:
                fsz, parts = sl.get("figure_sizes") or {}, []
                for rel in figs_i:
                    sz = fsz.get(rel)
                    if isinstance(sz, list) and len(sz) == 2 and sz[0] > 0:
                        parts.append(f"{rel} ({sz[0]}x{sz[1]})")
                    elif (workspace / rel).exists():
                        try:
                            with Image.open(workspace / rel) as im:
                                parts.append(f"{rel} ({im.width}x{im.height})")
                        except (OSError, ValueError):
                            parts.append(rel)
                    else:
                        parts.append(rel)
                out.append(f"!FIG: {', '.join(parts)}")
            if sl.get("needs_visual_fallback") and sl.get("fallback_reasons"):
                out.append(f"!FALLBACK: {', '.join(str(r) for r in sl['fallback_reasons'])}")
        out.append("")
    return "\n".join(out).rstrip() + "\n", anim_folded


def _scan_pdf_meta(pdf_path: Path) -> Tuple[int, str, str]:
    if fitz is None:
        return 0, "", "pymupdf_unavailable"
    try:
        doc = fitz.open(str(pdf_path))
        cnt = len(doc)
        first = next((ln.strip()[:80] for ln in ((doc[0].get_text("text") or "").splitlines() if cnt else []) if ln.strip()), "")
        doc.close()
        return cnt, first, "ok" if cnt > 0 else "empty"
    except Exception as exc:
        return 0, "", f"load_error:{exc}"


def _render_single_page_on_demand(pdf_path: Path, p_no: int, out_png: Path, scale: float = 2.0) -> Optional[Path]:
    if not pdf_path.exists() or p_no <= 0 or fitz is None:
        return None
    out_png.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    try:
        if p_no > len(doc):
            return None
        cropped, _ = smart_crop_slide(render_page_fitz_pil(doc[p_no - 1], scale=scale))
        cropped.save(out_png, format="PNG", compress_level=1, optimize=False)
        return out_png
    finally:
        doc.close()


def _crop_and_save_slide(raw_im: Image.Image, out_png: Path) -> Tuple[str, str, List[int]]:
    cropped, theme = smart_crop_slide(raw_im)
    return _save_fast_png_and_sha1(cropped, out_png), theme, [cropped.width, cropped.height]


def _push_rev(fp: Path, label: str, p_no: int, rev_list: List[Tuple[Path, str]], pg_map: Optional[Dict[int, List[Tuple[Path, str]]]]) -> None:
    rev = (fp, label)
    rev_list.append(rev)
    if pg_map is not None:
        pg_map.setdefault(p_no, []).append(rev)


def _record_fig(figs: List[str], hashes: List[str], curated: List[str], rel_fig: str, digest: str, fp: Path, label: str, p_no: int, rev_list: List[Tuple[Path, str]], pg_map: Optional[Dict[int, List[Tuple[Path, str]]]], fig_sizes: Optional[Dict[str, List[int]]] = None, sz: Optional[List[int]] = None) -> None:
    if rel_fig not in figs:
        figs.append(rel_fig); hashes.append(digest)
    if rel_fig not in curated:
        curated.append(rel_fig)
    if fig_sizes is not None and sz is not None:
        fig_sizes[rel_fig] = sz
    _push_rev(fp, label, p_no, rev_list, pg_map)


def _extract_pdf_with_fitz(
    pdf_path: Path, rel_file: str, slug: str, ch_assets_dir: Path, workspace: Path, scale: float, assets_mode: str,
    ch_slides_rel: List[str], ch_curated_rel: List[str], page_img_lookup: Dict[Tuple[str, int], Path],
    review_inputs: List[Tuple[Path, str]], page_review_map: Optional[Dict[int, List[Tuple[Path, str]]]] = None,
) -> List[Dict[str, Any]]:
    doc, cached_img_infos = fitz.open(str(pdf_path)), []
    total_pages = len(doc)
    repeated_xrefs = _detect_repeated_template_xrefs(doc, img_infos_out=cached_img_infos)
    cached_tds, line_pages = [], {}
    for p_idx in range(total_pages):
        pg, td = doc[p_idx], doc[p_idx].get_text("dict")
        ph = max(1.0, float(pg.rect.height)); cached_tds.append(td)
        for blk in td.get("blocks", ()):
            if blk.get("type") != 0: continue
            for ln in blk.get("lines", ()):
                lb = ln.get("bbox", (0, 0, 0, 0))
                if len(lb) == 4 and ((dlb := _display_bbox_for_page(pg, lb)).y0 < ph * 0.14 or dlb.y1 > ph * 0.88):
                    if 2 <= len(s := re.sub(r"\s+", " ", "".join(sp.get("text", "") for sp in ln.get("spans", ()))).strip()) <= 45:
                        line_pages.setdefault(s, set()).add(p_idx + 1)
    repeated_lines = {t for t, pgs in line_pages.items() if len(pgs) >= max(3, int(total_pages * 0.25))}
    pages_data, pending_slides = [], []
    with ThreadPoolExecutor(max_workers=min(8, max(2, os.cpu_count() or 4))) as pool:
        for p_idx in range(total_pages):
            p_no, page = p_idx + 1, doc[p_idx]
            ph, title_thresh = max(1.0, float(page.rect.height)), max(18.0, max(1.0, float(page.mediabox.height)) * (20.0 / 540.0))
            try: page_drawings = list(page.get_drawings() or [])
            except Exception: page_drawings = []
            ul_segs, td = collect_underline_segments(page, drawings=page_drawings), cached_tds[p_idx]
            page_text_blocks, page_spans, span_records = _text_blocks_from_dict(td), [], []
            lines_out, red_s, bold_s, ul_s, body_tot, body_bold = [], [], [], [], 0, 0
            for blk in td.get("blocks", ()):
                if blk.get("type") != 0: continue
                for ln in blk.get("lines", ()):
                    pieces = []
                    for sp in ln.get("spans", ()):
                        stxt, rb = sp.get("text", ""), sp.get("bbox", (0, 0, 0, 0)); pieces.append(stxt)
                        if not (cs := stxt.strip()): continue
                        has_bb, clen = len(rb) == 4, len("".join(cs.split()))
                        bb = (float(rb[0]), float(rb[1]), float(rb[2]), float(rb[3])) if has_bb else (0.0, 0.0, 0.0, 0.0)
                        dy0 = 0.0
                        if has_bb:
                            page_spans.append(bb); dr = _display_bbox_for_page(page, bb); dy0 = float(dr.y0)
                            span_records.append((float(dr.x0), dy0, float(dr.x1), float(dr.y1), clen))
                        r, g, b = rgb_int_to_tuple(int(sp.get("color", 0)))
                        fn, fs, fl = str(sp.get("font") or "").lower(), float(sp.get("size", 0) or 0), int(sp.get("flags", 0))
                        is_b = bool(fl & 16) or any(k in fn for k in ("bold", "heavy", "black", "msyhbd"))
                        in_hdr = fs >= title_thresh or (has_bb and dy0 < ph * 0.16)
                        if fs < title_thresh and has_bb and ph * 0.16 <= dy0 <= ph * 0.90:
                            body_tot += clen; body_bold += clen if is_b else 0
                        if is_red_rgb(r, g, b): red_s.append(cs)
                        if is_b and not in_hdr: bold_s.append(cs)
                        if has_bb and span_is_underlined(bb, ul_segs, page_spans): ul_s.append(cs)
                    if (jn := re.sub(r"\s+", " ", (joined := "".join(pieces).strip())).strip()) and jn not in repeated_lines:
                        lines_out.append(joined)
            if body_tot >= 30 and (body_bold / body_tot) > 0.60: bold_s = []
            full_text = "\n".join(lines_out).strip(); text_chars = len("".join(full_text.split()))
            img_infos = cached_img_infos[p_idx] if p_idx < len(cached_img_infos) else page.get_image_info(xrefs=True)
            seen_x, emb_futs = set(), []
            for info in img_infos:
                xref = int(info.get("xref", 0) or 0)
                if xref not in seen_x and (cap := _capture_embedded_raw(doc, page, info, repeated_xrefs, span_records=span_records)) is not None:
                    seen_x.add(xref); emb_futs.append((xref, cap[1], pool.submit(_finalize_embedded_image, cap[0], None, 1500)))
            extracted_figs, figure_hashes, figure_sizes, raster_rects, save_futs, fig_seq = [], [], {}, [], [], 0
            for xref, clip_r, fut in emb_futs:
                if (res := fut.result()) is None: continue
                cropped_im, _ = res
                if not clip_r.is_empty: raster_rects.append(clip_r)
                fig_seq += 1; out_fig = ch_assets_dir / f"{slug}_p{p_no:03d}_fig{fig_seq}.png"
                save_futs.append(pool.submit(_save_fast_png_and_sha1, cropped_im, out_fig))
                rel_fig = _rel_to_workspace(out_fig, workspace)
                _record_fig(extracted_figs, figure_hashes, ch_curated_rel, rel_fig, f"xref:{xref}", out_fig, f"{rel_fig} ({rel_file} P{p_no} 局部图{fig_seq})", p_no, review_inputs, page_review_map, figure_sizes, [cropped_im.width, cropped_im.height])
            vec_crops: List[Dict[str, Any]] = []
            if assets_mode == "curated" or not extracted_figs:
                vec_crops = extract_vector_diagram_crops(page, ch_assets_dir, prefix=f"{slug}_p{p_no:03d}", dpi=max(144, int(round(scale * 72))), exclude_rects=raster_rects, drawings=page_drawings, text_blocks=page_text_blocks, pool=pool)
                for vi, vc in enumerate(vec_crops, 1):
                    out_vec = ch_assets_dir / vc["file"]; rel_vec = _rel_to_workspace(out_vec, workspace)
                    _record_fig(extracted_figs, figure_hashes, ch_curated_rel, rel_vec, vc["sha1"], out_vec, f"{rel_vec} ({rel_file} P{p_no} 矢量簇{vi})", p_no, review_inputs, page_review_map, figure_sizes, [int(vc["width_px"]), int(vc["height_px"])])
            for sf in save_futs: sf.result()
            fig_kind = "pdf_vector_crop" if (vec_crops and not raster_rects) else ("embedded_crop" if extracted_figs else "none")
            is_vec = (not extracted_figs) and looks_like_vector_diagram_page(page, text_chars, drawings=page_drawings)
            has_vis, fig_kind = (True, "vector_slide") if is_vec else (bool(extracted_figs), fig_kind)
            page_entry: Dict[str, Any] = {
                "page": p_no, "image": extracted_figs[0] if extracted_figs else "", "extracted_figures": extracted_figs,
                "figure_hashes": figure_hashes, "figure_sizes": figure_sizes, "has_visual_figure": has_vis, "figure_kind": fig_kind,
                "theme": "light", "size": list(figure_sizes[extracted_figs[0]]) if (extracted_figs and extracted_figs[0] in figure_sizes) else [0, 0],
                "red_spans": dedup_phrases(red_s, ignore_set=repeated_lines), "bold_spans": dedup_phrases(bold_s, ignore_set=repeated_lines),
                "underline_spans": dedup_phrases(ul_s, ignore_set=repeated_lines), "text": full_text,
            }
            if assets_mode == "all" or is_vec:
                out_png = ch_assets_dir / f"{slug}_p{p_no:03d}.png"; slide_rel = _rel_to_workspace(out_png, workspace)
                page_entry["image"] = extracted_figs[0] if extracted_figs else slide_rel
                ch_slides_rel.append(slide_rel); page_img_lookup[(rel_file, p_no)] = page_img_lookup[(pdf_path.name, p_no)] = out_png
                had_figs = bool(extracted_figs)
                if is_vec:
                    extracted_figs.append(slide_rel); ch_curated_rel.append(slide_rel)
                    _push_rev(out_png, f"{slide_rel} ({rel_file} P{p_no} 矢量图示页)", p_no, review_inputs, page_review_map)
                elif assets_mode == "all" and not had_figs:
                    _push_rev(out_png, f"{slide_rel} ({rel_file} P{p_no})", p_no, review_inputs, page_review_map)
                pending_slides.append((page_entry, pool.submit(_crop_and_save_slide, render_page_fitz_pil(page, scale=scale), out_png), slide_rel, is_vec))
            pages_data.append(page_entry)
        for entry, fut, slide_rel, is_vec in pending_slides:
            s_sha1, theme, img_size = fut.result()
            entry["theme"], entry["figure_sizes"][slide_rel] = theme, img_size
            if entry["size"] == [0, 0] or entry["image"] == slide_rel: entry["size"] = img_size
            if is_vec: entry["figure_hashes"].append(s_sha1)
    doc.close()
    return pages_data


def _scan_pptx_meta(pptx_path: Path) -> Tuple[int, str, str]:
    if not PPTX_AVAILABLE or _PptxPresentation is None: return 0, "", "pptx_unavailable"
    try:
        prs = _PptxPresentation(str(pptx_path)); cnt, first = len(prs.slides), ""
        if cnt:
            s0 = prs.slides[0]
            try: first = s0.shapes.title.text_frame.text.strip()[:80] if (s0.shapes.title and s0.shapes.title.has_text_frame) else ""
            except (AttributeError, KeyError, ValueError): pass
            first = first or next((sh.text_frame.text.strip().splitlines()[0].strip()[:80] for sh in s0.shapes if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip()), "")
        return cnt, first, "ok" if cnt > 0 else "empty"
    except Exception as exc: return 0, "", f"load_error:{exc}"


def _extract_pptx_native(
    pptx_path: Path, rel_file: str, slug: str, ch_assets_dir: Path, workspace: Path, meta_dir: Path,
    scale: float, com_fallback: bool, force: bool, ch_slides_rel: List[str], ch_curated_rel: List[str],
    review_inputs: List[Tuple[Path, str]], page_review_map: Optional[Dict[int, List[Tuple[Path, str]]]] = None,
) -> List[Dict[str, Any]]:
    deck, fb_map, pages_data = extract_pptx(pptx_path, assets_dir=ch_assets_dir, chapter_slug=slug), {}, []
    if com_fallback and deck.get("fallback_slides") and fitz is not None:
        try:
            converted, _ = convert_ppts_to_pdf([pptx_path], workspace, meta_dir / "converted_pdfs", force=force)
            for sno in (deck["fallback_slides"] if converted else ()):
                if rnd := _render_single_page_on_demand(converted[0], int(sno), ch_assets_dir / f"{slug}_s{int(sno):03d}_fallback.png", scale=scale):
                    fb_map[int(sno)] = rnd
        except Exception as exc:
            print(f"[WARN] PPTX 复杂页视觉回退失败: {rel_file} -> {exc}", file=sys.stderr)
    for sl in deck.get("slides") or []:
        s_num = int(sl["slide_num"])
        lines = ([t] if (t := str(sl.get("title") or "").strip()) else []) + [("  " * int(p.get("level", 0) or 0)) + pt for p in (sl.get("paragraphs") or []) if not p.get("is_title") and (pt := str(p.get("text") or "").strip())]
        figs, hashes, img_sz = [], [], [0, 0]
        for mi, img in enumerate(sl.get("images") or [], 1):
            if not (fp := ch_assets_dir / str(img.get("file") or "").strip()).is_file(): continue
            rf = _rel_to_workspace(fp, workspace)
            if img_sz == [0, 0]: img_sz = [int(img.get("width_px", 0) or 0), int(img.get("height_px", 0) or 0)]
            _record_fig(figs, hashes, ch_curated_rel, rf, f"sha256:{img.get('sha256', '')}", fp, f"{rf} ({rel_file} S{s_num} 原图{mi})", s_num, review_inputs, page_review_map)
        if (fb := fb_map.get(s_num)) and fb.exists():
            rfb = _rel_to_workspace(fb, workspace); ch_slides_rel.append(rfb)
            _record_fig(figs, hashes, ch_curated_rel, rfb, "sha1:" + hashlib.sha1(fb.read_bytes()).hexdigest()[:16], fb, f"{rfb} ({rel_file} S{s_num} 复杂页回退)", s_num, review_inputs, page_review_map)
        clues = sl.get("emphasis_clues") or {}
        pages_data.append({
            "page": s_num, "source_type": "pptx_native", "image": figs[0] if figs else "", "extracted_figures": figs,
            "figure_hashes": hashes, "has_visual_figure": bool(figs), "figure_kind": ("pptx_media" if sl.get("images") else "slide_fallback") if figs else "none",
            "theme": "light", "size": img_sz, "red_spans": dedup_phrases(list(clues.get("red") or [])),
            "bold_spans": dedup_phrases(list(clues.get("bold") or [])), "underline_spans": dedup_phrases(list(clues.get("underline") or [])),
            "speaker_notes": str(sl.get("speaker_notes") or "").strip(), "tables": list(sl.get("tables") or []),
            "needs_visual_fallback": bool(sl.get("needs_visual_fallback")), "fallback_reasons": list(sl.get("fallback_reasons") or []), "text": "\n".join(lines).strip(),
        })
    return pages_data


def _compute_chapter_fingerprint(items: Sequence[Dict[str, Any]], workspace: Path, args: argparse.Namespace, anim_specs: Any) -> str:
    files = [[it["file"], it.get("source_type", "pdf"), st.st_size if st else -1, st.st_mtime_ns if st else -1] for it in sorted(items, key=lambda x: str(x.get("file", ""))) for p in [Path(it.get("abs_path") or (workspace / it["file"]))] for st in [p.stat() if p.exists() else None]]
    payload = {"ver": 2, "assets_mode": args.assets_mode, "scale": float(args.scale), "shard_max_pdfs": int(args.shard_max_pdfs), "shard_max_pages": int(args.shard_max_pages), "review_grid": args.review_grid, "review_format": args.review_format, "prefer_pdf": bool(getattr(args, "prefer_pdf", False)), "com_fallback": bool(getattr(args, "com_fallback", False)), "anim_specs": anim_specs, "files": files}
    return hashlib.sha256(json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:24]

def _chapter_outputs_intact(raw_out: Path, workspace: Path) -> bool:
    try:
        return raw_out.is_file() and all((workspace / rel).is_file() for f in json.loads(raw_out.read_text(encoding="utf-8")).get("files", ()) for sl in f.get("slides", ()) for rel in (sl.get("extracted_figures") or ()))
    except Exception: return False

def _purge_stale_chapter_outputs(shards_dir: Path, review_dir: Path, ch_key: str) -> None:
    for d, pat in ((shards_dir, rf"^ch{re.escape(ch_key)}(?:[a-z]|_s\d+)?\.txt$"), (review_dir, rf"^ch{re.escape(ch_key)}(?:[a-z]|_s\d+)?_sheet_\d+\.(?:jpg|png)$")):
        if d.exists():
            rx = re.compile(pat, re.I)
            for p in d.iterdir():
                if p.is_file() and rx.match(p.name):
                    try: p.unlink()
                    except OSError: pass

def _load_json_or(path: Path, default: Dict[str, Any]) -> Dict[str, Any]:
    try: return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default
    except Exception: return default

def main() -> int:
    parser = argparse.ArgumentParser(description="Preprocess course PPTX/PPT/PDF slides into curated figures, speaker notes, vector crops & compact shards (course ppt v6.5).")
    for flag, kw in (
        ("--workspace", {"default": "."}), ("--meta-dir", {"default": ""}), ("--assets-dir", {"default": ""}),
        ("--pattern", {"default": "*.pdf"}), ("--recursive", {"action": "store_true", "default": True}),
        ("--no-recursive", {"action": "store_false", "dest": "recursive"}), ("--index-only", {"action": "store_true"}),
        ("--auto-convert-ppt", {"action": "store_true"}), ("--com-fallback", {"action": "store_true"}),
        ("--prefer-pdf", {"action": "store_true"}), ("--chapters", {"default": ""}),
        ("--scale", {"type": float, "default": 2.0}), ("--assets-mode", {"choices": ("curated", "all"), "default": "curated"}),
        ("--anim-config", {"default": ""}), ("--review-grid", {"choices": ("auto", "2x2", "3x3"), "default": "auto"}),
        ("--review-format", {"choices": ("jpg", "png"), "default": "jpg"}), ("--shard-max-pdfs", {"type": int, "default": 0}),
        ("--shard-max-pages", {"type": int, "default": 156}), ("--force", {"action": "store_true"}),
        ("--strip-legacy-dir", {"default": ""}), ("--strip-only", {"action": "store_true"}),
    ): parser.add_argument(flag, **kw)
    args = parser.parse_args()
    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    assets_dir = Path(args.assets_dir).resolve() if args.assets_dir else (workspace / "assets")
    chapter_filter = parse_chapter_filter(args.chapters)
    if args.strip_legacy_dir:
        ldir = Path(args.strip_legacy_dir); ldir = (ldir if ldir.is_absolute() else workspace / ldir).resolve()
        if not ldir.is_dir(): print(f"[ERROR] 未找到旧 JSON 目录：{ldir}"); return 1
        strip_legacy_base64_jsons(ldir, meta_dir / "legacy_stripped", chapter_filter=chapter_filter)
        if args.strip_only: return 0
    elif args.strip_only: print("[ERROR] --strip-only 需配合 --strip-legacy-dir 使用。"); return 1

    state = load_build_state(meta_dir)
    pdf_files, ppt_files = discover_source_files(workspace, args.pattern, args.recursive, excluded_rel_paths=set(state.get("compiled", {}).get("split_chapters") or []))
    want_com, use_native = bool(args.auto_convert_ppt or args.com_fallback), PPTX_AVAILABLE and (not args.prefer_pdf)
    pptx_files, legacy_ppts = [p for p in ppt_files if p.suffix.lower() == ".pptx"], [p for p in ppt_files if p.suffix.lower() == ".ppt"]
    records: List[Tuple[Path, str, str]] = [(pp, _rel_to_workspace(pp, workspace), "pptx_native") for pp in (pptx_files if use_native else ())]
    native_stems = {pp.with_suffix("").relative_to(workspace).as_posix().lower() for pp, _, _ in records}
    records.extend((p, _rel_to_workspace(p, workspace), "pdf") for p in pdf_files if p.with_suffix("").relative_to(workspace).as_posix().lower() not in native_stems)
    if want_com:
        covered = {p.with_suffix("").relative_to(workspace).as_posix().lower() for p, _, _ in records}
        if to_conv := [pp for pp in (legacy_ppts if use_native else ppt_files) if pp.with_suffix("").relative_to(workspace).as_posix().lower() not in covered]:
            conv_root = meta_dir / "converted_pdfs"
            conv_pdfs, fails = convert_ppts_to_pdf(to_conv, workspace, conv_root, force=args.force)
            for cp in conv_pdfs:
                try: lrel = cp.resolve().relative_to(conv_root.resolve()).as_posix()
                except ValueError: lrel = _rel_to_workspace(cp, workspace)
                records.append((cp, lrel, "pdf"))
            if fails and not records: print("[ERROR] 所有 .ppt/.pptx 自动转 PDF 均失败。"); return 2
    records.sort(key=lambda t: natural_sort_key(t[1]))
    if not records:
        print("[NOTICE] 未发现 PDF/可用 PPTX，请安装 python-pptx 或加传 --auto-convert-ppt。" if (legacy_ppts or (pptx_files and not use_native)) else f"[ERROR] 在 {workspace} 未找到任何可用的 PPTX/PPT/PDF 课件。")
        return 2 if (legacy_ppts or (pptx_files and not use_native)) else 1
    if any(t == "pdf" for _, _, t in records) and fitz is None: print("[ERROR] 当前环境缺少 PyMuPDF (fitz)，请先 pip install pymupdf。"); return 1
    engine = "python-pptx + PyMuPDF (fitz)" if (use_native and fitz is not None and any(t == "pptx_native" for _, _, t in records)) else ("PyMuPDF (fitz)" if fitz is not None else "python-pptx")
    print(f"[INFO] 课件解析引擎：{engine}｜配图提取模式：{args.assets_mode}")

    inv, grouped, tot_pages = [], {}, 0
    for idx, (sp, rel, stype) in enumerate(records, 1):
        ch, (pcnt, fline, st) = infer_chapter_num(rel, fallback=1 if len(records) == 1 else idx), (_scan_pptx_meta(sp) if stype == "pptx_native" else _scan_pdf_meta(sp))
        item = {"chapter_num": ch, "file": rel, "source_type": stype, "abs_path": str(sp.resolve()), "pages": pcnt, "first_line": fline, "status": st}
        inv.append(item); grouped.setdefault(ch, []).append(item); tot_pages += pcnt
    meta_dir.mkdir(parents=True, exist_ok=True)
    strip_abs = lambda it: {k: v for k, v in it.items() if k != "abs_path"}
    atomic_write_json(meta_dir / "inventory_summary.json", {"generated_at": now_iso(), "workspace": str(workspace), "engine": engine, "assets_mode": args.assets_mode, "total_pdfs": len(records), "total_pages": tot_pages, "chapters": {str(k): [strip_abs(it) for it in v] for k, v in sorted(grouped.items())}, "files": [strip_abs(it) for it in inv]}, indent=2)
    state.setdefault("prep", {}).update({"inventory": str(meta_dir / "inventory_summary.json"), "total_pdfs": len(records), "total_pages": tot_pages, "assets_mode": args.assets_mode})
    save_build_state(meta_dir, state)
    print(f"=== 课件目录扫描完成：共 {len(records)} 份课件，合计 {tot_pages} 页，归为 {len(grouped)} 章 ===")
    for ch, items in sorted(grouped.items()): print(f"  第 {ch:02d} 章: {len(items)} 份课件, {sum(x['pages'] for x in items)} 页 -> {[x['file'] for x in items]}")
    if args.index_only: return 0

    anim_cfg = {}
    if args.anim_config:
        ap = Path(args.anim_config); ap = (workspace / ap) if (not ap.exists() and not ap.is_absolute() and (workspace / ap).exists()) else ap
        anim_cfg = _load_json_or(ap, {}) if ap.exists() else {}
    manifest_path, shards_dir, raw_dir, review_dir = meta_dir / "extracted_assets_manifest.json", meta_dir / "shards", meta_dir / "raw_slides", meta_dir / "review_sheets"
    for d in (raw_dir, review_dir, shards_dir): d.mkdir(parents=True, exist_ok=True)
    manifest, shards_manifest_path = _load_json_or(manifest_path, {"chapters": {}}), shards_dir / "manifest.json"
    shards_manifest = _load_json_or(shards_manifest_path, {"chapters": {}})
    manifest.setdefault("chapters", {}); shards_manifest.setdefault("chapters", {})

    for ch_num, items in sorted(grouped.items()):
        if chapter_filter is not None and ch_num not in chapter_filter: continue
        ch_key, ch_anim = f"{ch_num:02d}", anim_cfg.get(f"{ch_num:02d}", anim_cfg.get(str(ch_num), []))
        fp, raw_out = _compute_chapter_fingerprint(items, workspace, args, ch_anim), raw_dir / f"ch{ch_key}.json"
        if not args.force and state.get("prep", {}).get("chapters", {}).get(str(ch_num), {}).get("fingerprint") == fp and str(ch_num) in shards_manifest["chapters"] and _chapter_outputs_intact(raw_out, workspace):
            print(f"[SKIP] 第 {ch_num:02d} 章已预处理且输入/参数未变更。"); continue
        _purge_stale_chapter_outputs(shards_dir, review_dir, ch_key)
        ch_assets_dir = assets_dir / f"ch{ch_key}"; ch_assets_dir.mkdir(parents=True, exist_ok=True)
        ch_slides, ch_curated, ch_strips, rev_all, strip_revs, raw_docs, cand_vis = [], [], [], [], [], [], []
        doc_rev, doc_pg_rev, pg_lookup, file_lookup, used_slugs, ch_pages = {}, {}, {}, {}, set(), 0
        for it in items:
            p_abs, rel, stype = Path(it["abs_path"]), it["file"], str(it.get("source_type") or "pdf")
            file_lookup[rel] = file_lookup[rel.replace("\\", "/")] = file_lookup[p_abs.name] = p_abs
            slug, d_rev, p_rev = make_unique_slug(p_abs.stem, rel, used_slugs), [], {}
            pdata = _extract_pptx_native(p_abs, rel, slug, ch_assets_dir, workspace, meta_dir, args.scale, want_com, args.force, ch_slides, ch_curated, d_rev, p_rev) if stype == "pptx_native" else _extract_pdf_with_fitz(p_abs, rel, slug, ch_assets_dir, workspace, args.scale, args.assets_mode, ch_slides, ch_curated, pg_lookup, d_rev, p_rev)
            doc_rev[rel], doc_pg_rev[rel] = d_rev, p_rev; rev_all.extend(d_rev); ch_pages += len(pdata)
            cand_vis.extend(p["page"] for p in pdata if p.get("has_visual_figure"))
            raw_docs.append({"file": rel, "source_type": stype, "pages": len(pdata), "slides": pdata})

        anim_dir = meta_dir / "_anim_frames" / f"ch{ch_key}"
        for idx_s, spec in enumerate(ch_anim, 1):
            if not isinstance(spec, dict): continue
            sn = str(spec.get("file") or "").replace("\\", "/").strip()
            src_pdf = file_lookup.get(sn) or file_lookup.get(Path(sn).name) or ((workspace / sn) if sn and (workspace / sn).exists() else None)
            picked, lbls = [], []
            for pno in (int(pr) for pr in (spec.get("pages") or [])):
                found = pg_lookup.get((sn, pno)) or pg_lookup.get((Path(sn).name, pno))
                if (not found or not found.exists()) and src_pdf and src_pdf.exists():
                    if found := _render_single_page_on_demand(src_pdf, pno, anim_dir / f"{make_safe_slug(src_pdf.stem)}_p{pno:03d}.png", scale=args.scale):
                        pg_lookup[(sn, pno)] = pg_lookup[(src_pdf.name, pno)] = found
                if found and found.exists(): picked.append(found); lbls.append(f"{Path(sn).stem} P{pno}")
            if len(picked) >= 2:
                sp = ch_assets_dir / str(spec.get("name") or f"ch{ch_key}_strip_{idx_s:02d}.png")
                make_strip(picked, sp, labels=lbls); rel_st = _rel_to_workspace(sp, workspace)
                ch_strips.append(rel_st); st_item = (sp, f"{rel_st} [ANIM STRIP]"); rev_all.append(st_item); strip_revs.append(st_item)

        shards, all_sheets, shard_entries = split_chapter_into_shards(raw_docs, max_pdfs=args.shard_max_pdfs, max_pages=args.shard_max_pages), [], []
        ch_outline = extract_chapter_outline_hints(raw_docs) if len(shards) > 1 else []
        for si, sdocs in enumerate(shards):
            sid, (stxt, afold) = _format_shard_id(ch_key, si, len(shards)), build_compact_shard_text(sdocs, workspace, shard_idx=si, shard_total=len(shards), chapter_outline=ch_outline)
            spath = shards_dir / f"{sid}.txt"; spath.write_text(stxt, encoding="utf-8")
            srevs: List[Tuple[Path, str]] = []
            for d in sdocs:
                pr = d.get("page_range")
                if isinstance(pr, list) and len(pr) == 2:
                    for pk in range(int(pr[0]), int(pr[1]) + 1): srevs.extend(doc_pg_rev.get(d["file"], {}).get(pk, []))
                else: srevs.extend(doc_rev.get(d["file"], []))
            if si == len(shards) - 1: srevs.extend(strip_revs)
            sheets = make_review_sheets(srevs, review_dir, prefix=sid, grid=args.review_grid, img_format=args.review_format); all_sheets.extend(sheets)
            fb = [s.get("page") for d in sdocs for s in d.get("slides", []) if s.get("needs_visual_fallback")]
            entry: Dict[str, Any] = {"shard_id": sid, "chapter_num": ch_num, "files": [d["file"] for d in sdocs], "source_types": sorted({str(d.get("source_type") or "pdf") for d in sdocs}), "pages": sum(int(d.get("pages", 0)) for d in sdocs), "figure_count": sum(len(s.get("extracted_figures") or []) for d in sdocs for s in d.get("slides", [])), "slides_with_notes": sum(1 for d in sdocs for s in d.get("slides", []) if str(s.get("speaker_notes") or "").strip()), "text_file": _rel_to_workspace(spath, workspace), "review_sheets": [_rel_to_workspace(s, workspace) for s in sheets], "anim_folded_pages": afold, "text_lines": len(stxt.splitlines()), "text_bytes": spath.stat().st_size}
            if fb: entry["fallback_slides"] = fb
            if len(sdocs) == 1 and sdocs[0].get("page_range"): entry["page_range"] = sdocs[0]["page_range"]
            shard_entries.append(entry)

        shards_manifest["chapters"][str(ch_num)] = {"chapter_num": ch_num, "total_pages": ch_pages, "shard_count": len(shard_entries), "shards": shard_entries}
        atomic_write_json(raw_out, {"chapter_num": ch_num, "generated_at": now_iso(), "assets_mode": args.assets_mode, "total_pages": ch_pages, "candidate_visual_pages": sorted(set(cand_vis)), "files": raw_docs}, indent=None, separators=(",", ":"))
        manifest["chapters"][str(ch_num)] = {"assets_mode": args.assets_mode, "total_pages": ch_pages, "shards": len(shard_entries), "candidate_visual_pages": sorted(set(cand_vis)), "curated_figures": ch_curated, "slides": ch_slides, "strips": ch_strips, "review_sheets": [_rel_to_workspace(s, workspace) for s in all_sheets], "raw_json": _rel_to_workspace(raw_out, workspace)}
        state.setdefault("prep", {}).setdefault("chapters", {})[str(ch_num)] = {"assets_mode": args.assets_mode, "fingerprint": fp, "total_pages": ch_pages, "shards": len(shard_entries), "curated_figures": len(ch_curated), "slides": len(ch_slides), "strips": len(ch_strips), "review_sheets": len(all_sheets), "raw_json": _rel_to_workspace(raw_out, workspace), "updated_at": now_iso()}
        print(f"[DONE] 第 {ch_num:02d} 章（共 {ch_pages} 页）: {len(shard_entries)} 分片 ({sum(s['text_bytes'] for s in shard_entries) / 1024:.1f} KB), 精选配图 {len(ch_curated)} 张, 审阅拼图 {len(all_sheets)} 张")

    shards_manifest.update({"generated_at": now_iso(), "shard_max_pdfs": args.shard_max_pdfs, "shard_max_pages": args.shard_max_pages, "review_grid": args.review_grid, "review_format": args.review_format})
    atomic_write_json(shards_manifest_path, shards_manifest, indent=2)
    manifest.update({"generated_at": now_iso(), "assets_mode": args.assets_mode, "shards_manifest": _rel_to_workspace(shards_manifest_path, workspace)})
    atomic_write_json(manifest_path, manifest, indent=2)
    state.setdefault("prep", {})["shards_manifest"] = _rel_to_workspace(shards_manifest_path, workspace)
    save_build_state(meta_dir, state)
    print(f"[OK] 资源清单已更新: {manifest_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
