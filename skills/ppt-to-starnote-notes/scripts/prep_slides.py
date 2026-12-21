#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF-first slide preprocessor for ppt-to-starnote-notes (v4.5).

Key v4.5 upgrades:
- Proper `page.rotation_matrix` transform on rotated pages (/Rotate 90/180/270) and
  exact reflection CTM handling (TRANSPOSE/TRANSVERSE).
- Constrains `repeated_xrefs` (>=3 pages) by size/edge-band/consistent-bbox so
  animated central diagrams survive.
- Supports on-demand page rendering for `--anim-config` in default `--assets-mode curated`
  with workspace-relative path resolution.
- Fixes `span_is_underlined` for 1.0-1.25x line-spaced paragraphs and `"re"` filled rects.
- Fixes animation folding (`build_compact_shard_text`): hashes figure content/xref,
  strips slide-number noise, preserves section dividers and emphasis cues.
- Fixes `infer_chapter_num` (word boundary, Chinese numerals, `00_导论.pdf`), slug collision
  disambiguation, Pass-2 whitespace normalization, height-scaled title threshold, input+flag
  cache fingerprinting + stale shard purge, intra-PDF page-range sharding, and `--auto-convert-ppt`.
"""

from __future__ import annotations

import argparse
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

from _core.imaging import (  # noqa: E402,F401
    cap_image_width,
    find_cjk_font_path,
    image_color_complexity,
    make_contact_sheets,
    make_strip,
    trim_near_white,
)
from _core.ppt_convert import convert_ppts_to_pdf  # noqa: E402
from _core.pptx_native import PPTX_AVAILABLE, Presentation as _PptxPresentation, extract_pptx  # noqa: E402
from _core.state_io import (  # noqa: E402,F401
    atomic_write_json,
    load_build_state,
    natural_sort_key,
    now_iso,
    rel_to_workspace,
    save_build_state,
    setup_win32_utf8_stdio,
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

_QT_AVAILABLE = False
try:
    from PySide6.QtCore import QSize
    from PySide6.QtGui import QFontDatabase, QImage
    from PySide6.QtPdf import QPdfDocument
    from PySide6.QtWidgets import QApplication

    _QT_AVAILABLE = True
except Exception:  # pragma: no cover
    QSize = QFontDatabase = QImage = QPdfDocument = QApplication = Any  # type: ignore

setup_win32_utf8_stdio()

EXCLUDED_PDF_KEYWORDS = ("复习笔记", "复习全书", "速查小册子", "待确认与遗漏清单", "索引", "study_guide")
# NOTE: Do NOT exclude user `chapters/` directory! Compiled split outputs are excluded via build_state.
EXCLUDED_DIR_NAMES = {".tmp", ".git", "chapters_data", "assets", "figures", "scripts", "outputs", "__pycache__", "复习手册"}

_rel_to_workspace = rel_to_workspace


def init_qt_app() -> Any:
    if not _QT_AVAILABLE:
        raise RuntimeError("当前 Python 环境缺少 PyMuPDF 与 PySide6，无法解析 PDF。")
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    for fp in (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\consola.ttf",
    ):
        if os.path.exists(fp):
            QFontDatabase.addApplicationFont(fp)
    cjk_fp = find_cjk_font_path(prefer_bold=False)
    if cjk_fp is not None:
        QFontDatabase.addApplicationFont(str(cjk_fp))
    return app


_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _parse_cn_or_int(token: str) -> Optional[int]:
    s = str(token or "").strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if s in _CN_DIGITS:
        return _CN_DIGITS[s]
    # Handle 10..99 in Chinese numerals: 十, 十一, 二十, 二十三
    if "十" in s:
        parts = s.split("十", 1)
        tens = 1 if not parts[0] else _CN_DIGITS.get(parts[0])
        if tens is None:
            return None
        ones = 0 if not parts[1] else _CN_DIGITS.get(parts[1])
        if ones is None:
            return None
        return tens * 10 + ones
    return None


def infer_chapter_num(rel_path: str, fallback: int = 1) -> int:
    """
    Infer chapter number cleanly from path or filename:
    - Handles Chinese numerals (`第一章`, `第十二章`, `第零章`)
    - Uses leading word boundary so `switch_03.pdf` / `4-2_switch_03.pdf` is not misclassified as `ch_03`
    - Preserves chapter `0` for explicit `00_导论.pdf` / `第0章` / `ch00`
    """
    norm = rel_path.replace("\\", "/")

    # 1. Explicit Chinese chapter heading: 第X章 (Arabic or Chinese numerals)
    m_cn = re.search(r"第\s*([0-9零〇一二两三四五六七八九十]{1,3})\s*章", norm)
    if m_cn:
        val = _parse_cn_or_int(m_cn.group(1))
        if val is not None and 0 <= val <= 99:
            return val

    # 2. Explicit keyword prefix with strict leading boundary (prevents `switch_03` matching `ch_03`)
    m_kw = re.search(
        r"(?<![A-Za-z0-9])(?:ch|chap|chapter|unit|lec|lecture|module|part)[_\-\s]*0*(\d{1,2})\b",
        norm,
        re.IGNORECASE,
    )
    if m_kw:
        num = int(m_kw.group(1))
        if 0 <= num <= 99:
            return num

    # 3. Leading numeric path segment or filename prefix: `00_导论.pdf`, `4-2_switch_03.pdf`, `04.1_xxx.pdf`
    m_lead = re.search(r"(?:^|/)0*(\d{1,2})(?:\.\d+)?[_\-\s\.]", norm)
    if m_lead:
        num = int(m_lead.group(1))
        if 0 <= num <= 99:
            return num

    # 4. Short prefix letter(s) + digits at start of filename: `L4-2.pdf`, `C03_intro.pdf`
    stem = Path(norm).stem
    m_short = re.match(r"^[A-Za-z]{1,2}0*(\d{1,2})(?:[_\-\s\.]|$)", stem)
    if m_short:
        num = int(m_short.group(1))
        if 0 <= num <= 99:
            return num

    # 5. Pure digits filename: `03.pdf`
    if re.fullmatch(r"0*(\d{1,2})", stem):
        num = int(stem)
        if 0 <= num <= 99:
            return num

    # 6. Fallback: first digit group in stem (only if >=1, or keep fallback)
    digits = re.findall(r"\d+", stem)
    if digits:
        val = int(digits[0])
        if 1 <= val <= 99:
            return val
    return fallback


def make_safe_slug(stem: str) -> str:
    slug = re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", stem).strip("_")
    return slug[:60] if slug else "slide"


def make_unique_slug(stem: str, rel_file: str, used_slugs: Set[str]) -> str:
    """Create a collision-free slug per chapter (disambiguating duplicate/60-char-truncated names)."""
    base = make_safe_slug(stem)
    if base not in used_slugs:
        used_slugs.add(base)
        return base
    h = hashlib.md5(rel_file.encode("utf-8")).hexdigest()[:6]
    cand = f"{base[:53]}_{h}"
    n = 2
    while cand in used_slugs:
        cand = f"{base[:50]}_{h}_{n}"
        n += 1
    used_slugs.add(cand)
    return cand


def parse_chapter_filter(spec: Optional[str]) -> Optional[Set[int]]:
    if not spec:
        return None
    out: Set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a.strip()), int(b.strip()) + 1))
        else:
            out.add(int(part))
    return out


_RE_BASE64_DATA_URI = re.compile(
    r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=]+(?:[\r\n]+[A-Za-z0-9+/=]+)*"
)


def strip_legacy_base64_jsons(
    legacy_dir: Path,
    out_dir: Path,
    chapter_filter: Optional[Set[int]] = None,
) -> int:
    """Strip inline Base64 image URIs from legacy ch*.json files into out_dir."""
    out_dir.mkdir(parents=True, exist_ok=True)
    count = 0
    before_bytes = 0
    after_bytes = 0
    for src in sorted(legacy_dir.glob("ch*.json")):
        if chapter_filter is not None:
            m = re.search(r"(\d+)", src.stem)
            if not m or int(m.group(1)) not in chapter_filter:
                continue
        raw = src.read_text(encoding="utf-8")
        before_bytes += src.stat().st_size
        stripped = _RE_BASE64_DATA_URI.sub("<BASE64_OMITTED>", raw)
        dst = out_dir / src.name
        dst.write_text(stripped, encoding="utf-8")
        after_bytes += dst.stat().st_size
        count += 1
    before_mb = before_bytes / (1024 * 1024)
    after_mb = after_bytes / (1024 * 1024)
    print(f"[STRIP] {count} files -> {out_dir} ({before_mb:.2f} MB -> {after_mb:.2f} MB)")
    return count


def discover_source_files(
    workspace: Path,
    pattern: str,
    recursive: bool,
    excluded_rel_paths: Optional[Set[str]] = None,
) -> Tuple[List[Path], List[Path]]:
    """Return (pdf_files, ppt_files) excluding generated notes and build dirs (preserving user `chapters/`)."""
    pdf_files: List[Path] = []
    ppt_files: List[Path] = []
    excl_rel = {p.replace("\\", "/") for p in (excluded_rel_paths or set())}

    iterator = workspace.rglob("*") if recursive else workspace.glob("*")
    for p in iterator:
        if not p.is_file():
            continue
        rel = p.relative_to(workspace)
        rel_posix = rel.as_posix()
        if rel_posix in excl_rel:
            continue
        rel_parts = rel.parts
        if any(
            part in EXCLUDED_DIR_NAMES or part.startswith(".") or part.endswith("_网页版资源")
            for part in rel_parts[:-1]
        ):
            continue
        ext = p.suffix.lower()
        if ext == ".pdf":
            if any(kw in p.name for kw in EXCLUDED_PDF_KEYWORDS):
                continue
            if p.match(pattern) or pattern == "*.pdf":
                pdf_files.append(p)
        elif ext in {".ppt", ".pptx"}:
            ppt_files.append(p)

    pdf_files.sort(key=lambda p: natural_sort_key(str(p.relative_to(workspace))))
    ppt_files.sort(key=lambda p: natural_sort_key(str(p.relative_to(workspace))))
    return pdf_files, ppt_files


# ---------------- Emphasis & Figure Heuristics (PyMuPDF) ----------------

def is_red_rgb(r: int, g: int, b: int) -> bool:
    return (r >= 150 and (r - g) >= 50 and (r - b) >= 50) or (r >= 185 and g <= 135 and b <= 85)


def rgb_int_to_tuple(color_int: int) -> Tuple[int, int, int]:
    return ((color_int >> 16) & 255, (color_int >> 8) & 255, color_int & 255)


def _save_fast_png_and_sha1(im: Image.Image, out_path: Path) -> str:
    """Save lossless PNG with fast zlib level=1 (intermediate asset) and return 'sha1:<16hex>' without re-reading disk."""
    buf = io.BytesIO()
    im.save(buf, format="PNG", compress_level=1)
    raw = buf.getvalue()
    out_path.write_bytes(raw)
    return "sha1:" + hashlib.sha1(raw).hexdigest()[:16]


def _text_blocks_from_dict(text_dict: Dict[str, Any]) -> List[Tuple[float, float, float, float, str, int, int]]:
    """Derive PyMuPDF 'blocks'-shaped tuples directly from a cached get_text('dict') payload."""
    out: List[Tuple[float, float, float, float, str, int, int]] = []
    for idx, blk in enumerate(text_dict.get("blocks", []) or []):
        if blk.get("type") != 0:
            continue
        bb = blk.get("bbox", (0, 0, 0, 0))
        if len(bb) != 4:
            continue
        lines_txt: List[str] = []
        for ln in blk.get("lines", []) or []:
            lines_txt.append("".join(sp.get("text", "") for sp in ln.get("spans", []) or []))
        out.append((float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3]), "\n".join(lines_txt), idx, 0))
    return out


def collect_underline_segments(
    page: Any,
    drawings: Optional[Sequence[Dict[str, Any]]] = None,
) -> List[Tuple[float, float, float]]:
    """
    Return list of (x0, x1, y) for horizontal underline strokes and thin filled `"re"` rects,
    including those nested inside compound drawings, excluding header/footer/full-width dividers.
    """
    segs: List[Tuple[float, float, float]] = []
    pw = max(1.0, float(page.rect.width))
    ph = max(1.0, float(page.rect.height))
    if drawings is None:
        try:
            drawings = page.get_drawings()
        except Exception:
            return segs

    def _maybe_add_rect(r: Any) -> None:
        if r is None:
            return
        w = float(r.width)
        h = float(r.height)
        ly = (float(r.y0) + float(r.y1)) / 2.0
        if 8.0 <= w <= pw * 0.82 and h <= 3.5 and (ph * 0.14 <= ly <= ph * 0.92):
            segs.append((float(r.x0), float(r.x1), ly))

    for d in drawings:
        _maybe_add_rect(d.get("rect"))
        for item in d.get("items", []):
            if not item:
                continue
            op = item[0]
            if op == "l" and len(item) >= 3:
                p1, p2 = item[1], item[2]
                w = abs(float(p2.x) - float(p1.x))
                ly = (float(p1.y) + float(p2.y)) / 2.0
                if abs(float(p1.y) - float(p2.y)) <= 2.0 and 8.0 <= w <= pw * 0.82 and (ph * 0.14 <= ly <= ph * 0.92):
                    segs.append((min(float(p1.x), float(p2.x)), max(float(p1.x), float(p2.x)), ly))
            elif op == "re" and len(item) >= 2:
                _maybe_add_rect(item[1])
    return segs


def span_is_underlined(
    bbox: Tuple[float, float, float, float],
    segs: List[Tuple[float, float, float]],
    page_spans: Optional[List[Tuple[float, float, float, float]]] = None,
) -> bool:
    """
    Detect whether a text span is underlined while avoiding false suppression in
    tightly line-spaced (1.0x-1.25x) paragraphs and still filtering table borders / fraction bars.
    """
    sx0, sy0, sx1, sy1 = bbox
    sw = max(1.0, sx1 - sx0)
    sh = max(1.0, sy1 - sy0)
    s_cx = 0.5 * (sx0 + sx1)

    for lx0, lx1, ly in segs:
        if not ((sy1 - 3.5) <= ly <= (sy1 + 5.0)):
            continue
        overlap = min(sx1, lx1) - max(sx0, lx0)
        if not (overlap >= 0.45 * sw or overlap >= 10.0):
            continue

        seg_w = max(1.0, lx1 - lx0)
        l_cx = 0.5 * (lx0 + lx1)
        gap_above = ly - sy1
        hugs_baseline = gap_above <= max(2.4, sh * 0.20)
        is_wide_divider = seg_w > max(sw * 1.65, sw + 60.0) and seg_w > 120.0

        if page_spans:
            is_bar_or_border = False
            for ob in page_spans:
                if ob == bbox:
                    continue
                ox0, oy0, ox1, oy1 = ob
                # Only spans strictly below `ly` (not same-line spans)
                if oy0 < ly - 1.5 or oy0 > ly + 14.0:
                    continue
                ow = max(1.0, ox1 - ox0)
                ov = min(lx1, ox1) - max(lx0, ox0)
                if ov < 0.40 * min(seg_w, ow):
                    continue
                gap_below = oy0 - ly

                if is_wide_divider:
                    is_bar_or_border = True
                    break

                if hugs_baseline:
                    # In 1.0-1.25x paragraphs, the next line naturally sits 1-6pt below `ly`.
                    # Only treat as fraction bar when both numerator & denominator are short & centered on the bar.
                    o_cx = 0.5 * (ox0 + ox1)
                    if (
                        sw < 70.0
                        and ow < 70.0
                        and seg_w < 100.0
                        and gap_above >= 1.2
                        and gap_below >= 0.5
                        and abs(s_cx - l_cx) <= 8.0
                        and abs(o_cx - l_cx) <= 8.0
                    ):
                        is_bar_or_border = True
                        break
                else:
                    # Line floats significantly below the span (>2.4pt): if another span sits right below, it's a border/bar
                    if gap_below <= 10.0 and gap_above >= gap_below * 0.75:
                        is_bar_or_border = True
                        break

            if is_bar_or_border:
                continue
        return True
    return False


def dedup_phrases(items: List[str], ignore_set: Optional[Set[str]] = None, max_items: int = 36) -> List[str]:
    seen: Set[str] = set()
    out: List[str] = []
    ign = ignore_set or set()
    for raw in items:
        s = re.sub(r"\s+", " ", raw).strip()
        if len(s) < 2 or s in seen or s in ign:
            continue
        if re.fullmatch(r"[\d\.\-/%]+", s):
            continue
        seen.add(s)
        out.append(s)
        if len(out) >= max_items:
            break
    return out


def _apply_pdf_image_transform(
    im: Image.Image,
    transform: Any,
    page_rotation: int = 0,
) -> Image.Image:
    """Apply exact PDF image CTM orientation/reflection (including TRANSPOSE/TRANSVERSE) and page rotation."""
    if isinstance(transform, (tuple, list)) and len(transform) == 6:
        a, b, c, d, _e, _f = (float(v) for v in transform)
        if abs(b) > abs(a) and abs(c) > abs(d):
            if b > 0 and c < 0:
                im = im.transpose(Image.Transpose.ROTATE_270)
            elif b < 0 and c > 0:
                im = im.transpose(Image.Transpose.ROTATE_90)
            elif b > 0 and c > 0:
                im = im.transpose(Image.Transpose.TRANSPOSE)
            else:  # b < 0 and c < 0
                im = im.transpose(Image.Transpose.TRANSVERSE)
        else:
            if a < 0 and d < 0:
                im = im.transpose(Image.Transpose.ROTATE_180)
            else:
                if a < 0:
                    im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
                if d < 0:
                    im = im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
    rot = int(page_rotation or 0) % 360
    if rot == 90:
        im = im.transpose(Image.Transpose.ROTATE_270)
    elif rot == 180:
        im = im.transpose(Image.Transpose.ROTATE_180)
    elif rot == 270:
        im = im.transpose(Image.Transpose.ROTATE_90)
    return im


def _display_bbox_for_page(page: Any, raw_bbox: Any) -> Any:
    """Transform an unrotated MediaBox image bbox into display coordinates via page.rotation_matrix."""
    rect = fitz.Rect(raw_bbox)
    rot = int(getattr(page, "rotation", 0) or 0) % 360
    if rot != 0:
        try:
            rect = rect * page.rotation_matrix
        except (AttributeError, TypeError, ValueError):
            pass
    return rect


def _detect_repeated_template_xrefs(
    doc: Any,
    img_infos_out: Optional[List[List[Dict[str, Any]]]] = None,
) -> Set[int]:
    """
    Identify template/header/footer/logo/background image xrefs appearing on >=3 pages.
    Constrains by consistent bbox + (small logo/icon OR full background OR edge-band)
    so animated central diagrams reused across >=3 build slides survive!
    """
    placements: Dict[int, Dict[int, Tuple[float, float, float, float]]] = {}
    for p_idx in range(len(doc)):
        pg = doc[p_idx]
        pw = max(1.0, float(pg.rect.width))
        ph = max(1.0, float(pg.rect.height))
        try:
            infos = pg.get_image_info(xrefs=True)
        except Exception:
            infos = []
        if img_infos_out is not None:
            img_infos_out.append(infos)
        for info in infos:
            xref = int(info.get("xref", 0) or 0)
            if xref <= 0:
                continue
            rect = _display_bbox_for_page(pg, info.get("bbox", (0, 0, 0, 0))) & pg.rect
            if rect.is_empty:
                continue
            norm_box = (
                float(rect.x0) / pw,
                float(rect.y0) / ph,
                float(rect.x1) / pw,
                float(rect.y1) / ph,
            )
            placements.setdefault(xref, {})[p_idx + 1] = norm_box

    repeated: Set[int] = set()
    for xref, page_boxes in placements.items():
        if len(page_boxes) < 3:
            continue
        boxes = list(page_boxes.values())
        xs0 = [b[0] for b in boxes]
        ys0 = [b[1] for b in boxes]
        xs1 = [b[2] for b in boxes]
        ys1 = [b[3] for b in boxes]
        max_spread = max(
            max(xs0) - min(xs0),
            max(ys0) - min(ys0),
            max(xs1) - min(xs1),
            max(ys1) - min(ys1),
        )
        if max_spread > 0.04:
            # Moving / resized image across pages -> not a static template watermark
            continue
        areas = [max(0.0, (b[2] - b[0]) * (b[3] - b[1])) for b in boxes]
        med_area = statistics.median(areas)
        edge_hits = sum(
            1
            for b in boxes
            if (b[3] <= 0.18 or b[1] >= 0.84 or b[2] <= 0.15 or b[0] >= 0.85)
        )
        edge_ratio = edge_hits / len(boxes)
        if med_area < 0.06 or med_area >= 0.85 or edge_ratio >= 0.70:
            repeated.add(xref)
    return repeated


def is_meaningful_embedded_image(
    doc: Any,
    page: Any,
    info: Dict[str, Any],
    repeated_xrefs: Set[int],
) -> Optional[Image.Image]:
    """Return trimmed RGB PIL image if this embedded PDF image is a meaningful chart/diagram."""
    xref = int(info.get("xref", 0) or 0)
    if xref <= 0 or xref in repeated_xrefs:
        return None
    raw_bbox = info.get("bbox", (0, 0, 0, 0))
    disp_rect = _display_bbox_for_page(page, raw_bbox)
    clip_rect = disp_rect & page.rect
    if clip_rect.is_empty:
        return None
    bw = max(0.0, float(clip_rect.width))
    bh = max(0.0, float(clip_rect.height))
    pw = max(1.0, float(page.rect.width))
    ph = max(1.0, float(page.rect.height))
    area_ratio = (bw * bh) / (pw * ph)
    if bw < 90 or bh < 70 or area_ratio < 0.025 or area_ratio >= 0.94:
        return None
    # Skip flat decorative background images heavily covered by slide body text
    try:
        ov_txt = page.get_text("text", clip=clip_rect) or ""
        if len("".join(ov_txt.split())) > 30:
            return None
    except (AttributeError, RuntimeError, TypeError, ValueError):
        pass
    im: Optional[Image.Image] = None
    try:
        if clip_rect.width < 20 or clip_rect.height < 20:
            return None
        render_scale = max(2.0, min(3.5, 1300.0 / max(clip_rect.width, 1.0)))
        pix = page.get_pixmap(
            clip=clip_rect,
            matrix=fitz.Matrix(render_scale, render_scale),
            alpha=False,
        )
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    except Exception:
        try:
            base = doc.extract_image(xref)
            if not base or not base.get("image"):
                return None
            with Image.open(io.BytesIO(base["image"])) as raw_im:
                if raw_im.mode in ("RGBA", "LA", "P"):
                    rgba = raw_im.convert("RGBA")
                    bg = Image.new("RGB", rgba.size, (255, 255, 255))
                    bg.paste(rgba, mask=rgba.split()[3])
                    im = bg
                else:
                    im = raw_im.convert("RGB")
            im = _apply_pdf_image_transform(
                im,
                info.get("transform"),
                getattr(page, "rotation", 0),
            )
        except Exception:
            return None
    if im is None:
        return None
    light, quant = image_color_complexity(im)
    if quant < 8 or light >= 0.94:
        return None
    return cap_image_width(trim_near_white(im), max_width_px=1500)


def looks_like_vector_diagram_page(
    page: Any,
    text_char_count: int,
    drawings: Optional[Sequence[Dict[str, Any]]] = None,
) -> bool:
    """Heuristic for pages containing genuine vector charts/diagrams (avoiding plain UI text-card slides)."""
    if drawings is None:
        try:
            drawings = page.get_drawings()
        except Exception:
            return False
    if len(drawings) < 28:
        return False
    pw = max(1.0, float(page.rect.width))
    ph = max(1.0, float(page.rect.height))
    page_area = pw * ph
    interior_shapes = 0
    diagonal_or_curve = 0
    xs: List[float] = []
    ys: List[float] = []
    for d in drawings:
        rect = d.get("rect")
        if rect is None:
            continue
        if rect.y1 < ph * 0.10 or rect.y0 > ph * 0.94:
            continue
        w, h = rect.width, rect.height
        if w < 4 and h < 4:
            continue
        if (w * h) / page_area > 0.85:
            continue
        interior_shapes += 1
        xs.extend([rect.x0, rect.x1])
        ys.extend([rect.y0, rect.y1])
        for it in d.get("items", []):
            if not it:
                continue
            if it[0] == "c":
                if w > 28 and h > 28 and (w * h) / page_area < 0.25:
                    diagonal_or_curve += 1
            elif it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p2.x - p1.x) > 8 and abs(p2.y - p1.y) > 8:
                    diagonal_or_curve += 1
    if interior_shapes < 28 or not xs or not ys:
        return False
    span_w = (max(xs) - min(xs)) / pw
    span_h = (max(ys) - min(ys)) / ph
    if span_w < 0.30 or span_h < 0.25:
        return False
    return (diagonal_or_curve >= 12 and text_char_count < 220) or (interior_shapes >= 60 and text_char_count < 110)


def _rects_close(a: Any, b: Any, margin: float) -> bool:
    return not (
        a.x1 + margin < b.x0
        or b.x1 + margin < a.x0
        or a.y1 + margin < b.y0
        or b.y1 + margin < a.y0
    )


def _rect_area(r: Any) -> float:
    return max(0.0, float(r.width)) * max(0.0, float(r.height))


def _rect_overlap_ratio(a: Any, b: Any) -> float:
    inter = a & b
    if inter.is_empty:
        return 0.0
    denom = min(_rect_area(a), _rect_area(b))
    return (_rect_area(inter) / denom) if denom > 0 else 0.0


def _identify_prose_text_rects(
    page: Any,
    text_blocks: Optional[Sequence[Any]] = None,
) -> List[Any]:
    """Identify body-text prose columns in visual (rotation-aware) coords to exclude from vector clusters."""
    pw = max(1.0, float(page.rect.width))
    prose: List[Any] = []
    blocks = text_blocks if text_blocks is not None else (page.get_text("blocks") or [])
    for blk in blocks:
        if len(blk) < 7 or blk[6] != 0:
            continue
        r = _display_bbox_for_page(page, (blk[0], blk[1], blk[2], blk[3])) & page.rect
        if r.is_empty:
            continue
        txt = str(blk[4] or "").strip()
        lines = [ln for ln in txt.splitlines() if ln.strip()]
        if (len(lines) >= 3 and len(txt) >= 50) or (len(txt) >= 80 and r.width > pw * 0.42):
            prose.append(r)
    return prose


def cluster_vector_diagrams(
    page: Any,
    merge_margin: float = 16.0,
    min_primitives: int = 3,
    min_width: float = 80.0,
    min_height: float = 50.0,
    padding: float = 8.0,
    drawings: Optional[Sequence[Dict[str, Any]]] = None,
    text_blocks: Optional[Sequence[Any]] = None,
) -> List[Any]:
    """Cluster PyMuPDF vector drawings into tight rotation-aware diagram bboxes excluding headers & prose."""
    if fitz is None:
        return []
    page_rect = page.rect
    pw, ph = max(1.0, float(page_rect.width)), max(1.0, float(page_rect.height))
    page_area = pw * ph
    header_y = ph * 0.11
    footer_y = ph * 0.92

    blocks = text_blocks if text_blocks is not None else (page.get_text("blocks") or [])
    prose_rects = _identify_prose_text_rects(page, text_blocks=blocks)
    if drawings is None:
        try:
            drawings = page.get_drawings() or []
        except Exception:
            return []

    cand_items: List[Tuple[Any, int]] = []
    for d in drawings:
        raw_r = d.get("rect")
        if raw_r is None:
            continue
        r = _display_bbox_for_page(page, raw_r) & page_rect
        if r.is_empty:
            continue
        area = _rect_area(r)
        if area > page_area * 0.80 or (r.width > pw * 0.92 and r.height > ph * 0.85):
            continue
        if r.y1 <= header_y and r.height < 14.0:
            continue
        if r.y0 >= footer_y and r.height < 18.0:
            continue
        if r.height < 4.0 and r.width < pw * 0.65:
            if any(_rects_close(r, pr, 3.0) for pr in prose_rects):
                continue
        if r.width < 6.0 and r.height < 6.0:
            continue
        if any(pr.contains(r) and _rect_area(r) < _rect_area(pr) * 0.35 for pr in prose_rects):
            continue
        prim_cnt = max(1, len(d.get("items") or []))
        cand_items.append((r, prim_cnt))

    if not cand_items:
        return []

    n = len(cand_items)
    parent = list(range(n))

    def _find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def _union(a: int, b: int) -> None:
        ra, rb = _find(a), _find(b)
        if ra != rb:
            parent[rb] = ra

    for i in range(n):
        for j in range(i + 1, n):
            if _rects_close(cand_items[i][0], cand_items[j][0], merge_margin):
                _union(i, j)

    groups: Dict[int, List[Tuple[Any, int]]] = {}
    for i in range(n):
        groups.setdefault(_find(i), []).append(cand_items[i])

    label_rects: List[Any] = []
    for blk in blocks:
        if len(blk) < 7 or blk[6] != 0:
            continue
        r = _display_bbox_for_page(page, (blk[0], blk[1], blk[2], blk[3])) & page_rect
        if r.is_empty or r.y1 <= header_y or r.y0 >= footer_y:
            continue
        if any(pr == r for pr in prose_rects):
            continue
        txt = str(blk[4] or "").strip()
        if txt and len(txt) <= 60:
            label_rects.append(r)

    results: List[Any] = []
    for items in groups.values():
        total_prims = sum(cnt for _, cnt in items)
        if total_prims < min_primitives:
            continue
        bbox = fitz.Rect(items[0][0])
        for r, _ in items[1:]:
            bbox |= r
        if bbox.width < min_width or bbox.height < min_height:
            continue
        if _rect_area(bbox) > page_area * 0.85:
            continue
        for lr in label_rects:
            if _rects_close(bbox, lr, 10.0) and not any(pr.intersects(lr) for pr in prose_rects):
                bbox |= lr
        padded = fitz.Rect(
            max(page_rect.x0, bbox.x0 - padding),
            max(page_rect.y0, bbox.y0 - padding),
            min(page_rect.x1, bbox.x1 + padding),
            min(page_rect.y1, bbox.y1 + padding),
        )
        results.append(padded)

    results.sort(key=lambda r: (round(r.y0, 1), round(r.x0, 1)))
    return results


def extract_vector_diagram_crops(
    page: Any,
    out_dir: Path,
    prefix: str,
    dpi: int = 180,
    max_width_px: int = 1500,
    exclude_rects: Optional[Sequence[Any]] = None,
    drawings: Optional[Sequence[Dict[str, Any]]] = None,
    text_blocks: Optional[Sequence[Any]] = None,
) -> List[Dict[str, Any]]:
    """Crop clustered vector diagram regions on a PDF page into tight trimmed PNGs."""
    regions = cluster_vector_diagrams(page, drawings=drawings, text_blocks=text_blocks)
    if exclude_rects:
        regions = [r for r in regions if all(_rect_overlap_ratio(r, er) < 0.25 for er in exclude_rects)]
    if not regions:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    scale = dpi / 72.0
    mat = fitz.Matrix(scale, scale)
    crops: List[Dict[str, Any]] = []
    for idx, rect in enumerate(regions, 1):
        pix = page.get_pixmap(matrix=mat, clip=rect, alpha=False)
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        light, quant = image_color_complexity(im)
        if quant < 2 or light >= 0.99:
            continue
        im = cap_image_width(trim_near_white(im), max_width_px=max_width_px)
        fname = f"{prefix}_vec{idx}.png"
        out_path = out_dir / fname
        sha1_sig = _save_fast_png_and_sha1(im, out_path)
        crops.append({
            "file": fname,
            "kind": "pdf_vector_crop",
            "bbox": [round(rect.x0, 1), round(rect.y0, 1), round(rect.x1, 1), round(rect.y1, 1)],
            "width_px": im.width,
            "height_px": im.height,
            "sha1": sha1_sig,
        })
    return crops


def render_page_fitz_pil(page: Any, scale: float = 2.0) -> Image.Image:
    mat = fitz.Matrix(scale, scale)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)


def render_page_qt_pil(doc: Any, page_idx: int, scale: float = 2.0) -> Image.Image:
    """Render a PDF page via PySide6.QtPdf to an opaque white RGB PIL.Image (safe even when numpy is absent)."""
    pt_size = doc.pagePointSize(page_idx)
    w_px = max(200, int(round(pt_size.width() * scale)))
    h_px = max(150, int(round(pt_size.height() * scale)))
    qimg = doc.render(page_idx, QSize(w_px, h_px))
    qimg = qimg.convertToFormat(QImage.Format_RGBA8888)
    ptr = qimg.constBits()
    if np is not None:
        arr = np.frombuffer(ptr, dtype=np.uint8).reshape((qimg.height(), qimg.bytesPerLine()))
        arr = arr[:, : qimg.width() * 4].reshape((qimg.height(), qimg.width(), 4))
        rgba = Image.fromarray(arr, mode="RGBA")
    else:
        raw_bytes = bytes(ptr[: qimg.height() * qimg.bytesPerLine()])
        rgba = Image.frombytes("RGBA", (qimg.width(), qimg.height()), raw_bytes, "raw", "RGBA", qimg.bytesPerLine(), 1)
    bg = Image.new("RGB", rgba.size, (255, 255, 255))
    bg.paste(rgba, mask=rgba.split()[3])
    return bg


def smart_crop_slide(img: Image.Image, max_width_px: int = 1600) -> Tuple[Image.Image, str]:
    """
    Auto-detect dark vs light slide background, strip template margins/headers,
    crop tightly around meaningful content with clean padding, and cap width.
    Safely guards tiny images (h < 40 or w < 40) and missing numpy.
    """
    if np is None or img.height < 40 or img.width < 40:
        return cap_image_width(trim_near_white(img), max_width_px=max_width_px), "light"

    arr = np.asarray(img.convert("RGB"), dtype=np.uint8)
    h, w, _ = arr.shape
    luma = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]

    samples = np.concatenate([
        luma[int(h * 0.78):int(h * 0.94), :max(1, int(w * 0.08))].ravel(),
        luma[int(h * 0.78):int(h * 0.94), min(w - 1, int(w * 0.92)):].ravel(),
        luma[int(h * 0.25):int(h * 0.75), :max(4, int(w * 0.03))].ravel(),
    ])
    bg_luma = float(np.median(samples)) if samples.size else 255.0
    is_dark = bg_luma < 80.0
    theme = "dark" if is_dark else "light"

    if is_dark:
        mask = np.abs(luma - bg_luma) > 20.0
    else:
        mask = (np.max(arr, axis=2) < 242) | ((np.max(arr, axis=2) - np.min(arr, axis=2)) > 14)

    row_density = mask.mean(axis=1)
    top_cut = 0
    top_band_limit = min(h - 1, int(h * 0.09))
    top_scan_end = min(h, top_band_limit + 10)
    blank_rows = np.where(row_density[:top_scan_end] < 0.02)[0]
    if blank_rows.size > 0 and blank_rows[-1] >= int(h * 0.02):
        for r in range(int(h * 0.03), min(h, top_band_limit + 8)):
            if row_density[r] < 0.015:
                top_cut = r

    active = mask.copy()
    if top_cut > 0:
        active[:top_cut, :] = False

    bot_band = min(h - 1, int(h * 0.97))
    bot_slice = row_density[bot_band:]
    if bot_slice.size > 0 and bot_slice.max() < 0.05:
        active[bot_band:, :] = False

    ys, xs = np.where(active)
    if ys.size == 0 or xs.size == 0:
        cropped = img.copy()
    else:
        pad_x = max(14, int(w * 0.018))
        pad_y = max(14, int(h * 0.022))
        x1 = max(0, int(xs.min()) - pad_x)
        y1 = max(0, int(ys.min()) - pad_y)
        x2 = min(w, int(xs.max()) + pad_x)
        y2 = min(h, int(ys.max()) + pad_y)
        if (x2 - x1) < int(w * 0.20) or (y2 - y1) < int(h * 0.15):
            cropped = img.copy()
        else:
            cropped = img.crop((x1, y1, x2, y2))

    return cap_image_width(cropped, max_width_px=max_width_px), theme


def make_review_sheets(
    items: List[Tuple[Path, str]],
    out_dir: Path,
    prefix: str,
    cols: Optional[int] = None,
    rows: Optional[int] = None,
    cell_w: Optional[int] = None,
    cell_h: Optional[int] = None,
    grid: str = "auto",
    img_format: str = "jpg",
) -> List[Path]:
    """Create adaptive 2x2 / 3x3 review contact sheets annotated with figure path & source page."""
    if not items:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    effective_grid = ("2x2" if len(items) <= 4 else "3x3") if grid == "auto" else grid
    if cols is None or rows is None:
        if effective_grid == "3x3":
            cols, rows = 3, 3
        else:
            cols, rows = 2, 2
    if cell_w is None or cell_h is None:
        if cols >= 3 or rows >= 3:
            cell_w, cell_h = 560, 360
        else:
            cell_w, cell_h = 760, 480
    is_3x3 = cols >= 3 or rows >= 3
    fmt = img_format.lower()
    ext = "jpg" if fmt == "jpg" else "png"

    return make_contact_sheets(
        items,
        lambda page_no, _tot: out_dir / f"{prefix}_sheet_{page_no:02d}.{ext}",
        cols=cols,
        rows=rows,
        cell_w=cell_w,
        cell_h=cell_h,
        header_fill=(30, 41, 59),
        header_h=30 if is_3x3 else 34,
        font_size=16 if is_3x3 else 18,
        label_limit=64 if is_3x3 else 88,
        gap=18,
        pad=20,
        quality=85,
        shrink_last_sheet=False,
    )


def split_chapter_into_shards(
    raw_docs: List[Dict[str, Any]],
    max_pdfs: int = 4,
    max_pages: int = 60,
) -> List[List[Dict[str, Any]]]:
    """
    Group consecutive PDFs into shards bounded by `max_pdfs` and `max_pages`.
    If a single PDF exceeds `max_pages`, automatically splits it into intra-PDF
    page-range slices so no shard ever exceeds `max_pages`.
    """
    if not raw_docs:
        return []
    max_pdfs = max(1, int(max_pdfs))
    max_pages = max(1, int(max_pages))

    normalized_docs: List[Dict[str, Any]] = []
    for doc in raw_docs:
        slides = list(doc.get("slides", []) or [])
        total_p = int(doc.get("pages", len(slides)) or 0)
        if len(slides) > max_pages:
            for start in range(0, len(slides), max_pages):
                chunk_slides = slides[start : start + max_pages]
                p_first = int(chunk_slides[0].get("page", start + 1))
                p_last = int(chunk_slides[-1].get("page", start + len(chunk_slides)))
                sliced = dict(doc)
                sliced["slides"] = chunk_slides
                sliced["pages"] = len(chunk_slides)
                sliced["page_range"] = [p_first, p_last]
                sliced["source_pages_total"] = total_p
                normalized_docs.append(sliced)
        else:
            normalized_docs.append(doc)

    shards: List[List[Dict[str, Any]]] = []
    cur: List[Dict[str, Any]] = []
    cur_pages = 0
    for doc in normalized_docs:
        doc_pages = int(doc.get("pages", len(doc.get("slides", []))) or 0)
        if cur and (len(cur) >= max_pdfs or cur_pages + doc_pages > max_pages):
            shards.append(cur)
            cur = [doc]
            cur_pages = doc_pages
        else:
            cur.append(doc)
            cur_pages += doc_pages
    if cur:
        shards.append(cur)
    return shards


def _format_shard_id(ch_key: str, shard_idx: int, total_shards: int) -> str:
    if total_shards <= 1:
        return f"ch{ch_key}"
    if total_shards <= 26:
        return f"ch{ch_key}{chr(ord('a') + shard_idx)}"
    return f"ch{ch_key}_s{shard_idx + 1}"


_RE_SLIDE_NUM_LINE = re.compile(
    r"^\s*(?:[-—·]*\s*\d{1,3}\s*[-—·]*|\d{1,3}\s*/\s*\d{1,3}|[Pp]\.?\s*\d{1,3}|第\s*\d{1,3}\s*页)\s*$"
)


def _norm_slide_lines_for_folding(text: str) -> List[str]:
    out: List[str] = []
    for ln in (text or "").splitlines():
        s = re.sub(r"\s+", " ", ln).strip()
        if not s or _RE_SLIDE_NUM_LINE.match(s):
            continue
        out.append(s)
    return out


def _slide_fig_signatures(slide: Dict[str, Any], workspace: Path) -> Set[str]:
    """Return content/xref-based figure signatures rather than page-numbered filenames."""
    sigs: Set[str] = set()
    precomputed = slide.get("figure_hashes")
    if isinstance(precomputed, list) and precomputed:
        for h in precomputed:
            if h:
                sigs.add(str(h))
        return sigs
    for fig_rel in (slide.get("extracted_figures") or []):
        fp = workspace / str(fig_rel)
        if fp.exists() and fp.is_file():
            try:
                sigs.add("sha1:" + hashlib.sha1(fp.read_bytes()).hexdigest()[:16])
                continue
            except OSError as exc:
                print(f"[WARN] 读取配图哈希失败 {fig_rel}: {exc}", file=sys.stderr)
        sigs.add(str(fig_rel))
    return sigs


def build_compact_shard_text(
    shard_docs: List[Dict[str, Any]],
    workspace: Path,
) -> Tuple[str, int]:
    """
    Build ultra-compact plain text for a shard with safe animation-build prefix folding:
    - Compares figures by content hash / xref instead of page-numbered filenames
    - Strips standalone slide-number noise lines before subset check
    - Never folds single-line section dividers
    - Never folds slides that carry unique red/underline emphasis cues absent from next slide
    """
    out_lines: List[str] = []
    anim_folded = 0

    for doc in shard_docs:
        pr = doc.get("page_range")
        if isinstance(pr, list) and len(pr) == 2 and doc.get("source_pages_total"):
            out_lines.append(
                f"=== {doc['file']} (P{pr[0]}-P{pr[1]} / 共{doc['source_pages_total']}页) ==="
            )
        else:
            out_lines.append(f"=== {doc['file']} ({doc['pages']}页) ===")
        slides = doc.get("slides", [])
        n_slides = len(slides)
        for i, slide in enumerate(slides):
            p_no = slide.get("page", i + 1)
            lines_i = [ln.strip() for ln in (slide.get("text") or "").splitlines() if ln.strip()]
            figs_i = list(slide.get("extracted_figures") or [])

            if i + 1 < n_slides:
                next_slide = slides[i + 1]
                next_p_no = next_slide.get("page", i + 2)
                norm_i = _norm_slide_lines_for_folding(slide.get("text") or "")
                norm_next = _norm_slide_lines_for_folding(next_slide.get("text") or "")
                set_i = set(norm_i)
                set_next = set(norm_next)
                is_divider = len(norm_i) < 2 or sum(len(x) for x in norm_i) < 15

                if not is_divider and set_i and set_i < set_next:
                    sigs_i = _slide_fig_signatures(slide, workspace)
                    sigs_next = _slide_fig_signatures(next_slide, workspace)
                    figs_ok = (not sigs_i) or sigs_i.issubset(sigs_next)

                    red_i = set(dedup_phrases(list(slide.get("red_spans") or []), max_items=12))
                    red_next = set(dedup_phrases(list(next_slide.get("red_spans") or []), max_items=12))
                    ul_i = set(dedup_phrases(list(slide.get("underline_spans") or []), max_items=12))
                    ul_next = set(dedup_phrases(list(next_slide.get("underline_spans") or []), max_items=12))
                    note_i = str(slide.get("speaker_notes") or "").strip()
                    note_next = str(next_slide.get("speaker_notes") or "").strip()
                    tbl_i = slide.get("tables") or []
                    tbl_next = next_slide.get("tables") or []
                    cues_preserved = (
                        red_i.issubset(red_next)
                        and ul_i.issubset(ul_next)
                        and ((not note_i) or (note_i in note_next))
                        and ((not tbl_i) or (tbl_i == tbl_next))
                    )

                    if figs_ok and cues_preserved:
                        out_lines.append(f"[P{p_no}] (动画展开，完整见P{next_p_no})")
                        anim_folded += 1
                        continue

            norm_text = "\n".join(lines_i)
            out_lines.append(f"[P{p_no}] {norm_text}" if norm_text else f"[P{p_no}]")

            for t_idx, tbl in enumerate(slide.get("tables") or [], 1):
                if isinstance(tbl, dict):
                    out_lines.append(f"!TABLE {t_idx}: headers={tbl.get('headers', [])}")
                    for row in tbl.get("rows") or []:
                        if isinstance(row, list):
                            out_lines.append(f"  | {' | '.join(str(c) for c in row)} |")

            red_items = dedup_phrases(list(slide.get("red_spans") or []), max_items=12)
            ul_items = dedup_phrases(list(slide.get("underline_spans") or []), max_items=12)
            bold_items = dedup_phrases(
                list(slide.get("bold_spans") or []),
                ignore_set=set(red_items) | set(ul_items),
                max_items=10,
            )
            if red_items:
                out_lines.append(f"!RED: {' | '.join(red_items)}")
            if ul_items:
                out_lines.append(f"!UL: {' | '.join(ul_items)}")
            if bold_items:
                out_lines.append(f"!BOLD: {' | '.join(bold_items)}")
            if str(slide.get("speaker_notes") or "").strip():
                out_lines.append(f"!NOTE: {str(slide['speaker_notes']).strip()}")
            if figs_i:
                fig_sizes = slide.get("figure_sizes") or {}
                fig_parts: List[str] = []
                for fig_rel in figs_i:
                    sz = fig_sizes.get(fig_rel)
                    if isinstance(sz, list) and len(sz) == 2 and sz[0] > 0 and sz[1] > 0:
                        fig_parts.append(f"{fig_rel} ({sz[0]}x{sz[1]})")
                        continue
                    fp = workspace / fig_rel
                    if fp.exists():
                        try:
                            with Image.open(fp) as im:
                                fig_parts.append(f"{fig_rel} ({im.width}x{im.height})")
                            continue
                        except (OSError, ValueError) as exc:
                            print(f"[WARN] 读取图片尺寸失败 {fig_rel}: {exc}", file=sys.stderr)
                    fig_parts.append(fig_rel)
                out_lines.append(f"!FIG: {', '.join(fig_parts)}")
            fb_reasons = slide.get("fallback_reasons") or []
            if slide.get("needs_visual_fallback") and fb_reasons:
                out_lines.append(f"!FALLBACK: {', '.join(str(r) for r in fb_reasons)}")
        out_lines.append("")

    return "\n".join(out_lines).rstrip() + "\n", anim_folded


def _scan_pdf_meta(pdf_path: Path) -> Tuple[int, str, str]:
    """Return (page_count, first_line, status)."""
    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            cnt = len(doc)
            first_line = ""
            if cnt > 0:
                raw0 = (doc[0].get_text("text") or "").strip()
                for ln in raw0.splitlines():
                    if ln.strip():
                        first_line = ln.strip()[:80]
                        break
            doc.close()
            return cnt, first_line, "ok" if cnt > 0 else "empty"
        except Exception as exc:
            return 0, "", f"load_error:{exc}"
    init_qt_app()
    doc = QPdfDocument()
    err = doc.load(str(pdf_path))
    cnt = doc.pageCount() if err == QPdfDocument.Error.None_ else 0
    first_line = ""
    if cnt > 0:
        raw0 = doc.getAllText(0).text().strip()
        for ln in raw0.splitlines():
            if ln.strip():
                first_line = ln.strip()[:80]
                break
    doc.close()
    return cnt, first_line, "ok" if cnt > 0 else f"load_error:{err}"


def _render_single_page_on_demand(pdf_path: Path, p_no: int, out_png: Path, scale: float = 2.0) -> Optional[Path]:
    """Render one specific 1-based page on-demand (used by --anim-config in curated mode)."""
    if not pdf_path.exists() or p_no <= 0:
        return None
    out_png.parent.mkdir(parents=True, exist_ok=True)
    if fitz is not None:
        doc = fitz.open(str(pdf_path))
        try:
            if p_no > len(doc):
                return None
            pil_img = render_page_fitz_pil(doc[p_no - 1], scale=scale)
            cropped, _ = smart_crop_slide(pil_img)
            cropped.save(out_png, format="PNG", optimize=True)
            return out_png
        finally:
            doc.close()
    if _QT_AVAILABLE:
        init_qt_app()
        doc = QPdfDocument()
        try:
            if doc.load(str(pdf_path)) != QPdfDocument.Error.None_ or p_no > doc.pageCount():
                return None
            pil_img = render_page_qt_pil(doc, p_no - 1, scale=scale)
            cropped, _ = smart_crop_slide(pil_img)
            cropped.save(out_png, format="PNG", optimize=True)
            return out_png
        finally:
            doc.close()
    return None


def _extract_pdf_with_fitz(
    pdf_path: Path,
    rel_file: str,
    slug: str,
    ch_assets_dir: Path,
    workspace: Path,
    scale: float,
    assets_mode: str,
    ch_slides_rel: List[str],
    ch_curated_rel: List[str],
    page_img_lookup: Dict[Tuple[str, int], Path],
    review_inputs: List[Tuple[Path, str]],
    page_review_map: Optional[Dict[int, List[Tuple[Path, str]]]] = None,
) -> List[Dict[str, Any]]:
    doc = fitz.open(str(pdf_path))
    total_pages = len(doc)

    # Pass 1: Identify constrained repeated template xrefs and repeated header/footer text lines
    cached_img_infos: List[List[Dict[str, Any]]] = []
    repeated_xrefs = _detect_repeated_template_xrefs(doc, img_infos_out=cached_img_infos)
    cached_text_dicts: List[Dict[str, Any]] = []
    line_pages: Dict[str, Set[int]] = {}
    for p_idx in range(total_pages):
        pg = doc[p_idx]
        ph = max(1.0, float(pg.rect.height))
        td = pg.get_text("dict")
        cached_text_dicts.append(td)
        for block in td.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                lb = line.get("bbox", (0, 0, 0, 0))
                if len(lb) != 4:
                    continue
                y0, y1 = float(lb[1]), float(lb[3])
                if not (y0 < ph * 0.14 or y1 > ph * 0.88):
                    continue
                raw_ln = "".join(sp.get("text", "") for sp in line.get("spans", []))
                s = re.sub(r"\s+", " ", raw_ln).strip()
                if 2 <= len(s) <= 45:
                    line_pages.setdefault(s, set()).add(p_idx + 1)

    repeated_lines = {t for t, pgs in line_pages.items() if len(pgs) >= max(3, int(total_pages * 0.25))}

    pages_data: List[Dict[str, Any]] = []
    for p_idx in range(total_pages):
        p_no = p_idx + 1
        page = doc[p_idx]
        ph = max(1.0, float(page.rect.height))
        # Scale title font-size threshold proportionally to page height (20pt @ 540pt, 40pt @ 1080pt)
        title_font_thresh = max(18.0, ph * (20.0 / 540.0))
        try:
            page_drawings: List[Dict[str, Any]] = list(page.get_drawings() or [])
        except Exception as exc:
            print(f"[WARN] 读取矢量路径失败 {rel_file} P{p_no}: {exc}", file=sys.stderr)
            page_drawings = []
        underline_segs = collect_underline_segments(page, drawings=page_drawings)

        lines_out: List[str] = []
        red_spans: List[str] = []
        bold_spans: List[str] = []
        underline_spans: List[str] = []
        body_chars_total = 0
        body_chars_bold = 0

        text_dict = cached_text_dicts[p_idx]
        page_text_blocks = _text_blocks_from_dict(text_dict)
        page_spans: List[Tuple[float, float, float, float]] = []
        for block in text_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    if span.get("text", "").strip():
                        sb = tuple(span.get("bbox", (0, 0, 0, 0)))
                        if len(sb) == 4:
                            page_spans.append((float(sb[0]), float(sb[1]), float(sb[2]), float(sb[3])))

        for block in text_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                pieces: List[str] = []
                for span in line.get("spans", []):
                    stxt = span.get("text", "")
                    if not stxt.strip():
                        if stxt:
                            pieces.append(stxt)
                        continue
                    pieces.append(stxt)
                    r, g, b = rgb_int_to_tuple(int(span.get("color", 0)))
                    font_name = str(span.get("font", "") or "").lower()
                    font_size = float(span.get("size", 0.0) or 0.0)
                    flags = int(span.get("flags", 0))
                    is_bold = bool(flags & 16) or any(k in font_name for k in ("bold", "heavy", "black", "msyhbd"))
                    is_red = is_red_rgb(r, g, b)
                    raw_bbox = span.get("bbox", (0, 0, 0, 0))
                    bbox = (
                        (float(raw_bbox[0]), float(raw_bbox[1]), float(raw_bbox[2]), float(raw_bbox[3]))
                        if len(raw_bbox) == 4
                        else (0.0, 0.0, 0.0, 0.0)
                    )
                    is_ul = span_is_underlined(bbox, underline_segs, page_spans) if len(raw_bbox) == 4 else False
                    clean_s = stxt.strip()
                    char_len = len("".join(clean_s.split()))
                    in_title_or_header = (font_size >= title_font_thresh) or (len(raw_bbox) == 4 and bbox[1] < ph * 0.16)
                    in_body_band = (font_size < title_font_thresh) and (len(raw_bbox) == 4 and ph * 0.16 <= bbox[1] <= ph * 0.90)
                    if in_body_band:
                        body_chars_total += char_len
                        if is_bold:
                            body_chars_bold += char_len
                    if is_red:
                        red_spans.append(clean_s)
                    if is_bold and not in_title_or_header:
                        bold_spans.append(clean_s)
                    if is_ul:
                        underline_spans.append(clean_s)
                joined = "".join(pieces).strip()
                joined_norm = re.sub(r"\s+", " ", joined).strip()
                if joined_norm and joined_norm not in repeated_lines:
                    lines_out.append(joined)

        if body_chars_total >= 30 and (body_chars_bold / body_chars_total) > 0.60:
            bold_spans = []

        full_text = "\n".join(lines_out).strip()
        text_char_count = len("".join(full_text.split()))

        extracted_figs: List[str] = []
        figure_hashes: List[str] = []
        figure_sizes: Dict[str, List[int]] = {}
        raster_clip_rects: List[Any] = []
        seen_xrefs_on_page: Set[int] = set()
        img_infos = cached_img_infos[p_idx] if p_idx < len(cached_img_infos) else page.get_image_info(xrefs=True)
        fig_seq = 0
        for info in img_infos:
            xref = int(info.get("xref", 0) or 0)
            if xref in seen_xrefs_on_page:
                continue
            cropped_im = is_meaningful_embedded_image(doc, page, info, repeated_xrefs)
            if cropped_im is None:
                continue
            seen_xrefs_on_page.add(xref)
            disp_r = _display_bbox_for_page(page, info.get("bbox", (0, 0, 0, 0))) & page.rect
            if not disp_r.is_empty:
                raster_clip_rects.append(disp_r)
            fig_seq += 1
            out_fig = ch_assets_dir / f"{slug}_p{p_no:03d}_fig{fig_seq}.png"
            cropped_im.save(out_fig, format="PNG", compress_level=1)
            rel_fig = _rel_to_workspace(out_fig, workspace)
            extracted_figs.append(rel_fig)
            figure_hashes.append(f"xref:{xref}")
            figure_sizes[rel_fig] = [cropped_im.width, cropped_im.height]
            ch_curated_rel.append(rel_fig)
            rev_entry = (out_fig, f"{rel_fig} ({rel_file} P{p_no} 局部图{fig_seq})")
            review_inputs.append(rev_entry)
            if page_review_map is not None:
                page_review_map.setdefault(p_no, []).append(rev_entry)

        # Tight PyMuPDF vector diagram region clustering (excludes headers, footers & body-prose columns)
        vec_crops: List[Dict[str, Any]] = []
        if assets_mode == "curated" or not extracted_figs:
            vec_crops = extract_vector_diagram_crops(
                page,
                ch_assets_dir,
                prefix=f"{slug}_p{p_no:03d}",
                dpi=max(144, int(round(scale * 72))),
                exclude_rects=raster_clip_rects,
                drawings=page_drawings,
                text_blocks=page_text_blocks,
            )
            for v_idx, vc in enumerate(vec_crops, 1):
                out_vec = ch_assets_dir / vc["file"]
                rel_vec = _rel_to_workspace(out_vec, workspace)
                extracted_figs.append(rel_vec)
                figure_hashes.append(vc["sha1"])
                figure_sizes[rel_vec] = [int(vc["width_px"]), int(vc["height_px"])]
                ch_curated_rel.append(rel_vec)
                rev_entry = (out_vec, f"{rel_vec} ({rel_file} P{p_no} 矢量簇{v_idx})")
                review_inputs.append(rev_entry)
                if page_review_map is not None:
                    page_review_map.setdefault(p_no, []).append(rev_entry)

        if vec_crops and not raster_clip_rects:
            figure_kind = "pdf_vector_crop"
        elif extracted_figs:
            figure_kind = "embedded_crop"
        else:
            figure_kind = "none"
        has_visual = bool(extracted_figs)
        slide_rel_png = ""
        theme = "light"
        img_size = [0, 0]

        need_full_slide = assets_mode == "all"
        is_vec_page = (not extracted_figs) and looks_like_vector_diagram_page(
            page, text_char_count, drawings=page_drawings
        )
        if is_vec_page:
            has_visual = True
            figure_kind = "vector_slide"
            need_full_slide = True

        if need_full_slide:
            pil_img = render_page_fitz_pil(page, scale=scale)
            cropped_slide, theme = smart_crop_slide(pil_img)
            out_png = ch_assets_dir / f"{slug}_p{p_no:03d}.png"
            slide_sha1 = _save_fast_png_and_sha1(cropped_slide, out_png)
            slide_rel_png = _rel_to_workspace(out_png, workspace)
            img_size = [cropped_slide.width, cropped_slide.height]
            figure_sizes[slide_rel_png] = img_size
            ch_slides_rel.append(slide_rel_png)
            page_img_lookup[(rel_file, p_no)] = out_png
            page_img_lookup[(pdf_path.name, p_no)] = out_png
            if is_vec_page:
                extracted_figs.append(slide_rel_png)
                figure_hashes.append(slide_sha1)
                ch_curated_rel.append(slide_rel_png)
                rev_entry = (out_png, f"{slide_rel_png} ({rel_file} P{p_no} 矢量图示页)")
                review_inputs.append(rev_entry)
                if page_review_map is not None:
                    page_review_map.setdefault(p_no, []).append(rev_entry)
            elif assets_mode == "all" and not extracted_figs:
                rev_entry = (out_png, f"{slide_rel_png} ({rel_file} P{p_no})")
                review_inputs.append(rev_entry)
                if page_review_map is not None:
                    page_review_map.setdefault(p_no, []).append(rev_entry)

        if extracted_figs and img_size == [0, 0]:
            cached_sz = figure_sizes.get(extracted_figs[0])
            if cached_sz:
                img_size = list(cached_sz)

        pages_data.append({
            "page": p_no,
            "image": extracted_figs[0] if extracted_figs else slide_rel_png,
            "extracted_figures": extracted_figs,
            "figure_hashes": figure_hashes,
            "figure_sizes": figure_sizes,
            "has_visual_figure": has_visual,
            "figure_kind": figure_kind,
            "theme": theme,
            "size": img_size,
            "red_spans": dedup_phrases(red_spans, ignore_set=repeated_lines),
            "bold_spans": dedup_phrases(bold_spans, ignore_set=repeated_lines),
            "underline_spans": dedup_phrases(underline_spans, ignore_set=repeated_lines),
            "text": full_text,
        })

    doc.close()
    return pages_data


def _extract_pdf_with_qt(
    pdf_path: Path,
    rel_file: str,
    slug: str,
    ch_assets_dir: Path,
    workspace: Path,
    scale: float,
    ch_slides_rel: List[str],
    ch_curated_rel: List[str],
    page_img_lookup: Dict[Tuple[str, int], Path],
    review_inputs: List[Tuple[Path, str]],
    page_review_map: Optional[Dict[int, List[Tuple[Path, str]]]] = None,
) -> List[Dict[str, Any]]:
    init_qt_app()
    doc = QPdfDocument()
    err = doc.load(str(pdf_path))
    if err != QPdfDocument.Error.None_:
        print(f"[WARN] 无法打开 {rel_file}: {err}")
        doc.close()
        return []
    pages_data: List[Dict[str, Any]] = []
    for p_idx in range(doc.pageCount()):
        p_no = p_idx + 1
        text = doc.getAllText(p_idx).text().strip()
        pil_img = render_page_qt_pil(doc, p_idx, scale=scale)
        cropped, theme = smart_crop_slide(pil_img)
        out_png = ch_assets_dir / f"{slug}_p{p_no:03d}.png"
        qt_sha1 = _save_fast_png_and_sha1(cropped, out_png)
        rel_png = _rel_to_workspace(out_png, workspace)
        ch_slides_rel.append(rel_png)
        ch_curated_rel.append(rel_png)
        page_img_lookup[(rel_file, p_no)] = out_png
        page_img_lookup[(pdf_path.name, p_no)] = out_png
        rev_entry = (out_png, f"{rel_png} ({rel_file} P{p_no})")
        review_inputs.append(rev_entry)
        if page_review_map is not None:
            page_review_map.setdefault(p_no, []).append(rev_entry)
        pages_data.append({
            "page": p_no,
            "image": rel_png,
            "extracted_figures": [rel_png],
            "figure_hashes": [qt_sha1],
            "figure_sizes": {rel_png: [cropped.width, cropped.height]},
            "has_visual_figure": True,
            "figure_kind": "qt_slide",
            "theme": theme,
            "size": [cropped.width, cropped.height],
            "red_spans": [],
            "bold_spans": [],
            "underline_spans": [],
            "text": text,
        })
    doc.close()
    return pages_data


def _scan_pptx_meta(pptx_path: Path) -> Tuple[int, str, str]:
    """Return (slide_count, first_title, status) for a .pptx deck without extracting media."""
    if not PPTX_AVAILABLE or _PptxPresentation is None:
        return 0, "", "pptx_unavailable"
    try:
        prs = _PptxPresentation(str(pptx_path))
        cnt = len(prs.slides)
        first_line = ""
        if cnt > 0:
            s0 = prs.slides[0]
            try:
                if s0.shapes.title and s0.shapes.title.has_text_frame:
                    first_line = s0.shapes.title.text_frame.text.strip()[:80]
            except (AttributeError, KeyError, ValueError):
                pass
            if not first_line:
                for sh in s0.shapes:
                    if getattr(sh, "has_text_frame", False):
                        txt = sh.text_frame.text.strip()
                        if txt:
                            first_line = txt.splitlines()[0].strip()[:80]
                            break
        return cnt, first_line, "ok" if cnt > 0 else "empty"
    except Exception as exc:
        return 0, "", f"load_error:{exc}"


def _extract_pptx_native(
    pptx_path: Path,
    rel_file: str,
    slug: str,
    ch_assets_dir: Path,
    workspace: Path,
    meta_dir: Path,
    scale: float,
    com_fallback: bool,
    force: bool,
    ch_slides_rel: List[str],
    ch_curated_rel: List[str],
    review_inputs: List[Tuple[Path, str]],
    page_review_map: Optional[Dict[int, List[Tuple[Path, str]]]] = None,
) -> List[Dict[str, Any]]:
    """Extract native .pptx slides (speaker notes, exact run emphasis, tables, lossless media)."""
    deck = extract_pptx(pptx_path, assets_dir=ch_assets_dir, chapter_slug=slug)
    fallback_png_map: Dict[int, Path] = {}
    fb_slides = deck.get("fallback_slides") or []
    if com_fallback and fb_slides and fitz is not None:
        try:
            conv_root = meta_dir / "converted_pdfs"
            converted, _fails = convert_ppts_to_pdf([pptx_path], workspace, conv_root, force=force)
            if converted:
                fb_pdf = converted[0]
                for s_no in fb_slides:
                    fb_png = ch_assets_dir / f"{slug}_s{int(s_no):03d}_fallback.png"
                    rendered = _render_single_page_on_demand(fb_pdf, int(s_no), fb_png, scale=scale)
                    if rendered is not None:
                        fallback_png_map[int(s_no)] = rendered
        except Exception as exc:
            print(f"[WARN] PPTX 复杂页视觉回退失败（已保留原生抽取结果）: {rel_file} -> {exc}", file=sys.stderr)

    pages_data: List[Dict[str, Any]] = []
    for sl in deck.get("slides") or []:
        s_num = int(sl["slide_num"])
        text_lines: List[str] = []
        title = str(sl.get("title") or "").strip()
        if title:
            text_lines.append(title)
        for p in sl.get("paragraphs") or []:
            if p.get("is_title"):
                continue
            indent = "  " * int(p.get("level", 0) or 0)
            ptxt = str(p.get("text") or "").strip()
            if ptxt:
                text_lines.append(f"{indent}{ptxt}")
        full_text = "\n".join(text_lines).strip()

        extracted_figs: List[str] = []
        figure_hashes: List[str] = []
        img_size = [0, 0]
        for m_idx, img in enumerate(sl.get("images") or [], 1):
            fname = str(img.get("file") or "").strip()
            if not fname:
                continue
            fp = ch_assets_dir / fname
            if not fp.exists():
                continue
            rel_fig = _rel_to_workspace(fp, workspace)
            if rel_fig not in extracted_figs:
                extracted_figs.append(rel_fig)
                figure_hashes.append(f"sha256:{img.get('sha256', '')}")
            if rel_fig not in ch_curated_rel:
                ch_curated_rel.append(rel_fig)
            if img_size == [0, 0]:
                img_size = [int(img.get("width_px", 0) or 0), int(img.get("height_px", 0) or 0)]
            rev_entry = (fp, f"{rel_fig} ({rel_file} S{s_num} 原图{m_idx})")
            review_inputs.append(rev_entry)
            if page_review_map is not None:
                page_review_map.setdefault(s_num, []).append(rev_entry)

        fb_png = fallback_png_map.get(s_num)
        if fb_png is not None and fb_png.exists():
            rel_fb = _rel_to_workspace(fb_png, workspace)
            extracted_figs.append(rel_fb)
            figure_hashes.append("sha1:" + hashlib.sha1(fb_png.read_bytes()).hexdigest()[:16])
            ch_slides_rel.append(rel_fb)
            ch_curated_rel.append(rel_fb)
            rev_entry = (fb_png, f"{rel_fb} ({rel_file} S{s_num} 复杂页回退)")
            review_inputs.append(rev_entry)
            if page_review_map is not None:
                page_review_map.setdefault(s_num, []).append(rev_entry)

        clues = sl.get("emphasis_clues") or {}
        if extracted_figs:
            fig_kind = "pptx_media" if sl.get("images") else "slide_fallback"
        else:
            fig_kind = "none"
        pages_data.append({
            "page": s_num,
            "source_type": "pptx_native",
            "image": extracted_figs[0] if extracted_figs else "",
            "extracted_figures": extracted_figs,
            "figure_hashes": figure_hashes,
            "has_visual_figure": bool(extracted_figs),
            "figure_kind": fig_kind,
            "theme": "light",
            "size": img_size,
            "red_spans": dedup_phrases(list(clues.get("red") or [])),
            "bold_spans": dedup_phrases(list(clues.get("bold") or [])),
            "underline_spans": dedup_phrases(list(clues.get("underline") or [])),
            "speaker_notes": str(sl.get("speaker_notes") or "").strip(),
            "tables": list(sl.get("tables") or []),
            "needs_visual_fallback": bool(sl.get("needs_visual_fallback")),
            "fallback_reasons": list(sl.get("fallback_reasons") or []),
            "text": full_text,
        })
    return pages_data


def _compute_chapter_fingerprint(
    items: Sequence[Dict[str, Any]],
    workspace: Path,
    args: argparse.Namespace,
    anim_specs: Any,
) -> str:
    payload: Dict[str, Any] = {
        "assets_mode": args.assets_mode,
        "scale": float(args.scale),
        "shard_max_pdfs": int(args.shard_max_pdfs),
        "shard_max_pages": int(args.shard_max_pages),
        "review_grid": args.review_grid,
        "review_format": args.review_format,
        "prefer_pdf": bool(getattr(args, "prefer_pdf", False)),
        "com_fallback": bool(getattr(args, "com_fallback", False)),
        "anim_specs": anim_specs,
        "files": [],
    }
    for it in sorted(items, key=lambda x: str(x.get("file", ""))):
        p = Path(it.get("abs_path") or (workspace / it["file"]))
        st = p.stat() if p.exists() else None
        payload["files"].append([
            it["file"],
            it.get("source_type", "pdf"),
            st.st_size if st else -1,
            st.st_mtime_ns if st else -1,
        ])
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:24]


def _purge_stale_chapter_outputs(shards_dir: Path, review_dir: Path, ch_key: str) -> None:
    """Remove stale shard text files and review contact sheets for chapter `ch_key` before re-extraction."""
    shard_re = re.compile(rf"^ch{re.escape(ch_key)}(?:[a-z]|_s\d+)?\.txt$")
    sheet_re = re.compile(rf"^ch{re.escape(ch_key)}(?:[a-z]|_s\d+)?_sheet_\d+\.(?:jpg|png)$", re.IGNORECASE)
    if shards_dir.exists():
        for p in shards_dir.iterdir():
            if p.is_file() and shard_re.match(p.name):
                try:
                    p.unlink()
                except OSError:
                    pass
    if review_dir.exists():
        for p in review_dir.iterdir():
            if p.is_file() and sheet_re.match(p.name):
                try:
                    p.unlink()
                except OSError:
                    pass


def main() -> int:
    parser = argparse.ArgumentParser(description="Preprocess course PPTX/PPT/PDF slides into curated figures, speaker notes, vector crops, emphasis cues & compact shards (course ppt v5).")
    parser.add_argument("--workspace", default=".", help="Workspace root directory containing PDF/PPT/PPTX slides.")
    parser.add_argument("--meta-dir", default="", help="Temp metadata output dir (default: <workspace>/.tmp/notes_build).")
    parser.add_argument("--assets-dir", default="", help="Extracted assets dir (default: <workspace>/assets).")
    parser.add_argument("--pattern", default="*.pdf", help="Filename glob filter for PDF discovery.")
    parser.add_argument("--recursive", action="store_true", default=True, help="Search subdirectories recursively.")
    parser.add_argument("--no-recursive", action="store_false", dest="recursive", help="Disable recursive search.")
    parser.add_argument("--index-only", action="store_true", help="Scan inventory and page counts only without extracting images.")
    parser.add_argument("--auto-convert-ppt", action="store_true", help="Auto-convert discovered .ppt (and fallback .pptx if python-pptx unavailable or complex slides flagged) into <meta-dir>/converted_pdfs/.")
    parser.add_argument("--com-fallback", action="store_true", help="Alias for --auto-convert-ppt: convert legacy .ppt via PowerPoint/WPS/LibreOffice and render flagged complex .pptx slides.")
    parser.add_argument("--prefer-pdf", action="store_true", help="When both foo.pptx and foo.pdf exist, prefer PDF rendering over native python-pptx extraction.")
    parser.add_argument("--chapters", default="", help="Optional chapter filter e.g. '1,2,4' or '1-3'.")
    parser.add_argument("--scale", type=float, default=2.0, help="PDF render DPI scale factor (default 2.0).")
    parser.add_argument(
        "--assets-mode",
        choices=("curated", "all"),
        default="curated",
        help="curated (default): extract only meaningful embedded/vector figures; all: crop every slide.",
    )
    parser.add_argument("--anim-config", default="", help="Optional JSON defining animation strip groups.")
    parser.add_argument(
        "--review-grid",
        choices=("auto", "2x2", "3x3"),
        default="auto",
        help="Review contact sheet grid layout (auto: 2x2 if <=4 items else 3x3).",
    )
    parser.add_argument(
        "--review-format",
        choices=("jpg", "png"),
        default="jpg",
        help="Review contact sheet image format (default: jpg).",
    )
    parser.add_argument("--shard-max-pdfs", type=int, default=4, help="Max PDFs per chapter shard (default: 4).")
    parser.add_argument("--shard-max-pages", type=int, default=60, help="Max pages per chapter shard (default: 60).")
    parser.add_argument("--force", action="store_true", help="Re-extract chapters even if already cached in build_state (purges stale shards).")
    parser.add_argument("--strip-legacy-dir", default="", help="Strip inline Base64 data URIs from legacy ch*.json in this dir into <meta-dir>/legacy_stripped/.")
    parser.add_argument("--strip-only", action="store_true", help="Exit immediately after --strip-legacy-dir without scanning/extracting PDFs.")
    args = parser.parse_args()

    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    assets_dir = Path(args.assets_dir).resolve() if args.assets_dir else (workspace / "assets")
    chapter_filter = parse_chapter_filter(args.chapters)

    if args.strip_legacy_dir:
        legacy_dir = Path(args.strip_legacy_dir)
        if not legacy_dir.is_absolute():
            legacy_dir = workspace / legacy_dir
        legacy_dir = legacy_dir.resolve()
        if not legacy_dir.is_dir():
            print(f"[ERROR] 未找到旧 JSON 目录：{legacy_dir}")
            return 1
        strip_legacy_base64_jsons(legacy_dir, meta_dir / "legacy_stripped", chapter_filter=chapter_filter)
        if args.strip_only:
            return 0
    elif args.strip_only:
        print("[ERROR] --strip-only 需配合 --strip-legacy-dir 使用。")
        return 1

    state = load_build_state(meta_dir)
    compiled_splits = set(state.get("compiled", {}).get("split_chapters") or [])
    pdf_files, ppt_files = discover_source_files(
        workspace, args.pattern, args.recursive, excluded_rel_paths=compiled_splits
    )

    want_com = bool(args.auto_convert_ppt) or bool(args.com_fallback)
    use_native_pptx = PPTX_AVAILABLE and (not bool(args.prefer_pdf))

    pptx_files = [p for p in ppt_files if p.suffix.lower() == ".pptx"]
    legacy_ppt_files = [p for p in ppt_files if p.suffix.lower() == ".ppt"]

    # Track (abs_path, logical_rel_path, source_type: 'pdf' | 'pptx_native')
    source_records: List[Tuple[Path, str, str]] = []
    native_pptx_stems: Set[str] = set()
    if use_native_pptx and pptx_files:
        for pp in pptx_files:
            native_pptx_stems.add(pp.with_suffix("").relative_to(workspace).as_posix().lower())
            source_records.append((pp, _rel_to_workspace(pp, workspace), "pptx_native"))

    for p in pdf_files:
        stem_key = p.with_suffix("").relative_to(workspace).as_posix().lower()
        if stem_key in native_pptx_stems:
            continue
        source_records.append((p, _rel_to_workspace(p, workspace), "pdf"))

    if want_com:
        covered_stems = {
            p.with_suffix("").relative_to(workspace).as_posix().lower()
            for p, _rel, stype in source_records
            if stype in ("pdf", "pptx_native")
        }
        to_convert = (legacy_ppt_files if use_native_pptx else ppt_files)
        to_convert = [
            pp
            for pp in to_convert
            if pp.with_suffix("").relative_to(workspace).as_posix().lower() not in covered_stems
        ]
        if to_convert:
            conv_root = meta_dir / "converted_pdfs"
            converted_pdfs, conv_failures = convert_ppts_to_pdf(
                to_convert, workspace, conv_root, force=args.force
            )
            for cp in converted_pdfs:
                try:
                    logical_rel = cp.resolve().relative_to(conv_root.resolve()).as_posix()
                except ValueError:
                    logical_rel = _rel_to_workspace(cp, workspace)
                source_records.append((cp, logical_rel, "pdf"))
            if conv_failures and not source_records:
                print("[ERROR] 所有 .ppt/.pptx 自动转 PDF 均失败。")
                return 2

    source_records.sort(key=lambda tup: natural_sort_key(tup[1]))

    if legacy_ppt_files and not source_records:
        print("[NOTICE] 未发现 PDF/PPTX 课件，但检测到以下旧版 .ppt 文件：")
        for pp in legacy_ppt_files[:20]:
            print(f"  - {_rel_to_workspace(pp, workspace)}")
        print("可加传 --com-fallback（或 --auto-convert-ppt）自动调用 PowerPoint/WPS/LibreOffice 转为 PDF。")
        return 2
    if pptx_files and not use_native_pptx and not source_records:
        print("[NOTICE] 未发现 PDF 课件，且当前未启用原生 PPTX 解析：")
        for pp in pptx_files[:20]:
            print(f"  - {_rel_to_workspace(pp, workspace)}")
        print("可安装 python-pptx 或加传 --auto-convert-ppt 自动转换后重试。")
        return 2
    if ppt_files and source_records:
        n_native = sum(1 for _, _, t in source_records if t == "pptx_native")
        n_pdf = sum(1 for _, _, t in source_records if t == "pdf")
        print(f"[INFO] 发现 {n_native} 份原生 PPTX + {n_pdf} 份 PDF 课件。")

    if not source_records:
        print(f"[ERROR] 在 {workspace} 未找到任何可用的 PPTX/PPT/PDF 课件。")
        return 1

    has_pdf_inputs = any(t == "pdf" for _, _, t in source_records)
    if has_pdf_inputs and fitz is None and not _QT_AVAILABLE:
        print("[ERROR] 当前环境既缺少 PyMuPDF (fitz) 也缺少 PySide6，请先安装 pymupdf 或使用含依赖的解释器。")
        return 1

    engine_name = (
        "python-pptx + PyMuPDF (fitz)"
        if (use_native_pptx and fitz is not None and any(t == "pptx_native" for _, _, t in source_records))
        else ("PyMuPDF (fitz)" if fitz is not None else ("python-pptx" if use_native_pptx else "PySide6.QtPdf"))
    )
    print(f"[INFO] 课件解析引擎：{engine_name}｜配图提取模式：{args.assets_mode}")

    inventory_items: List[Dict[str, Any]] = []
    grouped_pdfs: Dict[int, List[Dict[str, Any]]] = {}
    total_pages = 0

    for idx, (src_path, rel, src_type) in enumerate(source_records, 1):
        ch_num = infer_chapter_num(rel, fallback=1 if len(source_records) == 1 else idx)
        if src_type == "pptx_native":
            page_cnt, first_line, status = _scan_pptx_meta(src_path)
        else:
            page_cnt, first_line, status = _scan_pdf_meta(src_path)

        item = {
            "chapter_num": ch_num,
            "file": rel,
            "source_type": src_type,
            "abs_path": str(src_path.resolve()),
            "pages": page_cnt,
            "first_line": first_line,
            "status": status,
        }
        inventory_items.append(item)
        grouped_pdfs.setdefault(ch_num, []).append(item)
        total_pages += page_cnt

    summary = {
        "generated_at": now_iso(),
        "workspace": str(workspace),
        "engine": engine_name,
        "assets_mode": args.assets_mode,
        "total_pdfs": len(source_records),
        "total_pages": total_pages,
        "chapters": {
            str(k): [{kk: vv for kk, vv in it.items() if kk != "abs_path"} for it in v]
            for k, v in sorted(grouped_pdfs.items())
        },
        "files": [{kk: vv for kk, vv in it.items() if kk != "abs_path"} for it in inventory_items],
    }
    meta_dir.mkdir(parents=True, exist_ok=True)
    atomic_write_json(meta_dir / "inventory_summary.json", summary, indent=2)

    state.setdefault("prep", {})["inventory"] = str(meta_dir / "inventory_summary.json")
    state["prep"]["total_pdfs"] = len(source_records)
    state["prep"]["total_pages"] = total_pages
    state["prep"]["assets_mode"] = args.assets_mode
    save_build_state(meta_dir, state)

    print(f"=== 课件目录扫描完成：共 {len(source_records)} 份课件，合计 {total_pages} 页，归为 {len(grouped_pdfs)} 章 ===")
    for ch_num, items in sorted(grouped_pdfs.items()):
        ch_pages = sum(x["pages"] for x in items)
        print(f"  第 {ch_num:02d} 章: {len(items)} 份课件, {ch_pages} 页 -> {[x['file'] for x in items]}")

    if args.index_only:
        print(f"[INDEX-ONLY] 索引已写入: {meta_dir / 'inventory_summary.json'}")
        return 0

    anim_cfg: Dict[str, Any] = {}
    if args.anim_config:
        anim_path = Path(args.anim_config)
        if not anim_path.exists() and not anim_path.is_absolute():
            cand_anim = workspace / anim_path
            if cand_anim.exists():
                anim_path = cand_anim
        if anim_path.exists():
            anim_cfg = json.loads(anim_path.read_text(encoding="utf-8"))
        else:
            print(f"[WARN] 未找到 --anim-config 配置文件: {args.anim_config}", file=sys.stderr)

    manifest_path = meta_dir / "extracted_assets_manifest.json"
    if manifest_path.exists():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            manifest = {"chapters": {}}
    else:
        manifest = {"chapters": {}}
    manifest.setdefault("chapters", {})

    raw_slides_dir = meta_dir / "raw_slides"
    review_dir = meta_dir / "review_sheets"
    shards_dir = meta_dir / "shards"
    raw_slides_dir.mkdir(parents=True, exist_ok=True)
    review_dir.mkdir(parents=True, exist_ok=True)
    shards_dir.mkdir(parents=True, exist_ok=True)

    shards_manifest_path = shards_dir / "manifest.json"
    if shards_manifest_path.exists():
        try:
            shards_manifest = json.loads(shards_manifest_path.read_text(encoding="utf-8"))
        except Exception:
            shards_manifest = {"chapters": {}}
    else:
        shards_manifest = {"chapters": {}}
    shards_manifest.setdefault("chapters", {})

    for ch_num, items in sorted(grouped_pdfs.items()):
        if chapter_filter is not None and ch_num not in chapter_filter:
            continue

        ch_key = f"{ch_num:02d}"
        ch_anim_specs = anim_cfg.get(ch_key, anim_cfg.get(str(ch_num), []))
        ch_fingerprint = _compute_chapter_fingerprint(items, workspace, args, ch_anim_specs)
        raw_out = raw_slides_dir / f"ch{ch_key}.json"
        cached_ch = state.get("prep", {}).get("chapters", {}).get(str(ch_num), {})
        if (
            not args.force
            and cached_ch
            and cached_ch.get("fingerprint") == ch_fingerprint
            and raw_out.exists()
            and str(ch_num) in shards_manifest.get("chapters", {})
        ):
            print(f"[SKIP] 第 {ch_num:02d} 章已预处理且输入/参数未变更（如需重跑请加 --force）。")
            continue

        _purge_stale_chapter_outputs(shards_dir, review_dir, ch_key)

        ch_assets_dir = assets_dir / f"ch{ch_key}"
        ch_assets_dir.mkdir(parents=True, exist_ok=True)

        ch_slides_rel: List[str] = []
        ch_curated_rel: List[str] = []
        ch_strips_rel: List[str] = []
        review_inputs: List[Tuple[Path, str]] = []
        doc_review_inputs: Dict[str, List[Tuple[Path, str]]] = {}
        doc_page_review_maps: Dict[str, Dict[int, List[Tuple[Path, str]]]] = {}
        strip_review_inputs: List[Tuple[Path, str]] = []
        raw_docs: List[Dict[str, Any]] = []
        page_img_lookup: Dict[Tuple[str, int], Path] = {}
        file_path_lookup: Dict[str, Path] = {}
        used_slugs: Set[str] = set()
        ch_total_pages = 0
        cand_visual_pages: List[int] = []

        for item in items:
            pdf_path = Path(item["abs_path"])
            rel_file = item["file"]
            file_path_lookup[rel_file] = pdf_path
            file_path_lookup[rel_file.replace("\\", "/")] = pdf_path
            file_path_lookup[pdf_path.name] = pdf_path
            slug = make_unique_slug(pdf_path.stem, rel_file, used_slugs)
            per_doc_rev: List[Tuple[Path, str]] = []
            per_page_rev: Dict[int, List[Tuple[Path, str]]] = {}
            src_type = str(item.get("source_type") or "pdf")
            if src_type == "pptx_native":
                pages_data = _extract_pptx_native(
                    pdf_path,
                    rel_file,
                    slug,
                    ch_assets_dir,
                    workspace,
                    meta_dir,
                    args.scale,
                    want_com,
                    args.force,
                    ch_slides_rel,
                    ch_curated_rel,
                    per_doc_rev,
                    page_review_map=per_page_rev,
                )
            elif fitz is not None:
                pages_data = _extract_pdf_with_fitz(
                    pdf_path,
                    rel_file,
                    slug,
                    ch_assets_dir,
                    workspace,
                    args.scale,
                    args.assets_mode,
                    ch_slides_rel,
                    ch_curated_rel,
                    page_img_lookup,
                    per_doc_rev,
                    page_review_map=per_page_rev,
                )
            else:
                pages_data = _extract_pdf_with_qt(
                    pdf_path,
                    rel_file,
                    slug,
                    ch_assets_dir,
                    workspace,
                    args.scale,
                    ch_slides_rel,
                    ch_curated_rel,
                    page_img_lookup,
                    per_doc_rev,
                    page_review_map=per_page_rev,
                )
            doc_review_inputs[rel_file] = per_doc_rev
            doc_page_review_maps[rel_file] = per_page_rev
            review_inputs.extend(per_doc_rev)
            ch_total_pages += len(pages_data)
            cand_visual_pages.extend(p["page"] for p in pages_data if p.get("has_visual_figure"))
            raw_docs.append({
                "file": rel_file,
                "source_type": src_type,
                "pages": len(pages_data),
                "slides": pages_data,
            })

        # Animation sequence strips (renders target pages on-demand even in --assets-mode curated!)
        anim_cache_dir = meta_dir / "_anim_frames" / f"ch{ch_key}"
        for idx_st, spec in enumerate(ch_anim_specs, 1):
            if not isinstance(spec, dict):
                continue
            src_name = str(spec.get("file", "") or "").replace("\\", "/").strip()
            page_list = spec.get("pages", []) or []
            strip_name = str(spec.get("name") or f"ch{ch_key}_strip_{idx_st:02d}.png")
            picked: List[Path] = []
            lbls: List[str] = []

            src_pdf = (
                file_path_lookup.get(src_name)
                or file_path_lookup.get(Path(src_name).name)
                or ((workspace / src_name) if src_name and (workspace / src_name).exists() else None)
            )
            for p_raw in page_list:
                p_no = int(p_raw)
                found = page_img_lookup.get((src_name, p_no)) or page_img_lookup.get((Path(src_name).name, p_no))
                if (found is None or not found.exists()) and src_pdf is not None and src_pdf.exists():
                    frame_png = anim_cache_dir / f"{make_safe_slug(src_pdf.stem)}_p{p_no:03d}.png"
                    found = _render_single_page_on_demand(src_pdf, p_no, frame_png, scale=args.scale)
                    if found is not None:
                        page_img_lookup[(src_name, p_no)] = found
                        page_img_lookup[(src_pdf.name, p_no)] = found
                if found and found.exists():
                    picked.append(found)
                    lbls.append(f"{Path(src_name).stem} P{p_no}")
            if len(picked) >= 2:
                sp = ch_assets_dir / strip_name
                make_strip(picked, sp, labels=lbls)
                rel_st = _rel_to_workspace(sp, workspace)
                ch_strips_rel.append(rel_st)
                st_item = (sp, f"{rel_st} [ANIM STRIP]")
                review_inputs.append(st_item)
                strip_review_inputs.append(st_item)

        shards = split_chapter_into_shards(
            raw_docs, max_pdfs=args.shard_max_pdfs, max_pages=args.shard_max_pages
        )
        all_ch_sheets: List[Path] = []
        shard_entries: List[Dict[str, Any]] = []
        total_shards = len(shards)
        for s_idx, shard_docs in enumerate(shards):
            shard_id = _format_shard_id(ch_key, s_idx, total_shards)
            shard_text, anim_folded = build_compact_shard_text(shard_docs, workspace)
            shard_txt_path = shards_dir / f"{shard_id}.txt"
            shard_txt_path.write_text(shard_text, encoding="utf-8")
            text_bytes = shard_txt_path.stat().st_size

            shard_review_inputs: List[Tuple[Path, str]] = []
            for d in shard_docs:
                pr = d.get("page_range")
                if isinstance(pr, list) and len(pr) == 2:
                    pmap = doc_page_review_maps.get(d["file"], {})
                    for pno_k in range(int(pr[0]), int(pr[1]) + 1):
                        shard_review_inputs.extend(pmap.get(pno_k, []))
                else:
                    shard_review_inputs.extend(doc_review_inputs.get(d["file"], []))
            if s_idx == total_shards - 1 and strip_review_inputs:
                shard_review_inputs.extend(strip_review_inputs)

            shard_sheets = make_review_sheets(
                shard_review_inputs,
                review_dir,
                prefix=shard_id,
                grid=args.review_grid,
                img_format=args.review_format,
            )
            all_ch_sheets.extend(shard_sheets)
            shard_fig_count = sum(
                len(s.get("extracted_figures") or [])
                for d in shard_docs
                for s in d.get("slides", [])
            )
            shard_notes_cnt = sum(
                1
                for d in shard_docs
                for s in d.get("slides", [])
                if str(s.get("speaker_notes") or "").strip()
            )
            shard_fb = [
                s.get("page")
                for d in shard_docs
                for s in d.get("slides", [])
                if s.get("needs_visual_fallback")
            ]
            shard_entry: Dict[str, Any] = {
                "shard_id": shard_id,
                "chapter_num": ch_num,
                "files": [d["file"] for d in shard_docs],
                "source_types": sorted({str(d.get("source_type") or "pdf") for d in shard_docs}),
                "pages": sum(int(d.get("pages", 0)) for d in shard_docs),
                "figure_count": shard_fig_count,
                "slides_with_notes": shard_notes_cnt,
                "text_file": _rel_to_workspace(shard_txt_path, workspace),
                "review_sheets": [_rel_to_workspace(s, workspace) for s in shard_sheets],
                "anim_folded_pages": anim_folded,
                "text_bytes": text_bytes,
            }
            if shard_fb:
                shard_entry["fallback_slides"] = shard_fb
            if len(shard_docs) == 1 and shard_docs[0].get("page_range"):
                shard_entry["page_range"] = shard_docs[0]["page_range"]
            shard_entries.append(shard_entry)

        shards_manifest["chapters"][str(ch_num)] = {
            "chapter_num": ch_num,
            "total_pages": ch_total_pages,
            "shard_count": len(shard_entries),
            "shards": shard_entries,
        }

        atomic_write_json(
            raw_out,
            {
                "chapter_num": ch_num,
                "generated_at": now_iso(),
                "assets_mode": args.assets_mode,
                "total_pages": ch_total_pages,
                "candidate_visual_pages": sorted(set(cand_visual_pages)),
                "files": raw_docs,
            },
            indent=None,
            separators=(",", ":"),
        )

        manifest["chapters"][str(ch_num)] = {
            "assets_mode": args.assets_mode,
            "total_pages": ch_total_pages,
            "shards": len(shard_entries),
            "candidate_visual_pages": sorted(set(cand_visual_pages)),
            "curated_figures": ch_curated_rel,
            "slides": ch_slides_rel,
            "strips": ch_strips_rel,
            "review_sheets": [_rel_to_workspace(s, workspace) for s in all_ch_sheets],
            "raw_json": _rel_to_workspace(raw_out, workspace),
        }
        state.setdefault("prep", {}).setdefault("chapters", {})[str(ch_num)] = {
            "assets_mode": args.assets_mode,
            "fingerprint": ch_fingerprint,
            "total_pages": ch_total_pages,
            "shards": len(shard_entries),
            "curated_figures": len(ch_curated_rel),
            "slides": len(ch_slides_rel),
            "strips": len(ch_strips_rel),
            "review_sheets": len(all_ch_sheets),
            "raw_json": _rel_to_workspace(raw_out, workspace),
            "updated_at": now_iso(),
        }
        total_shard_kb = sum(s["text_bytes"] for s in shard_entries) / 1024.0
        print(
            f"[DONE] 第 {ch_num:02d} 章（共 {ch_total_pages} 页）: "
            f"{len(shard_entries)} 分片 ({total_shard_kb:.1f} KB), "
            f"精选配图 {len(ch_curated_rel)} 张, 审阅拼图 {len(all_ch_sheets)} 张"
        )

    shards_manifest["generated_at"] = now_iso()
    shards_manifest["shard_max_pdfs"] = args.shard_max_pdfs
    shards_manifest["shard_max_pages"] = args.shard_max_pages
    shards_manifest["review_grid"] = args.review_grid
    shards_manifest["review_format"] = args.review_format
    atomic_write_json(shards_manifest_path, shards_manifest, indent=2)

    manifest["generated_at"] = now_iso()
    manifest["assets_mode"] = args.assets_mode
    manifest["shards_manifest"] = _rel_to_workspace(shards_manifest_path, workspace)
    atomic_write_json(manifest_path, manifest, indent=2)
    state.setdefault("prep", {})["shards_manifest"] = _rel_to_workspace(shards_manifest_path, workspace)
    save_build_state(meta_dir, state)
    print(f"[OK] 资源清单已更新: {manifest_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
