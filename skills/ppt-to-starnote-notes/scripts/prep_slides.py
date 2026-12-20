#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF-first slide preprocessor for ppt-to-starnote-notes (v4).

Features:
- Auto-discovers course PDFs (excluding generated study-note PDFs) and detects .ppt/.pptx files.
- Supports --index-only fast catalog scan before committing heavy work.
- Primary PyMuPDF (fitz) engine with automatic PySide6.QtPdf fallback:
  * Extracts verbatim slide text plus native emphasis cues (red_spans, bold_spans, underline_spans).
  * Automatically filters repeated template/header/logo image xrefs (appearing on >=3 slides).
  * Curated figure extraction (--assets-mode curated, default): extracts & trims embedded charts/
    diagrams cleanly instead of dumping full-page screenshots for pure text slides; falls back to
    smart-cropped full slide only for vector-heavy diagram pages.
  * Preserves --assets-mode all for backward-compatible full-slide extraction.
- Supports optional animation sequence strips via --anim-config.
- Builds adaptive 2x2 / 3x3 annotated review contact sheets (JPEG/PNG) in <meta-dir>/review_sheets/.
- Splits chapters into compact plain-text shards (<meta-dir>/shards/) with animation prefix folding.
- Maintains resumable build_state.json for partial/incremental chapter runs (--chapters).
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from PIL import Image, ImageChops, ImageDraw, ImageFont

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

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

EXCLUDED_PDF_KEYWORDS = ("复习笔记", "复习全书", "速查小册子", "待确认与遗漏清单", "索引", "study_guide")
EXCLUDED_DIR_NAMES = {".tmp", ".git", "chapters", "chapters_data", "assets", "figures", "scripts", "outputs", "__pycache__", "复习手册"}


def now_iso() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def load_pil_font(size: int = 20) -> ImageFont.ImageFont:
    candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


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
    return app


def natural_sort_key(text: str) -> List[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def infer_chapter_num(rel_path: str, fallback: int = 1) -> int:
    """Infer chapter number cleanly from path or filename."""
    norm = rel_path.replace("\\", "/")
    patterns = [
        r"第\s*(\d{1,2})\s*章",
        r"(?:ch|chap|chapter|unit|lec|lecture|module|part)[_\-\s]*0*(\d{1,2})\b",
        r"(?:^|/)0*(\d{1,2})(?:\.\d+)?[_\-\s\.]",
        r"(?:^|/)[a-zA-Z]*0*(\d{1,2})[_\-\s]",
    ]
    for pat in patterns:
        m = re.search(pat, norm, re.IGNORECASE)
        if m:
            num = int(m.group(1))
            if 1 <= num <= 99:
                return num
    digits = re.findall(r"\d+", Path(norm).stem)
    if digits:
        val = int(digits[0])
        if 1 <= val <= 99:
            return val
    return fallback


def make_safe_slug(stem: str) -> str:
    slug = re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", stem).strip("_")
    return slug[:60] if slug else "slide"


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


_RE_BASE64_DATA_URI = re.compile(r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=\s]+")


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


def discover_source_files(workspace: Path, pattern: str, recursive: bool) -> Tuple[List[Path], List[Path]]:
    """Return (pdf_files, ppt_files) excluding generated notes and build dirs."""
    pdf_files: List[Path] = []
    ppt_files: List[Path] = []

    iterator = workspace.rglob("*") if recursive else workspace.glob("*")
    for p in iterator:
        if not p.is_file():
            continue
        rel_parts = p.relative_to(workspace).parts
        if any(part in EXCLUDED_DIR_NAMES or part.startswith(".") or part.endswith("_网页版资源") for part in rel_parts[:-1]):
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


def collect_underline_segments(page: Any) -> List[Tuple[float, float, float]]:
    """Return list of (x0, x1, y) for horizontal underline strokes/thin rects, excluding header/footer/dividers."""
    segs: List[Tuple[float, float, float]] = []
    pw = max(1.0, float(page.rect.width))
    ph = max(1.0, float(page.rect.height))
    try:
        drawings = page.get_drawings()
    except Exception:
        return segs
    for d in drawings:
        rect = d.get("rect")
        if rect is not None:
            w = rect.width
            h = rect.height
            ly = (rect.y0 + rect.y1) / 2.0
            if 8.0 <= w <= pw * 0.78 and h <= 3.0 and (ph * 0.16 <= ly <= ph * 0.90):
                segs.append((rect.x0, rect.x1, ly))
        for item in d.get("items", []):
            if item and item[0] == "l":
                p1, p2 = item[1], item[2]
                w = abs(p2.x - p1.x)
                ly = (p1.y + p2.y) / 2.0
                if abs(p1.y - p2.y) <= 2.0 and 8.0 <= w <= pw * 0.78 and (ph * 0.16 <= ly <= ph * 0.90):
                    segs.append((min(p1.x, p2.x), max(p1.x, p2.x), ly))
    return segs


def span_is_underlined(
    bbox: Tuple[float, float, float, float],
    segs: List[Tuple[float, float, float]],
    page_spans: Optional[List[Tuple[float, float, float, float]]] = None,
) -> bool:
    sx0, _, sx1, sy1 = bbox
    sw = max(1.0, sx1 - sx0)
    for lx0, lx1, ly in segs:
        if (sy1 - 3.5) <= ly <= (sy1 + 5.0):
            overlap = min(sx1, lx1) - max(sx0, lx0)
            if overlap >= 0.45 * sw or overlap >= 10.0:
                if page_spans:
                    seg_w = max(1.0, lx1 - lx0)
                    is_bar_or_border = False
                    for ob in page_spans:
                        if ob == bbox:
                            continue
                        ox0, oy0, ox1, _ = ob
                        if (ly - 2.0) <= oy0 <= (ly + 14.0):
                            ow = max(1.0, ox1 - ox0)
                            ov = min(lx1, ox1) - max(lx0, ox0)
                            if ov >= 0.40 * min(seg_w, ow):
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


def image_color_complexity(pil_img: Image.Image) -> Tuple[float, int]:
    """Return (near_white_ratio, quantized_color_count) to distinguish real diagrams from flat cards."""
    small = pil_img.convert("RGB").resize((48, 48))
    px = list(small.get_flattened_data()) if hasattr(small, "get_flattened_data") else list(small.getdata())
    light = sum(1 for r, g, b in px if r > 235 and g > 235 and b > 235) / max(1, len(px))
    quant = len({(r // 32, g // 32, b // 32) for r, g, b in px})
    return round(light, 2), quant


def trim_near_white(pil_img: Image.Image, pad: int = 8, thresh: int = 246) -> Image.Image:
    rgb = pil_img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg)
    gray = diff.convert("L").point(lambda p: 255 if p > (255 - thresh) else 0)
    bbox = gray.getbbox()
    if not bbox:
        return rgb
    x0 = max(0, bbox[0] - pad)
    y0 = max(0, bbox[1] - pad)
    x1 = min(rgb.width, bbox[2] + pad)
    y1 = min(rgb.height, bbox[3] + pad)
    return rgb.crop((x0, y0, x1, y1))


def cap_image_width(pil_img: Image.Image, max_width_px: int = 1500) -> Image.Image:
    if pil_img.width > max_width_px:
        new_h = max(1, int(round(pil_img.height * (max_width_px / float(pil_img.width)))))
        return pil_img.resize((max_width_px, new_h), Image.Resampling.LANCZOS)
    return pil_img


def _apply_pdf_image_transform(
    im: Image.Image,
    transform: Any,
    page_rotation: int = 0,
) -> Image.Image:
    """Apply PDF image CTM orientation/flip and page rotation for fallback raw-stream extraction."""
    if isinstance(transform, (tuple, list)) and len(transform) == 6:
        a, b, c, d, _e, _f = (float(v) for v in transform)
        if abs(b) > abs(a) and abs(c) > abs(d):
            if b > 0 and c < 0:
                im = im.transpose(Image.Transpose.ROTATE_270)
            elif b < 0 and c > 0:
                im = im.transpose(Image.Transpose.ROTATE_90)
            else:
                im = im.transpose(Image.Transpose.ROTATE_90)
                if b < 0 or c < 0:
                    im = im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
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
    bbox = info.get("bbox", (0, 0, 0, 0))
    bw = max(0.0, float(bbox[2]) - float(bbox[0]))
    bh = max(0.0, float(bbox[3]) - float(bbox[1]))
    pw = max(1.0, float(page.rect.width))
    ph = max(1.0, float(page.rect.height))
    area_ratio = (bw * bh) / (pw * ph)
    if bw < 90 or bh < 70 or area_ratio < 0.025 or area_ratio >= 0.94:
        return None
    # Skip flat decorative background images heavily covered by slide body text
    try:
        ov_txt = page.get_text("text", clip=fitz.Rect(bbox)) or ""
        if len("".join(ov_txt.split())) > 30:
            return None
    except Exception:
        pass
    im: Optional[Image.Image] = None
    try:
        clip_rect = fitz.Rect(bbox) & page.rect
        if clip_rect.is_empty or clip_rect.width < 20 or clip_rect.height < 20:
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


def looks_like_vector_diagram_page(page: Any, text_char_count: int) -> bool:
    """Heuristic for pages containing genuine vector charts/diagrams (avoiding plain UI text-card slides)."""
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
                # Ignore tiny corner-radius arcs of rounded UI text cards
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
    # Require genuine chart/diagram geometry (diagonal arrows/curves) OR sparse text with dense vector graphics
    return (diagonal_or_curve >= 12 and text_char_count < 220) or (interior_shapes >= 60 and text_char_count < 110)


def render_page_fitz_pil(page: Any, scale: float = 2.0) -> Image.Image:
    mat = fitz.Matrix(scale, scale)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)


def render_page_qt_pil(doc: Any, page_idx: int, scale: float = 2.0) -> Image.Image:
    """Render a PDF page via PySide6.QtPdf to an opaque white RGB PIL.Image."""
    pt_size = doc.pagePointSize(page_idx)
    w_px = max(200, int(round(pt_size.width() * scale)))
    h_px = max(150, int(round(pt_size.height() * scale)))
    qimg = doc.render(page_idx, QSize(w_px, h_px))
    qimg = qimg.convertToFormat(QImage.Format_RGBA8888)
    ptr = qimg.constBits()
    arr = np.frombuffer(ptr, dtype=np.uint8).reshape((qimg.height(), qimg.bytesPerLine()))
    arr = arr[:, : qimg.width() * 4].reshape((qimg.height(), qimg.width(), 4))
    rgba = Image.fromarray(arr, mode="RGBA")
    bg = Image.new("RGB", rgba.size, (255, 255, 255))
    bg.paste(rgba, mask=rgba.split()[3])
    return bg


def smart_crop_slide(img: Image.Image, max_width_px: int = 1600) -> Tuple[Image.Image, str]:
    """
    Auto-detect dark vs light slide background, strip template margins/headers,
    crop tightly around meaningful content with clean padding, and cap width.
    """
    if np is None:
        return cap_image_width(trim_near_white(img), max_width_px=max_width_px), "light"

    arr = np.asarray(img, dtype=np.uint8)
    h, w, _ = arr.shape
    luma = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]

    samples = np.concatenate([
        luma[int(h * 0.78):int(h * 0.94), :int(w * 0.08)].ravel(),
        luma[int(h * 0.78):int(h * 0.94), int(w * 0.92):].ravel(),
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
    top_band_limit = int(h * 0.09)
    blank_rows = np.where(row_density[:top_band_limit + 10] < 0.02)[0]
    if blank_rows.size > 0 and blank_rows[-1] >= int(h * 0.02):
        for r in range(int(h * 0.03), top_band_limit + 8):
            if row_density[r] < 0.015:
                top_cut = r

    active = mask.copy()
    if top_cut > 0:
        active[:top_cut, :] = False

    bot_band = int(h * 0.97)
    if row_density[bot_band:].max() < 0.05:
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


def make_strip(
    img_paths: List[Path],
    out_path: Path,
    labels: Optional[List[str]] = None,
    max_cols: int = 3,
    cell_w: int = 560,
) -> Path:
    """Stitch ordered key animation frames horizontally / in compact grid with step badges."""
    imgs = [Image.open(p).convert("RGB") for p in img_paths]
    cols = min(max_cols, max(1, len(imgs)))
    rows = (len(imgs) + cols - 1) // cols
    gap = 16
    pad = 18
    head_h = 34
    cell_h = max(int(cell_w * 0.62), max(int(im.height * (cell_w / im.width)) for im in imgs))
    cell_h = min(cell_h, 520)

    canvas_w = pad * 2 + cols * cell_w + (cols - 1) * gap
    canvas_h = pad * 2 + rows * (cell_h + head_h) + (rows - 1) * gap
    canvas = Image.new("RGB", (canvas_w, canvas_h), (248, 250, 252))
    draw = ImageDraw.Draw(canvas)
    font = load_pil_font(18)

    for idx, im in enumerate(imgs):
        r, c = divmod(idx, cols)
        x0 = pad + c * (cell_w + gap)
        y0 = pad + r * (cell_h + head_h + gap)
        draw.rectangle([x0, y0, x0 + cell_w, y0 + head_h], fill=(15, 118, 110))
        lbl = labels[idx] if labels and idx < len(labels) else f"Step {idx + 1}: {img_paths[idx].stem}"
        draw.text((x0 + 10, y0 + 6), lbl[:52], fill=(255, 255, 255), font=font)

        scale = min((cell_w - 8) / im.width, (cell_h - 8) / im.height)
        nw, nh = max(1, int(im.width * scale)), max(1, int(im.height * scale))
        resized = im.resize((nw, nh), Image.Resampling.LANCZOS)
        draw.rectangle([x0, y0 + head_h, x0 + cell_w, y0 + head_h + cell_h], fill=(255, 255, 255), outline=(203, 213, 225))
        px = x0 + (cell_w - nw) // 2
        py = y0 + head_h + (cell_h - nh) // 2
        canvas.paste(resized, (px, py))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path, format="PNG", optimize=True)
    return out_path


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
    is_3x3 = (cols >= 3 or rows >= 3)
    font = load_pil_font(16 if is_3x3 else 18)
    header_h = 30 if is_3x3 else 34
    per_sheet = cols * rows
    sheet_paths: List[Path] = []
    gap = 18
    pad = 20
    fmt = img_format.lower()
    ext = "jpg" if fmt == "jpg" else "png"

    for s_idx in range(0, len(items), per_sheet):
        chunk = items[s_idx : s_idx + per_sheet]
        cw = pad * 2 + cols * cell_w + (cols - 1) * gap
        ch = pad * 2 + rows * (cell_h + header_h) + (rows - 1) * gap
        canvas = Image.new("RGB", (cw, ch), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)

        for i, (img_path, label) in enumerate(chunk):
            r, c = divmod(i, cols)
            x0 = pad + c * (cell_w + gap)
            y0 = pad + r * (cell_h + header_h + gap)
            draw.rectangle([x0, y0, x0 + cell_w, y0 + header_h], fill=(30, 41, 59))
            draw.text((x0 + 10, y0 + 5), label[: (64 if is_3x3 else 88)], fill=(255, 255, 255), font=font)
            draw.rectangle(
                [x0, y0 + header_h, x0 + cell_w, y0 + header_h + cell_h],
                fill=(255, 255, 255),
                outline=(148, 163, 184),
            )
            try:
                im = Image.open(img_path).convert("RGB")
                sc = min((cell_w - 10) / im.width, (cell_h - 10) / im.height)
                nw, nh = max(1, int(im.width * sc)), max(1, int(im.height * sc))
                im = im.resize((nw, nh), Image.Resampling.LANCZOS)
                canvas.paste(im, (x0 + (cell_w - nw) // 2, y0 + header_h + (cell_h - nh) // 2))
            except Exception as exc:
                draw.text((x0 + 20, y0 + header_h + 20), f"Load Error: {exc}", fill=(220, 38, 38), font=font)

        sheet_num = s_idx // per_sheet + 1
        sp = out_dir / f"{prefix}_sheet_{sheet_num:02d}.{ext}"
        if fmt == "jpg":
            canvas.save(sp, format="JPEG", quality=85, optimize=True)
        else:
            canvas.save(sp, format="PNG", optimize=True)
        sheet_paths.append(sp)
    return sheet_paths


def split_chapter_into_shards(
    raw_docs: List[Dict[str, Any]],
    max_pdfs: int = 4,
    max_pages: int = 60,
) -> List[List[Dict[str, Any]]]:
    """Greedily group consecutive PDFs into shards bounded by max_pdfs and max_pages."""
    if not raw_docs:
        return []
    max_pdfs = max(1, int(max_pdfs))
    max_pages = max(1, int(max_pages))
    shards: List[List[Dict[str, Any]]] = []
    cur: List[Dict[str, Any]] = []
    cur_pages = 0
    for doc in raw_docs:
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


def _rel_to_workspace(p: Path, workspace: Path) -> str:
    try:
        return p.relative_to(workspace).as_posix()
    except ValueError:
        return p.as_posix()


def build_compact_shard_text(
    shard_docs: List[Dict[str, Any]],
    workspace: Path,
) -> Tuple[str, int]:
    """Build ultra-compact plain text for a shard with animation-build prefix folding."""
    out_lines: List[str] = []
    anim_folded = 0

    for doc in shard_docs:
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
                lines_next = [ln.strip() for ln in (next_slide.get("text") or "").splitlines() if ln.strip()]
                figs_next = set(next_slide.get("extracted_figures") or [])
                set_i = set(lines_i)
                set_next = set(lines_next)
                if set_i and set_i < set_next and (not figs_i or set(figs_i).issubset(figs_next)):
                    out_lines.append(f"[P{p_no}] (动画展开，完整见P{next_p_no})")
                    anim_folded += 1
                    continue

            norm_text = "\n".join(lines_i)
            out_lines.append(f"[P{p_no}] {norm_text}" if norm_text else f"[P{p_no}]")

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
            if figs_i:
                fig_parts: List[str] = []
                for fig_rel in figs_i:
                    fp = workspace / fig_rel
                    if fp.exists():
                        try:
                            with Image.open(fp) as im:
                                fig_parts.append(f"{fig_rel} ({im.width}x{im.height})")
                            continue
                        except Exception:
                            pass
                    fig_parts.append(fig_rel)
                out_lines.append(f"!FIG: {', '.join(fig_parts)}")
        out_lines.append("")

    return "\n".join(out_lines).rstrip() + "\n", anim_folded


def load_build_state(meta_dir: Path) -> Dict[str, Any]:
    state_file = meta_dir / "build_state.json"
    if state_file.exists():
        try:
            return json.loads(state_file.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"updated_at": now_iso(), "prep": {}, "validation": {}, "compiled": {}}


def save_build_state(meta_dir: Path, state: Dict[str, Any]) -> None:
    meta_dir.mkdir(parents=True, exist_ok=True)
    state["updated_at"] = now_iso()
    (meta_dir / "build_state.json").write_text(
        json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8"
    )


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
) -> List[Dict[str, Any]]:
    doc = fitz.open(str(pdf_path))
    total_pages = len(doc)

    # Pass 1: Identify repeated template image xrefs (>=3 pages) and repeated header/footer text lines
    xref_pages: Dict[int, Set[int]] = {}
    line_pages: Dict[str, Set[int]] = {}
    for p_idx in range(total_pages):
        pg = doc[p_idx]
        ph = max(1.0, float(pg.rect.height))
        for img_rec in pg.get_images(full=True):
            xref_pages.setdefault(int(img_rec[0]), set()).add(p_idx + 1)
        td = pg.get_text("dict")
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

    repeated_xrefs = {x for x, pgs in xref_pages.items() if len(pgs) >= 3}
    repeated_lines = {t for t, pgs in line_pages.items() if len(pgs) >= max(3, int(total_pages * 0.25))}

    pages_data: List[Dict[str, Any]] = []
    for p_idx in range(total_pages):
        p_no = p_idx + 1
        page = doc[p_idx]
        ph = max(1.0, float(page.rect.height))
        underline_segs = collect_underline_segments(page)

        lines_out: List[str] = []
        red_spans: List[str] = []
        bold_spans: List[str] = []
        underline_spans: List[str] = []
        body_chars_total = 0
        body_chars_bold = 0

        text_dict = page.get_text("dict")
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
                    in_title_or_header = (font_size >= 20.0) or (len(raw_bbox) == 4 and bbox[1] < ph * 0.16)
                    in_body_band = (font_size < 20.0) and (len(raw_bbox) == 4 and ph * 0.16 <= bbox[1] <= ph * 0.90)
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
                if joined and joined not in repeated_lines:
                    lines_out.append(joined)

        if body_chars_total >= 30 and (body_chars_bold / body_chars_total) > 0.60:
            bold_spans = []

        full_text = "\n".join(lines_out).strip()
        text_char_count = len("".join(full_text.split()))

        # Detect meaningful embedded raster images first (preferred: clean cropped local figures)
        extracted_figs: List[str] = []
        seen_xrefs_on_page: Set[int] = set()
        img_infos = page.get_image_info(xrefs=True)
        fig_seq = 0
        for info in img_infos:
            xref = int(info.get("xref", 0) or 0)
            if xref in seen_xrefs_on_page:
                continue
            cropped_im = is_meaningful_embedded_image(doc, page, info, repeated_xrefs)
            if cropped_im is None:
                continue
            seen_xrefs_on_page.add(xref)
            fig_seq += 1
            out_fig = ch_assets_dir / f"{slug}_p{p_no:03d}_fig{fig_seq}.png"
            cropped_im.save(out_fig, format="PNG", optimize=True)
            rel_fig = out_fig.relative_to(workspace).as_posix()
            extracted_figs.append(rel_fig)
            ch_curated_rel.append(rel_fig)
            review_inputs.append((out_fig, f"{rel_fig} ({rel_file} P{p_no} 局部图{fig_seq})"))

        figure_kind = "embedded_crop" if extracted_figs else "none"
        has_visual = bool(extracted_figs)
        slide_rel_png = ""
        theme = "light"
        img_size = [0, 0]

        need_full_slide = (assets_mode == "all")
        is_vec_page = (not extracted_figs) and looks_like_vector_diagram_page(page, text_char_count)
        if is_vec_page:
            has_visual = True
            figure_kind = "vector_slide"
            need_full_slide = True

        if need_full_slide:
            pil_img = render_page_fitz_pil(page, scale=scale)
            cropped_slide, theme = smart_crop_slide(pil_img)
            out_png = ch_assets_dir / f"{slug}_p{p_no:03d}.png"
            cropped_slide.save(out_png, format="PNG", optimize=True)
            slide_rel_png = out_png.relative_to(workspace).as_posix()
            img_size = [cropped_slide.width, cropped_slide.height]
            ch_slides_rel.append(slide_rel_png)
            page_img_lookup[(rel_file, p_no)] = out_png
            page_img_lookup[(pdf_path.name, p_no)] = out_png
            if is_vec_page:
                extracted_figs.append(slide_rel_png)
                ch_curated_rel.append(slide_rel_png)
                review_inputs.append((out_png, f"{slide_rel_png} ({rel_file} P{p_no} 矢量图示页)"))
            elif assets_mode == "all" and not extracted_figs:
                review_inputs.append((out_png, f"{slide_rel_png} ({rel_file} P{p_no})"))

        if extracted_figs and img_size == [0, 0]:
            try:
                with Image.open(workspace / extracted_figs[0]) as im0:
                    img_size = [im0.width, im0.height]
            except Exception:
                pass

        pages_data.append({
            "page": p_no,
            "image": extracted_figs[0] if extracted_figs else slide_rel_png,
            "extracted_figures": extracted_figs,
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
        cropped.save(out_png, format="PNG", optimize=True)
        rel_png = out_png.relative_to(workspace).as_posix()
        ch_slides_rel.append(rel_png)
        ch_curated_rel.append(rel_png)
        page_img_lookup[(rel_file, p_no)] = out_png
        page_img_lookup[(pdf_path.name, p_no)] = out_png
        review_inputs.append((out_png, f"{rel_png} ({rel_file} P{p_no})"))
        pages_data.append({
            "page": p_no,
            "image": rel_png,
            "extracted_figures": [rel_png],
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


def main() -> int:
    parser = argparse.ArgumentParser(description="Preprocess course PDF slides into curated figures, emphasis cues & text JSON.")
    parser.add_argument("--workspace", default=".", help="Workspace root directory containing PDF slides.")
    parser.add_argument("--meta-dir", default="", help="Temp metadata output dir (default: <workspace>/.tmp/notes_build).")
    parser.add_argument("--assets-dir", default="", help="Extracted assets dir (default: <workspace>/assets).")
    parser.add_argument("--pattern", default="*.pdf", help="Filename glob filter for PDF discovery.")
    parser.add_argument("--recursive", action="store_true", default=True, help="Search subdirectories recursively.")
    parser.add_argument("--no-recursive", action="store_false", dest="recursive", help="Disable recursive search.")
    parser.add_argument("--index-only", action="store_true", help="Scan inventory and page counts only without extracting images.")
    parser.add_argument("--chapters", default="", help="Optional chapter filter e.g. '1,2,4' or '1-3'.")
    parser.add_argument("--scale", type=float, default=2.0, help="PDF render DPI scale factor (default 2.0).")
    parser.add_argument(
        "--assets-mode",
        choices=("curated", "all"),
        default="curated",
        help="curated (v4 default): extract only meaningful embedded/vector figures; all: crop every slide.",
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
    parser.add_argument("--force", action="store_true", help="Re-extract chapters even if already cached in build_state.")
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

    pdf_files, ppt_files = discover_source_files(workspace, args.pattern, args.recursive)
    if ppt_files and not pdf_files:
        print("[NOTICE] 未发现 PDF 课件，但检测到以下 .ppt/.pptx 文件：")
        for pp in ppt_files[:20]:
            print(f"  - {pp.relative_to(workspace)}")
        print("建议先批量导出为 PDF 后重新运行 prep_slides.py（可调用本机 PowerPoint/WPS 批量另存为 PDF）。")
        return 2
    if ppt_files and pdf_files:
        print(f"[INFO] 发现 {len(pdf_files)} 份 PDF 课件（另有 {len(ppt_files)} 份 .ppt/.pptx 文件，本次以 PDF 为主）。")

    if not pdf_files:
        print(f"[ERROR] 在 {workspace} 未找到任何可用的 PDF 课件。")
        return 1

    if fitz is None and not _QT_AVAILABLE:
        print("[ERROR] 当前环境既缺少 PyMuPDF (fitz) 也缺少 PySide6，请先安装 pymupdf 或使用含依赖的解释器。")
        return 1

    engine_name = "PyMuPDF (fitz)" if fitz is not None else "PySide6.QtPdf"
    print(f"[INFO] PDF 解析引擎：{engine_name}｜配图提取模式：{args.assets_mode}")

    inventory_items: List[Dict[str, Any]] = []
    grouped_pdfs: Dict[int, List[Dict[str, Any]]] = {}
    total_pages = 0

    for idx, pdf_path in enumerate(pdf_files, 1):
        rel = pdf_path.relative_to(workspace).as_posix()
        ch_num = infer_chapter_num(rel, fallback=1 if len(pdf_files) == 1 else idx)
        page_cnt, first_line, status = _scan_pdf_meta(pdf_path)

        item = {
            "chapter_num": ch_num,
            "file": rel,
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
        "total_pdfs": len(pdf_files),
        "total_pages": total_pages,
        "chapters": {str(k): v for k, v in sorted(grouped_pdfs.items())},
        "files": inventory_items,
    }
    meta_dir.mkdir(parents=True, exist_ok=True)
    (meta_dir / "inventory_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    state = load_build_state(meta_dir)
    state.setdefault("prep", {})["inventory"] = str(meta_dir / "inventory_summary.json")
    state["prep"]["total_pdfs"] = len(pdf_files)
    state["prep"]["total_pages"] = total_pages
    state["prep"]["assets_mode"] = args.assets_mode
    save_build_state(meta_dir, state)

    print(f"=== 课件目录扫描完成：共 {len(pdf_files)} 份 PDF，合计 {total_pages} 页，归为 {len(grouped_pdfs)} 章 ===")
    for ch_num, items in sorted(grouped_pdfs.items()):
        ch_pages = sum(x["pages"] for x in items)
        print(f"  第 {ch_num:02d} 章: {len(items)} 份课件, {ch_pages} 页 -> {[x['file'] for x in items]}")

    if args.index_only:
        print(f"[INDEX-ONLY] 索引已写入: {meta_dir / 'inventory_summary.json'}")
        return 0

    anim_cfg: Dict[str, Any] = {}
    if args.anim_config and Path(args.anim_config).exists():
        anim_cfg = json.loads(Path(args.anim_config).read_text(encoding="utf-8"))

    manifest_path = meta_dir / "extracted_assets_manifest.json"
    if manifest_path.exists():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            manifest = {"chapters": {}}
    else:
        manifest = {"chapters": {}}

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
        raw_out = raw_slides_dir / f"ch{ch_key}.json"
        cached_ch = state.get("prep", {}).get("chapters", {}).get(str(ch_num), {})
        if (
            not args.force
            and cached_ch
            and cached_ch.get("assets_mode") == args.assets_mode
            and raw_out.exists()
            and str(ch_num) in shards_manifest.get("chapters", {})
        ):
            print(f"[SKIP] 第 {ch_num:02d} 章已预处理（如需重跑请加 --force）。")
            continue

        ch_assets_dir = assets_dir / f"ch{ch_key}"
        ch_assets_dir.mkdir(parents=True, exist_ok=True)

        ch_slides_rel: List[str] = []
        ch_curated_rel: List[str] = []
        ch_strips_rel: List[str] = []
        review_inputs: List[Tuple[Path, str]] = []
        doc_review_inputs: Dict[str, List[Tuple[Path, str]]] = {}
        strip_review_inputs: List[Tuple[Path, str]] = []
        raw_docs: List[Dict[str, Any]] = []
        page_img_lookup: Dict[Tuple[str, int], Path] = {}
        ch_total_pages = 0
        cand_visual_pages: List[int] = []

        for item in items:
            pdf_path = workspace / item["file"]
            slug = make_safe_slug(pdf_path.stem)
            per_doc_rev: List[Tuple[Path, str]] = []
            if fitz is not None:
                pages_data = _extract_pdf_with_fitz(
                    pdf_path,
                    item["file"],
                    slug,
                    ch_assets_dir,
                    workspace,
                    args.scale,
                    args.assets_mode,
                    ch_slides_rel,
                    ch_curated_rel,
                    page_img_lookup,
                    per_doc_rev,
                )
            else:
                pages_data = _extract_pdf_with_qt(
                    pdf_path,
                    item["file"],
                    slug,
                    ch_assets_dir,
                    workspace,
                    args.scale,
                    ch_slides_rel,
                    ch_curated_rel,
                    page_img_lookup,
                    per_doc_rev,
                )
            doc_review_inputs[item["file"]] = per_doc_rev
            review_inputs.extend(per_doc_rev)
            ch_total_pages += len(pages_data)
            cand_visual_pages.extend(p["page"] for p in pages_data if p.get("has_visual_figure"))
            raw_docs.append({
                "file": item["file"],
                "pages": len(pages_data),
                "slides": pages_data,
            })

        # Optional animation sequence strips
        for idx_st, spec in enumerate(anim_cfg.get(ch_key, anim_cfg.get(str(ch_num), [])), 1):
            src_name = spec.get("file", "")
            page_list = spec.get("pages", [])
            strip_name = spec.get("name", f"ch{ch_key}_strip_{idx_st:02d}.png")
            picked: List[Path] = []
            lbls: List[str] = []
            for p_no in page_list:
                found = page_img_lookup.get((src_name, int(p_no)))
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
            shard_entries.append({
                "shard_id": shard_id,
                "chapter_num": ch_num,
                "files": [d["file"] for d in shard_docs],
                "pages": sum(int(d.get("pages", 0)) for d in shard_docs),
                "figure_count": shard_fig_count,
                "text_file": _rel_to_workspace(shard_txt_path, workspace),
                "review_sheets": [_rel_to_workspace(s, workspace) for s in shard_sheets],
                "anim_folded_pages": anim_folded,
                "text_bytes": text_bytes,
            })

        shards_manifest["chapters"][str(ch_num)] = {
            "chapter_num": ch_num,
            "total_pages": ch_total_pages,
            "shard_count": len(shard_entries),
            "shards": shard_entries,
        }

        raw_out.write_text(
            json.dumps(
                {
                    "chapter_num": ch_num,
                    "generated_at": now_iso(),
                    "assets_mode": args.assets_mode,
                    "total_pages": ch_total_pages,
                    "candidate_visual_pages": sorted(set(cand_visual_pages)),
                    "files": raw_docs,
                },
                ensure_ascii=False,
                separators=(",", ":"),
            ),
            encoding="utf-8",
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
    shards_manifest_path.write_text(
        json.dumps(shards_manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    manifest["generated_at"] = now_iso()
    manifest["assets_mode"] = args.assets_mode
    manifest["shards_manifest"] = _rel_to_workspace(shards_manifest_path, workspace)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    state.setdefault("prep", {})["shards_manifest"] = _rel_to_workspace(shards_manifest_path, workspace)
    save_build_state(meta_dir, state)
    print(f"[OK] 资源清单已更新: {manifest_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
