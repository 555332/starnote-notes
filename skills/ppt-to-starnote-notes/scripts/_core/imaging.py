#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-platform PIL font discovery, image trimming/resizing, strip stitching,
and contact sheet generation (always using `with Image.open(...)`) for ppt-to-starnote-notes v4.5.
"""

from __future__ import annotations

import os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from PIL import Image, ImageChops, ImageDraw, ImageFont

CROSS_PLATFORM_CJK_FONTS: Tuple[str, ...] = (
    # Windows
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
    r"C:\Windows\Fonts\arial.ttf",
    # macOS
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    # Linux
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)


def find_cjk_font_path(prefer_bold: bool = False) -> Optional[Path]:
    """Return the first existing cross-platform CJK font file path, or None."""
    order = CROSS_PLATFORM_CJK_FONTS
    if not prefer_bold:
        # Prefer regular YaHei before bold YaHei for body/footer text
        order = (
            r"C:\Windows\Fonts\msyh.ttc",
            r"C:\Windows\Fonts\msyhbd.ttc",
        ) + tuple(f for f in CROSS_PLATFORM_CJK_FONTS if f not in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc"))
    for fp in order:
        if os.path.exists(fp):
            return Path(fp)
    return None


def load_pil_font(size: int = 20, prefer_bold: bool = True) -> ImageFont.ImageFont:
    """Load a cross-platform TrueType CJK font with graceful fallback to PIL default."""
    fp = find_cjk_font_path(prefer_bold=prefer_bold)
    if fp is not None:
        try:
            return ImageFont.truetype(str(fp), max(8, int(size)))
        except (OSError, ValueError):
            pass
    for cand in CROSS_PLATFORM_CJK_FONTS:
        if os.path.exists(cand):
            try:
                return ImageFont.truetype(cand, max(8, int(size)))
            except (OSError, ValueError):
                pass
    return ImageFont.load_default()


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
    max_w = max(1, int(max_width_px))
    if pil_img.width > max_w:
        new_h = max(1, int(round(pil_img.height * (max_w / float(pil_img.width)))))
        return pil_img.resize((max_w, new_h), Image.Resampling.LANCZOS)
    return pil_img


def _save_pil_by_ext(img: Image.Image, target: Path, quality: int = 85) -> None:
    ext = target.suffix.lower()
    if ext in (".jpg", ".jpeg"):
        img.convert("RGB").save(target, format="JPEG", quality=quality, optimize=True)
    elif ext == ".webp":
        img.convert("RGB").save(target, format="WEBP", quality=quality)
    else:
        img.save(target, format="PNG", optimize=True)


def make_strip(
    img_paths: Sequence[Path],
    out_path: Path,
    labels: Optional[Sequence[str]] = None,
    max_cols: int = 3,
    cell_w: int = 560,
) -> Path:
    """Stitch ordered key animation frames horizontally / in compact grid with step badges."""
    imgs: List[Image.Image] = []
    valid_paths: List[Path] = []
    valid_labels: List[str] = []
    for idx, p in enumerate(img_paths):
        with Image.open(p) as raw:
            imgs.append(raw.convert("RGB"))
        valid_paths.append(p)
        lbl = labels[idx] if labels and idx < len(labels) else f"Step {idx + 1}: {p.stem}"
        valid_labels.append(lbl)

    if not imgs:
        raise ValueError("make_strip 需要至少 1 张有效图片")

    cols = min(max(1, int(max_cols)), max(1, len(imgs)))
    rows = (len(imgs) + cols - 1) // cols
    gap = 16
    pad = 18
    head_h = 34
    cell_h = max(int(cell_w * 0.62), max(int(im.height * (cell_w / max(1, im.width))) for im in imgs))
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
        draw.text((x0 + 10, y0 + 6), valid_labels[idx][:52], fill=(255, 255, 255), font=font)

        scale = min((cell_w - 8) / max(1, im.width), (cell_h - 8) / max(1, im.height))
        nw, nh = max(1, int(im.width * scale)), max(1, int(im.height * scale))
        resized = im.resize((nw, nh), Image.Resampling.LANCZOS)
        draw.rectangle([x0, y0 + head_h, x0 + cell_w, y0 + head_h + cell_h], fill=(255, 255, 255), outline=(203, 213, 225))
        px = x0 + (cell_w - nw) // 2
        py = y0 + head_h + (cell_h - nh) // 2
        canvas.paste(resized, (px, py))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    _save_pil_by_ext(canvas, out_path, quality=88)
    return out_path


def make_contact_sheets(
    items: Sequence[Tuple[Path, str]],
    out_targets_fn,
    *,
    cols: int = 3,
    rows: Optional[int] = None,
    cell_w: int = 560,
    cell_h: int = 360,
    header_fill: Tuple[int, int, int] = (30, 41, 59),
    header_h: int = 30,
    font_size: int = 16,
    label_limit: int = 64,
    gap: int = 18,
    pad: int = 20,
    quality: int = 85,
    shrink_last_sheet: bool = False,
) -> List[Path]:
    """
    Unified contact-sheet builder used by both prep_slides.make_review_sheets and
    plot_style.make_check_sheet. Always opens images via `with Image.open(...)`.
    """
    if not items:
        return []
    cols = max(1, int(cols))
    rows_per_page = max(1, int(rows)) if rows is not None else (3 if cols >= 3 else 2)
    per_page = cols * rows_per_page
    font = load_pil_font(font_size)
    created: List[Path] = []
    total_pages = (len(items) + per_page - 1) // per_page

    for page_idx, s_idx in enumerate(range(0, len(items), per_page), 1):
        chunk = items[s_idx : s_idx + per_page]
        r_cnt = ((len(chunk) + cols - 1) // cols) if shrink_last_sheet else rows_per_page
        r_cnt = max(1, r_cnt)
        cw = pad * 2 + cols * cell_w + (cols - 1) * gap
        ch = pad * 2 + r_cnt * (cell_h + header_h) + (r_cnt - 1) * gap
        canvas = Image.new("RGB", (cw, ch), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)

        def _load_thumb(entry: Tuple[Path, str]) -> Tuple[Optional[Image.Image], Optional[str]]:
            img_path, _lbl = entry
            if not img_path.exists():
                return None, None
            try:
                with Image.open(img_path) as raw:
                    im = raw.convert("RGB")
                    sc = min((cell_w - 10) / max(1, im.width), (cell_h - 10) / max(1, im.height))
                    nw, nh = max(1, int(im.width * sc)), max(1, int(im.height * sc))
                    return im.resize((nw, nh), Image.Resampling.LANCZOS), None
            except Exception as exc:
                return None, str(exc)

        if len(chunk) >= 4:
            workers = min(6, max(2, os.cpu_count() or 2), len(chunk))
            with ThreadPoolExecutor(max_workers=workers) as pool:
                thumbs = list(pool.map(_load_thumb, chunk))
        else:
            thumbs = [_load_thumb(e) for e in chunk]

        for i, ((_img_path, label), (thumb, err_msg)) in enumerate(zip(chunk, thumbs)):
            r, c = divmod(i, cols)
            x0 = pad + c * (cell_w + gap)
            y0 = pad + r * (cell_h + header_h + gap)
            draw.rectangle([x0, y0, x0 + cell_w, y0 + header_h], fill=header_fill)
            draw.text((x0 + 10, y0 + 5), str(label)[:label_limit], fill=(255, 255, 255), font=font)
            draw.rectangle(
                [x0, y0 + header_h, x0 + cell_w, y0 + header_h + cell_h],
                fill=(255, 255, 255),
                outline=(148, 163, 184),
            )
            if thumb is not None:
                canvas.paste(
                    thumb,
                    (x0 + (cell_w - thumb.width) // 2, y0 + header_h + (cell_h - thumb.height) // 2),
                )
            elif err_msg is not None:
                draw.text((x0 + 16, y0 + header_h + 16), f"Load Error: {err_msg}", fill=(220, 38, 38), font=font)

        target = Path(out_targets_fn(page_idx, total_pages))
        target.parent.mkdir(parents=True, exist_ok=True)
        _save_pil_by_ext(canvas, target, quality=quality)
        created.append(target)
    return created
