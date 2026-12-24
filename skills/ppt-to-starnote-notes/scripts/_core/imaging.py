#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-platform PIL font discovery, fast C-level image complexity probing,
trimming/resizing, strip stitching, and parallel contact sheet generation.
"""

from __future__ import annotations

import os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from PIL import Image, ImageChops, ImageDraw, ImageFont

CROSS_PLATFORM_CJK_FONTS: Tuple[str, ...] = (
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
    r"C:\Windows\Fonts\arial.ttf",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)

_QUANT_LUT = [v & 0xE0 for v in range(256)] * 3


def find_cjk_font_path(prefer_bold: bool = False) -> Optional[Path]:
    order = CROSS_PLATFORM_CJK_FONTS
    if not prefer_bold:
        order = (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc") + tuple(
            f for f in CROSS_PLATFORM_CJK_FONTS if f not in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc")
        )
    for fp in order:
        if os.path.exists(fp):
            return Path(fp)
    return None


def load_pil_font(size: int = 20, prefer_bold: bool = True) -> ImageFont.ImageFont:
    fp = find_cjk_font_path(prefer_bold=prefer_bold)
    for cand in (([str(fp)] if fp else []) + list(CROSS_PLATFORM_CJK_FONTS)):
        if os.path.exists(cand):
            try:
                return ImageFont.truetype(cand, max(8, int(size)))
            except (OSError, ValueError):
                pass
    return ImageFont.load_default()


def image_color_complexity(pil_img: Image.Image) -> Tuple[float, int]:
    """Fast C-level complexity probe returning (near_white_ratio, quantized_color_count)."""
    small = pil_img.convert("RGB").resize((48, 48), Image.Resampling.NEAREST)
    colors = small.point(_QUANT_LUT).getcolors(maxcolors=4096) or []
    total = 48 * 48
    light = sum(cnt for cnt, (r, g, b) in colors if r >= 224 and g >= 224 and b >= 224) / total
    return round(light, 2), len(colors)


def trim_near_white(pil_img: Image.Image, pad: int = 8, thresh: int = 246) -> Image.Image:
    rgb = pil_img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    bbox = ImageChops.difference(rgb, bg).convert("L").point(lambda p: 255 if p > (255 - thresh) else 0).getbbox()
    if not bbox:
        return rgb
    return rgb.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad), min(rgb.width, bbox[2] + pad), min(rgb.height, bbox[3] + pad)))


def cap_image_width(pil_img: Image.Image, max_width_px: int = 1500) -> Image.Image:
    max_w = max(1, int(max_width_px))
    if pil_img.width > max_w:
        return pil_img.resize((max_w, max(1, int(round(pil_img.height * (max_w / float(pil_img.width)))))), Image.Resampling.LANCZOS)
    return pil_img


def _save_pil_by_ext(img: Image.Image, target: Path, quality: int = 85) -> None:
    ext = target.suffix.lower()
    if ext in (".jpg", ".jpeg"):
        img.convert("RGB").save(target, format="JPEG", quality=quality, optimize=True)
    elif ext == ".webp":
        img.convert("RGB").save(target, format="WEBP", quality=quality)
    else:
        img.save(target, format="PNG", compress_level=1)


def make_strip(
    img_paths: Sequence[Path],
    out_path: Path,
    labels: Optional[Sequence[str]] = None,
    max_cols: int = 3,
    cell_w: int = 560,
) -> Path:
    imgs: List[Image.Image] = []
    valid_labels: List[str] = []
    for idx, p in enumerate(img_paths):
        with Image.open(p) as raw:
            imgs.append(raw.convert("RGB"))
        valid_labels.append(labels[idx] if labels and idx < len(labels) else f"Step {idx + 1}: {p.stem}")
    if not imgs:
        raise ValueError("make_strip 需要至少 1 张有效图片")

    cols = min(max(1, int(max_cols)), len(imgs))
    rows = (len(imgs) + cols - 1) // cols
    gap, pad, head_h = 16, 18, 34
    cell_h = min(520, max(int(cell_w * 0.62), max(int(im.height * (cell_w / max(1, im.width))) for im in imgs)))
    canvas = Image.new("RGB", (pad * 2 + cols * cell_w + (cols - 1) * gap, pad * 2 + rows * (cell_h + head_h) + (rows - 1) * gap), (248, 250, 252))
    draw = ImageDraw.Draw(canvas)
    font = load_pil_font(18)

    for idx, im in enumerate(imgs):
        r, c = divmod(idx, cols)
        x0, y0 = pad + c * (cell_w + gap), pad + r * (cell_h + head_h + gap)
        draw.rectangle([x0, y0, x0 + cell_w, y0 + head_h], fill=(15, 118, 110))
        draw.text((x0 + 10, y0 + 6), valid_labels[idx][:52], fill=(255, 255, 255), font=font)
        sc = min((cell_w - 8) / max(1, im.width), (cell_h - 8) / max(1, im.height))
        resized = im.resize((max(1, int(im.width * sc)), max(1, int(im.height * sc))), Image.Resampling.LANCZOS)
        draw.rectangle([x0, y0 + head_h, x0 + cell_w, y0 + head_h + cell_h], fill=(255, 255, 255), outline=(203, 213, 225))
        canvas.paste(resized, (x0 + (cell_w - resized.width) // 2, y0 + head_h + (cell_h - resized.height) // 2))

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
    if not items:
        return []
    cols = max(1, int(cols))
    rows_per_page = max(1, int(rows)) if rows is not None else (3 if cols >= 3 else 2)
    per_page = cols * rows_per_page
    font = load_pil_font(font_size)
    created: List[Path] = []
    total_pages = (len(items) + per_page - 1) // per_page

    def _load_thumb(entry: Tuple[Path, str]) -> Tuple[Optional[Image.Image], Optional[str]]:
        img_path, _ = entry
        if not img_path.exists():
            return None, None
        try:
            with Image.open(img_path) as raw:
                im = raw.convert("RGB")
                sc = min((cell_w - 10) / max(1, im.width), (cell_h - 10) / max(1, im.height))
                return im.resize((max(1, int(im.width * sc)), max(1, int(im.height * sc))), Image.Resampling.BILINEAR), None
        except Exception as exc:
            return None, str(exc)

    for page_idx, s_idx in enumerate(range(0, len(items), per_page), 1):
        chunk = items[s_idx : s_idx + per_page]
        r_cnt = max(1, ((len(chunk) + cols - 1) // cols) if shrink_last_sheet else rows_per_page)
        canvas = Image.new("RGB", (pad * 2 + cols * cell_w + (cols - 1) * gap, pad * 2 + r_cnt * (cell_h + header_h) + (r_cnt - 1) * gap), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)

        if len(chunk) >= 4:
            with ThreadPoolExecutor(max_workers=min(6, max(2, os.cpu_count() or 2), len(chunk))) as pool:
                thumbs = list(pool.map(_load_thumb, chunk))
        else:
            thumbs = [_load_thumb(e) for e in chunk]

        for i, ((_, label), (thumb, err_msg)) in enumerate(zip(chunk, thumbs)):
            r, c = divmod(i, cols)
            x0, y0 = pad + c * (cell_w + gap), pad + r * (cell_h + header_h + gap)
            draw.rectangle([x0, y0, x0 + cell_w, y0 + header_h], fill=header_fill)
            draw.text((x0 + 10, y0 + 5), str(label)[:label_limit], fill=(255, 255, 255), font=font)
            draw.rectangle([x0, y0 + header_h, x0 + cell_w, y0 + header_h + cell_h], fill=(255, 255, 255), outline=(148, 163, 184))
            if thumb is not None:
                canvas.paste(thumb, (x0 + (cell_w - thumb.width) // 2, y0 + header_h + (cell_h - thumb.height) // 2))
            elif err_msg is not None:
                draw.text((x0 + 16, y0 + header_h + 16), f"Load Error: {err_msg}", fill=(220, 38, 38), font=font)

        target = Path(out_targets_fn(page_idx, total_pages))
        target.parent.mkdir(parents=True, exist_ok=True)
        _save_pil_by_ext(canvas, target, quality=quality)
        created.append(target)
    return created
