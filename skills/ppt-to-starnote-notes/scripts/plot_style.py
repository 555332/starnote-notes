#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified matplotlib plotting toolkit for ppt-to-starnote-notes.

Built-in safeguards from production lessons:
- Sets MPLCONFIGDIR before importing matplotlib to prevent lock/permission failures.
- Configures Microsoft YaHei + SimHei + Consolas cleanly.
- Sanitizes glyphs missing in Microsoft YaHei (e.g. ↔ ⇒ ▶ ⇄) before rendering.
- Provides anti-overlap draw_card() and crisp draw_table_grid() primitives.
- Documents zorder=1 requirement on outer grouping draw_box() containers.
- Auto-caps output width at 1600px and provides make_check_sheet() for 3x3 visual audit.
"""

from __future__ import annotations

import os
import tempfile
import textwrap
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

os.environ.setdefault("MPLCONFIGDIR", tempfile.gettempdir())

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch, Rectangle
from PIL import Image, ImageDraw, ImageFont

# Configure Chinese + monospace fallback fonts globally
matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
matplotlib.rcParams["font.monospace"] = ["Consolas", "DejaVu Sans Mono"]
matplotlib.rcParams["axes.unicode_minus"] = False

PALETTE: Dict[str, str] = {
    "bg": "#FFFFFF",
    "surface": "#F8FAFC",
    "surface_alt": "#F1F5F9",
    "teal": "#0F766E",
    "teal_soft": "#F0FDFA",
    "teal_mid": "#CCFBF1",
    "indigo": "#4338CA",
    "indigo_soft": "#EEF2FF",
    "amber": "#B45309",
    "amber_soft": "#FFFBEB",
    "red": "#DC2626",
    "red_soft": "#FEF2F2",
    "green": "#15803D",
    "green_soft": "#F0FDF4",
    "text": "#1F2937",
    "muted": "#475569",
    "border": "#CBD5E1",
}

GLYPH_REPLACEMENTS: Dict[str, str] = {
    "\u2194": "<->",   # ↔
    "\u21d2": "=>",    # ⇒
    "\u21d0": "<=",    # ⇐
    "\u21d4": "<=>",   # ⇔
    "\u25b6": ">",     # ▶
    "\u25c0": "<",     # ◀
    "\u21c4": "<->",   # ⇄
    "\u27f6": "->",    # ⟶
    "\u27f5": "<-",    # ⟵
}


def sanitize_text(text: str, warn: bool = True) -> str:
    """Replace glyphs missing in Microsoft YaHei so Matplotlib never draws tofu boxes."""
    if not text:
        return text
    found: List[str] = []
    out = text
    for bad, rep in GLYPH_REPLACEMENTS.items():
        if bad in out:
            found.append(f"{bad}->{rep}")
            out = out.replace(bad, rep)
    if found and warn:
        print(f"[plot_style WARN] Replaced YaHei-unsupported glyphs: {', '.join(found)}")
    return out


def init_canvas(
    figsize: Tuple[float, float] = (11.0, 6.8),
    title: str = "",
    subtitle: str = "",
    xlim: Tuple[float, float] = (0.0, 100.0),
    ylim: Tuple[float, float] = (0.0, 100.0),
    dpi: int = 160,
    bg_color: Optional[str] = None,
):
    """Initialize a crisp borderless diagram canvas with a clean top title banner."""
    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    bg = bg_color or PALETTE["bg"]
    fig.patch.set_facecolor(bg)
    ax.set_facecolor(bg)
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    ax.axis("off")

    top_pad = 0.96
    if title:
        fig.text(
            0.03,
            top_pad,
            sanitize_text(title),
            fontsize=14.5,
            fontweight="bold",
            color=PALETTE["text"],
            va="top",
            ha="left",
        )
        top_pad -= 0.048
    if subtitle:
        fig.text(
            0.03,
            top_pad,
            sanitize_text(subtitle),
            fontsize=10.0,
            color=PALETTE["muted"],
            va="top",
            ha="left",
        )
        top_pad -= 0.038

    ax.set_position([0.02, 0.03, 0.96, max(0.70, top_pad - 0.04)])
    return fig, ax


def draw_box(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str = "",
    bg_color: Optional[str] = None,
    border_color: Optional[str] = None,
    title_color: Optional[str] = None,
    lw: float = 1.4,
    radius: float = 1.2,
    linestyle: str = "-",
    zorder: int = 1,
    title_size: float = 10.5,
):
    """
    Draw a rounded box/container.
    NOTE: Outer grouping containers MUST keep zorder=1 (default) so child cards/arrows stay visible on top!
    """
    patch = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle=f"round,pad=0.0,rounding_size={radius}",
        facecolor=bg_color or PALETTE["surface"],
        edgecolor=border_color or PALETTE["border"],
        linewidth=lw,
        linestyle=linestyle,
        zorder=zorder,
    )
    ax.add_patch(patch)
    if title:
        ax.text(
            x + 1.4,
            y + h - 1.6,
            sanitize_text(title),
            fontsize=title_size,
            fontweight="bold",
            color=title_color or PALETTE["teal"],
            va="top",
            ha="left",
            zorder=zorder + 0.5,
        )
    return patch


def _wrap_lines(lines: Sequence[str], width_chars: int) -> List[str]:
    wrapped: List[str] = []
    for raw in lines:
        clean = sanitize_text(str(raw))
        if not clean:
            wrapped.append("")
            continue
        # Double visual width budget conservatively for mixed CJK/ASCII
        parts = textwrap.wrap(clean, width=max(8, width_chars)) or [""]
        wrapped.extend(parts)
    return wrapped


def draw_card(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    lines: Sequence[str],
    header_color: Optional[str] = None,
    bg_color: Optional[str] = None,
    border_color: Optional[str] = None,
    title_size: float = 10.0,
    body_size: float = 8.8,
    header_h: float = 5.6,
    zorder: int = 3,
):
    """
    Anti-overlap card primitive: renders a solid colored top header bar and anchors wrapped
    body text strictly below the header bar with automatic line-spacing compression if tight.
    """
    hc = header_color or PALETTE["teal"]
    bg = bg_color or "#FFFFFF"
    bc = border_color or hc
    hh = min(header_h, h * 0.38)

    # Card background & border
    outer = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.0,rounding_size=1.0",
        facecolor=bg,
        edgecolor=bc,
        linewidth=1.3,
        zorder=zorder,
    )
    ax.add_patch(outer)

    # Header bar (clipped clean rectangle flush at top inside card)
    hdr = Rectangle(
        (x, y + h - hh),
        w,
        hh,
        facecolor=hc,
        edgecolor=bc,
        linewidth=0.8,
        zorder=zorder + 0.2,
    )
    ax.add_patch(hdr)
    ax.text(
        x + w * 0.5,
        y + h - hh * 0.5,
        sanitize_text(title),
        fontsize=title_size,
        fontweight="bold",
        color="#FFFFFF",
        va="center",
        ha="center",
        zorder=zorder + 0.4,
    )

    # Estimate safe wrap width in ASCII-equivalent units from box width
    est_chars = max(10, int(w * 1.15))
    wrapped = _wrap_lines(lines, est_chars)
    if not wrapped:
        return outer

    body_top = y + h - hh - 1.4
    body_bot = y + 1.1
    avail_h = max(2.0, body_top - body_bot)
    step = min(3.4, avail_h / max(1, len(wrapped)))
    eff_size = body_size if step >= 2.6 else max(6.8, body_size * (step / 2.8))

    cur_y = body_top
    for ln in wrapped:
        if cur_y < body_bot:
            break
        ax.text(
            x + 1.3,
            cur_y,
            ln,
            fontsize=eff_size,
            color=PALETTE["text"],
            va="top",
            ha="left",
            zorder=zorder + 0.4,
        )
        cur_y -= step
    return outer


def draw_table_grid(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    header_color: Optional[str] = None,
    font_size: float = 8.6,
    zorder: int = 3,
):
    """Draw a clean crisp comparison/field grid table with alternating row shading."""
    n_cols = max(1, len(headers))
    if col_widths and len(col_widths) == n_cols:
        total_cw = sum(col_widths)
        widths = [w * (cw / total_cw) for cw in col_widths]
    else:
        widths = [w / n_cols] * n_cols

    n_rows = 1 + len(rows)
    row_h = h / max(1, n_rows)
    hc = header_color or PALETTE["teal"]

    # Header row
    cur_x = x
    top_y = y + h - row_h
    for ci, htxt in enumerate(headers):
        cw = widths[ci]
        rect = Rectangle((cur_x, top_y), cw, row_h, facecolor=hc, edgecolor="#FFFFFF", lw=1.0, zorder=zorder)
        ax.add_patch(rect)
        ax.text(
            cur_x + cw * 0.5,
            top_y + row_h * 0.5,
            sanitize_text(str(htxt)),
            fontsize=font_size + 0.4,
            fontweight="bold",
            color="#FFFFFF",
            va="center",
            ha="center",
            zorder=zorder + 0.3,
        )
        cur_x += cw

    # Data rows
    for ri, row in enumerate(rows):
        ry = y + h - (ri + 2) * row_h
        fill = "#FFFFFF" if ri % 2 == 0 else PALETTE["surface_alt"]
        cur_x = x
        for ci in range(n_cols):
            cw = widths[ci]
            val = sanitize_text(str(row[ci])) if ci < len(row) else ""
            rect = Rectangle((cur_x, ry), cw, row_h, facecolor=fill, edgecolor=PALETTE["border"], lw=0.8, zorder=zorder)
            ax.add_patch(rect)
            wrap_c = max(6, int(cw * 1.05))
            txt = "\n".join(textwrap.wrap(val, width=wrap_c)[:3]) if val else ""
            ax.text(
                cur_x + cw * 0.5,
                ry + row_h * 0.5,
                txt,
                fontsize=font_size,
                color=PALETTE["text"],
                va="center",
                ha="center",
                zorder=zorder + 0.3,
            )
            cur_x += cw


def draw_arrow(
    ax,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    label: str = "",
    color: Optional[str] = None,
    style: str = "->",
    rad: float = 0.0,
    lw: float = 1.6,
    label_pos: float = 0.5,
    zorder: int = 4,
):
    """Draw a directional vector arrow with optional centered pill label."""
    c = color or PALETTE["teal"]
    arr = FancyArrowPatch(
        (x1, y1),
        (x2, y2),
        arrowstyle=style,
        mutation_scale=13,
        linewidth=lw,
        color=c,
        connectionstyle=f"arc3,rad={rad}",
        zorder=zorder,
    )
    ax.add_patch(arr)
    if label:
        mx = x1 + (x2 - x1) * label_pos
        my = y1 + (y2 - y1) * label_pos
        if rad != 0.0:
            my += rad * 10.0
        ax.text(
            mx,
            my,
            sanitize_text(label),
            fontsize=8.3,
            color=c,
            fontweight="bold",
            va="center",
            ha="center",
            bbox=dict(boxstyle="round,pad=0.22", facecolor="#FFFFFF", edgecolor=c, lw=0.8),
            zorder=zorder + 0.4,
        )
    return arr


def draw_badge(
    ax,
    x: float,
    y: float,
    text: str,
    bg: Optional[str] = None,
    fg: str = "#FFFFFF",
    size: float = 8.4,
    zorder: int = 5,
):
    """Draw a compact pill badge at (x, y)."""
    ax.text(
        x,
        y,
        sanitize_text(text),
        fontsize=size,
        fontweight="bold",
        color=fg,
        va="center",
        ha="center",
        bbox=dict(boxstyle="round,pad=0.28", facecolor=bg or PALETTE["indigo"], edgecolor="none"),
        zorder=zorder,
    )


def save_fig(fig, path: str | Path, max_width_px: int = 1600, close: bool = True) -> Path:
    """Save figure to optimized PNG and clamp maximum pixel width."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out), dpi=fig.dpi, facecolor=fig.get_facecolor())
    if close:
        plt.close(fig)

    im = Image.open(out).convert("RGB")
    if im.width > max_width_px:
        nh = max(1, int(round(im.height * (max_width_px / im.width))))
        im = im.resize((max_width_px, nh), Image.Resampling.LANCZOS)
    im.save(out, format="PNG", optimize=True)
    return out


def make_check_sheet(
    image_paths: Sequence[str | Path],
    out_path: str | Path,
    cols: int = 3,
    cell_w: int = 620,
    cell_h: int = 400,
) -> List[Path]:
    """Assemble auxiliary diagrams into 3x3 (or custom col) visual audit sheets."""
    paths = [Path(p) for p in image_paths]
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    font = ImageFont.load_default()
    for fp in (r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\msyh.ttc"):
        if os.path.exists(fp):
            try:
                font = ImageFont.truetype(fp, 16)
                break
            except Exception:
                pass

    rows_per_page = 3 if cols >= 3 else 2
    per_page = cols * rows_per_page
    gap = 16
    pad = 18
    hdr_h = 30
    created: List[Path] = []

    for p_idx in range(0, len(paths), per_page):
        chunk = paths[p_idx : p_idx + per_page]
        r_cnt = (len(chunk) + cols - 1) // cols
        cw = pad * 2 + cols * cell_w + (cols - 1) * gap
        ch = pad * 2 + r_cnt * (cell_h + hdr_h) + (r_cnt - 1) * gap
        canvas = Image.new("RGB", (cw, ch), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)

        for idx, img_p in enumerate(chunk):
            r, c = divmod(idx, cols)
            x0 = pad + c * (cell_w + gap)
            y0 = pad + r * (cell_h + hdr_h + gap)
            draw.rectangle([x0, y0, x0 + cell_w, y0 + hdr_h], fill=(15, 118, 110))
            draw.text((x0 + 8, y0 + 5), img_p.name[:68], fill=(255, 255, 255), font=font)
            draw.rectangle(
                [x0, y0 + hdr_h, x0 + cell_w, y0 + hdr_h + cell_h],
                fill=(255, 255, 255),
                outline=(203, 213, 225),
            )
            if img_p.exists():
                im = Image.open(img_p).convert("RGB")
                sc = min((cell_w - 8) / im.width, (cell_h - 8) / im.height)
                nw, nh = max(1, int(im.width * sc)), max(1, int(im.height * sc))
                im = im.resize((nw, nh), Image.Resampling.LANCZOS)
                canvas.paste(im, (x0 + (cell_w - nw) // 2, y0 + hdr_h + (cell_h - nh) // 2))

        if len(paths) <= per_page:
            target = out
        else:
            page_no = p_idx // per_page + 1
            target = out.with_name(f"{out.stem}_{page_no:02d}{out.suffix}")
        canvas.save(target, format="PNG", optimize=True)
        created.append(target)
    return created
