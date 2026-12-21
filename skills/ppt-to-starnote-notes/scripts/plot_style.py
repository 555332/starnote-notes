#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified matplotlib plotting toolkit (legacy compatibility) for course ppt v5.

Built-in safeguards:
- Isolates MPLCONFIGDIR in a dedicated temp subdirectory before importing matplotlib.
- Cross-platform CJK + monospace font fallback with TrueType cmap glyph checking.
- East-Asian-width-aware CJK text wrapping (unicodedata.east_asian_width) with explicit
  overflow/truncation warnings written to stderr.
- Clipped rounded card headers, normal-vector curved arrow labels, and ZeroDivisionError guards.
- Format-aware save_fig() and safe `with Image.open(...)` make_check_sheet().
"""

from __future__ import annotations

import argparse
import math
import os
import sys
import tempfile
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

# Isolate matplotlib cache inside a dedicated subdirectory before importing matplotlib
_MPL_CACHE_DIR = Path(tempfile.gettempdir()) / "starnote_mplconfig"
_MPL_CACHE_DIR.mkdir(parents=True, exist_ok=True)
os.environ.setdefault("MPLCONFIGDIR", str(_MPL_CACHE_DIR))

import matplotlib  # noqa: E402
matplotlib.use("Agg")
from matplotlib import font_manager, ft2font  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch, Rectangle  # noqa: E402
from PIL import Image  # noqa: E402

from _core.imaging import _save_pil_by_ext, make_contact_sheets  # noqa: E402
from _core.state_io import setup_win32_utf8_stdio  # noqa: E402

setup_win32_utf8_stdio()

_CJK_FONT_CANDIDATES: Tuple[str, ...] = (
    "Microsoft YaHei",
    "PingFang SC",
    "Hiragino Sans GB",
    "Noto Sans CJK SC",
    "WenQuanYi Zen Hei",
    "SimHei",
    "Source Han Sans SC",
    "Arial Unicode MS",
    "DejaVu Sans",
)

_MONO_FONT_CANDIDATES: Tuple[str, ...] = (
    "Consolas",
    "Menlo",
    "DejaVu Sans Mono",
    "Liberation Mono",
    "Courier New",
)


def _configure_fonts() -> Optional[Set[int]]:
    """Select available cross-platform CJK/mono fonts and return primary CJK font cmap codepoints."""
    installed_by_name: Dict[str, str] = {}
    try:
        for entry in font_manager.fontManager.ttflist:
            if entry.name not in installed_by_name:
                installed_by_name[entry.name] = entry.fname
    except (OSError, ValueError, RuntimeError):
        pass

    avail_sans = [f for f in _CJK_FONT_CANDIDATES if f in installed_by_name]
    if not avail_sans:
        avail_sans = list(_CJK_FONT_CANDIDATES)
    elif "DejaVu Sans" not in avail_sans:
        avail_sans.append("DejaVu Sans")

    avail_mono = [f for f in _MONO_FONT_CANDIDATES if f in installed_by_name]
    if not avail_mono:
        avail_mono = list(_MONO_FONT_CANDIDATES)

    matplotlib.rcParams["font.sans-serif"] = avail_sans
    matplotlib.rcParams["font.monospace"] = avail_mono
    matplotlib.rcParams["axes.unicode_minus"] = False

    primary_fname = installed_by_name.get(avail_sans[0])
    if primary_fname and os.path.exists(primary_fname):
        try:
            ft = ft2font.FT2Font(primary_fname)
            return set(ft.get_charmap().keys())
        except Exception:
            return None
    return None


_PRIMARY_FONT_CMAP: Optional[Set[int]] = _configure_fonts()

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


def font_supports_char(ch: str) -> bool:
    """Return True if the active primary sans-serif font cmap includes `ch` (or cmap unavailable)."""
    if not ch or _PRIMARY_FONT_CMAP is None:
        return True
    return ord(ch[0]) in _PRIMARY_FONT_CMAP


def sanitize_text(text: str, warn: bool = True) -> str:
    """Replace glyphs unsupported by Microsoft YaHei / active CJK font so Matplotlib never draws tofu boxes."""
    if not text:
        return text
    found: List[str] = []
    out = text
    for bad, rep in GLYPH_REPLACEMENTS.items():
        if bad in out:
            # Always replace known YaHei-unsafe glyphs (or when primary font cmap lacks them)
            if _PRIMARY_FONT_CMAP is None or ord(bad) not in _PRIMARY_FONT_CMAP or True:
                found.append(f"{bad}->{rep}")
                out = out.replace(bad, rep)
    if found and warn:
        print(f"[plot_style WARN] Replaced CJK-font-unsupported glyphs: {', '.join(found)}", file=sys.stderr)
    return out


def char_display_width(ch: str) -> int:
    """Return 2 for East Asian Wide/Fullwidth characters (CJK), 1 otherwise."""
    if not ch:
        return 0
    return 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1


def text_display_width(text: str) -> int:
    return sum(char_display_width(c) for c in str(text))


def wrap_cjk_text(text: str, max_cols: int) -> List[str]:
    """
    Wrap text by visual column width using unicodedata.east_asian_width
    (CJK = 2 cols, ASCII = 1 col), preserving explicit newlines and ASCII words where possible.
    """
    limit = max(4, int(max_cols))
    result: List[str] = []
    for para in str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not para:
            result.append("")
            continue
        cur_chars: List[str] = []
        cur_w = 0
        i = 0
        n = len(para)
        while i < n:
            ch = para[i]
            # Keep contiguous ASCII word/token together if it fits on a fresh line
            if ch.isascii() and not ch.isspace():
                j = i
                while j < n and para[j].isascii() and not para[j].isspace():
                    j += 1
                word = para[i:j]
                ww = len(word)
                if cur_w + ww <= limit:
                    cur_chars.append(word)
                    cur_w += ww
                elif ww <= limit:
                    if cur_chars:
                        result.append("".join(cur_chars).rstrip())
                    cur_chars = [word]
                    cur_w = ww
                else:
                    # Oversized single ASCII token: hard-break across lines
                    for wc in word:
                        if cur_w + 1 > limit and cur_chars:
                            result.append("".join(cur_chars).rstrip())
                            cur_chars = []
                            cur_w = 0
                        cur_chars.append(wc)
                        cur_w += 1
                i = j
                continue

            cw = char_display_width(ch)
            if cur_w + cw > limit and cur_chars:
                result.append("".join(cur_chars).rstrip())
                cur_chars = []
                cur_w = 0
                if ch.isspace():
                    i += 1
                    continue
            cur_chars.append(ch)
            cur_w += cw
            i += 1
        if cur_chars:
            result.append("".join(cur_chars).rstrip())
    return result or [""]


def _wrap_lines(lines: Sequence[str], width_chars: int) -> List[str]:
    wrapped: List[str] = []
    for raw in lines:
        clean = sanitize_text(str(raw))
        if not clean:
            wrapped.append("")
            continue
        wrapped.extend(wrap_cjk_text(clean, max_cols=max(8, int(width_chars))))
    return wrapped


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
    Anti-overlap card primitive: renders a clipped rounded top header bar and anchors CJK-aware
    wrapped body text strictly below the header bar with explicit stderr overflow warnings.
    """
    hc = header_color or PALETTE["teal"]
    bg = bg_color or "#FFFFFF"
    bc = border_color or hc
    hh = min(header_h, h * 0.38)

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
    # Clip sharp top corners of the header bar strictly inside the rounded card boundary
    hdr.set_clip_path(outer)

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

    # Estimate safe wrap budget in ASCII columns (CJK counts as 2 cols)
    est_cols = max(8, int(w * 1.15))
    wrapped = _wrap_lines(lines, est_cols)
    if not wrapped:
        return outer

    body_top = y + h - hh - 1.4
    body_bot = y + 1.1
    avail_h = max(2.0, body_top - body_bot)
    min_step = 2.0
    step = min(3.4, max(min_step, avail_h / max(1, len(wrapped))))
    eff_size = body_size if step >= 2.6 else max(6.8, body_size * (step / 2.8))

    cur_y = body_top
    rendered = 0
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
        rendered += 1

    if rendered < len(wrapped):
        dropped = len(wrapped) - rendered
        print(
            f"[plot_style WARN] Card '{sanitize_text(title, warn=False)}' text overflow: "
            f"{dropped} of {len(wrapped)} line(s) truncated (increase card height h={h:.1f}).",
            file=sys.stderr,
        )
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
    """Draw a clean crisp comparison/field grid table with ZeroDivisionError guards and CJK wrapping."""
    n_cols = max(1, len(headers))
    if col_widths and len(col_widths) == n_cols:
        total_cw = sum(max(0.0, float(cw)) for cw in col_widths)
        if total_cw > 0.0:
            widths = [w * (max(0.0, float(cw)) / total_cw) for cw in col_widths]
        else:
            print("[plot_style WARN] draw_table_grid: sum(col_widths) <= 0, falling back to equal widths.", file=sys.stderr)
            widths = [w / n_cols] * n_cols
    else:
        widths = [w / n_cols] * n_cols

    n_rows = 1 + len(rows)
    row_h = h / max(1, n_rows)
    hc = header_color or PALETTE["teal"]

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

    for ri, row in enumerate(rows):
        ry = y + h - (ri + 2) * row_h
        fill = "#FFFFFF" if ri % 2 == 0 else PALETTE["surface_alt"]
        cur_x = x
        for ci in range(n_cols):
            cw = widths[ci]
            val = sanitize_text(str(row[ci])) if ci < len(row) else ""
            rect = Rectangle((cur_x, ry), cw, row_h, facecolor=fill, edgecolor=PALETTE["border"], lw=0.8, zorder=zorder)
            ax.add_patch(rect)
            wrap_cols = max(6, int(cw * 1.05))
            if val:
                cell_lines = wrap_cjk_text(val, max_cols=wrap_cols)
                if len(cell_lines) > 3:
                    print(
                        f"[plot_style WARN] Table cell ({ri}, {ci}) text overflow: "
                        f"truncated from {len(cell_lines)} to 3 lines.",
                        file=sys.stderr,
                    )
                    cell_lines = cell_lines[:3]
                txt = "\n".join(cell_lines)
            else:
                txt = ""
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
    """Draw a directional vector arrow with normal-vector curved pill label placement."""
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
        t = max(0.0, min(1.0, float(label_pos)))
        dx = x2 - x1
        dy = y2 - y1
        if rad != 0.0 and math.hypot(dx, dy) > 1e-6:
            # Exact Matplotlib Arc3 quadratic Bezier control point: P1 = mid + rad * (dy, -dx)
            cx = 0.5 * (x1 + x2) + rad * dy
            cy = 0.5 * (y1 + y2) - rad * dx
            omt = 1.0 - t
            mx = (omt * omt) * x1 + 2.0 * omt * t * cx + (t * t) * x2
            my = (omt * omt) * y1 + 2.0 * omt * t * cy + (t * t) * y2
        else:
            mx = x1 + dx * t
            my = y1 + dy * t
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
    """Save figure matching output extension and clamp maximum pixel width for raster outputs."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    ext = out.suffix.lower()
    fig.savefig(str(out), dpi=fig.dpi, facecolor=fig.get_facecolor())
    if close:
        plt.close(fig)

    if ext in (".svg", ".pdf", ".eps"):
        return out

    with Image.open(out) as raw:
        im = raw.convert("RGB")
        if max_width_px > 0 and im.width > max_width_px:
            nh = max(1, int(round(im.height * (max_width_px / float(im.width)))))
            im = im.resize((max_width_px, nh), Image.Resampling.LANCZOS)
        _save_pil_by_ext(im, out, quality=90)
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
    if not paths:
        return []
    safe_cols = max(1, int(cols))
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    items = [(p, p.name[:68]) for p in paths]
    rows_per_page = 3 if safe_cols >= 3 else 2

    def _target(page_no: int, total_pages: int) -> Path:
        if total_pages <= 1:
            return out
        return out.with_name(f"{out.stem}_{page_no:02d}{out.suffix or '.png'}")

    return make_contact_sheets(
        items,
        _target,
        cols=safe_cols,
        rows=rows_per_page,
        cell_w=cell_w,
        cell_h=cell_h,
        header_fill=(15, 118, 110),
        header_h=30,
        font_size=16,
        label_limit=68,
        gap=16,
        pad=18,
        quality=88,
        shrink_last_sheet=True,
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Legacy Matplotlib diagram toolkit & visual audit check-sheet builder for course ppt v5."
    )
    parser.add_argument("--check-sheet", nargs="+", metavar="IMG", default=[], help="Assemble listed images into a visual audit contact sheet.")
    parser.add_argument("--out", default="aux_audit.png", help="Output path for --check-sheet (default: aux_audit.png).")
    parser.add_argument("--cols", type=int, default=3, help="Grid columns for --check-sheet (default: 3).")
    args = parser.parse_args()
    if args.check_sheet:
        created = make_check_sheet(args.check_sheet, args.out, cols=args.cols)
        print(f"[OK] Generated {len(created)} check sheet(s): {[str(p) for p in created]}")
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
