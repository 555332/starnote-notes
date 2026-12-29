#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Legacy Matplotlib diagram helper & visual audit check-sheet builder for course ppt v6.5.
(New workflows prefer declarative inline `aux_figures[].svg_spec`.)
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

_CJK_FONTS = ("Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "WenQuanYi Zen Hei", "SimHei", "DejaVu Sans")
_MONO_FONTS = ("Consolas", "Menlo", "DejaVu Sans Mono", "Courier New")
PALETTE: Dict[str, str] = {
    "bg": "#FFFFFF", "surface": "#F8FAFC", "surface_alt": "#F1F5F9",
    "teal": "#0F766E", "teal_soft": "#F0FDFA", "indigo": "#4338CA",
    "amber": "#B45309", "red": "#DC2626", "green": "#15803D",
    "text": "#1F2937", "muted": "#475569", "border": "#CBD5E1",
}
GLYPH_REPLACEMENTS: Dict[str, str] = {
    "↔": "<->", "⇒": "=>", "⇐": "<=", "⇔": "<=>", "▶": ">", "◀": "<", "⇄": "<->", "⟶": "->", "⟵": "<-",
}


def _configure_fonts() -> Optional[Set[int]]:
    installed: Dict[str, str] = {}
    try:
        for e in font_manager.fontManager.ttflist:
            installed.setdefault(e.name, e.fname)
    except Exception:
        pass
    sans = [f for f in _CJK_FONTS if f in installed] or list(_CJK_FONTS)
    if "DejaVu Sans" not in sans:
        sans.append("DejaVu Sans")
    matplotlib.rcParams["font.sans-serif"] = sans
    matplotlib.rcParams["font.monospace"] = [f for f in _MONO_FONTS if f in installed] or list(_MONO_FONTS)
    matplotlib.rcParams["axes.unicode_minus"] = False
    fn = installed.get(sans[0])
    if fn and os.path.exists(fn):
        try:
            return set(ft2font.FT2Font(fn).get_charmap().keys())
        except Exception:
            return None
    return None


_PRIMARY_FONT_CMAP: Optional[Set[int]] = _configure_fonts()


def font_supports_char(ch: str) -> bool:
    return (not ch or _PRIMARY_FONT_CMAP is None) or (ord(ch[0]) in _PRIMARY_FONT_CMAP)


def sanitize_text(text: str, warn: bool = True) -> str:
    if not text:
        return text
    found, out = [], text
    for bad, rep in GLYPH_REPLACEMENTS.items():
        if bad in out:
            found.append(f"{bad}->{rep}")
            out = out.replace(bad, rep)
    if found and warn:
        print(f"[plot_style WARN] Replaced CJK-font-unsupported glyphs: {', '.join(found)}", file=sys.stderr)
    return out


def char_display_width(ch: str) -> int:
    return 0 if not ch else (2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1)


def text_display_width(text: str) -> int:
    return sum(char_display_width(c) for c in str(text))


def wrap_cjk_text(text: str, max_cols: int) -> List[str]:
    limit, result = max(4, int(max_cols)), []
    for para in str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not para:
            result.append("")
            continue
        cur, cur_w, i, n = [], 0, 0, len(para)
        while i < n:
            ch = para[i]
            if ch.isascii() and not ch.isspace():
                j = i
                while j < n and para[j].isascii() and not para[j].isspace():
                    j += 1
                word = para[i:j]
                if cur_w + len(word) <= limit:
                    cur.append(word); cur_w += len(word)
                elif len(word) <= limit:
                    if cur:
                        result.append("".join(cur).rstrip())
                    cur, cur_w = [word], len(word)
                else:
                    for wc in word:
                        if cur_w + 1 > limit and cur:
                            result.append("".join(cur).rstrip()); cur, cur_w = [], 0
                        cur.append(wc); cur_w += 1
                i = j
                continue
            cw = char_display_width(ch)
            if cur_w + cw > limit and cur:
                result.append("".join(cur).rstrip()); cur, cur_w = [], 0
                if ch.isspace():
                    i += 1
                    continue
            cur.append(ch); cur_w += cw; i += 1
        if cur:
            result.append("".join(cur).rstrip())
    return result or [""]


def _wrap_lines(lines: Sequence[str], width_chars: int) -> List[str]:
    out: List[str] = []
    for raw in lines:
        c = sanitize_text(str(raw))
        out.extend(wrap_cjk_text(c, max(8, int(width_chars))) if c else [""])
    return out


def init_canvas(
    figsize: Tuple[float, float] = (11.0, 6.8), title: str = "", subtitle: str = "",
    xlim: Tuple[float, float] = (0.0, 100.0), ylim: Tuple[float, float] = (0.0, 100.0),
    dpi: int = 160, bg_color: Optional[str] = None,
):
    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    bg = bg_color or PALETTE["bg"]
    fig.patch.set_facecolor(bg); ax.set_facecolor(bg)
    ax.set_xlim(*xlim); ax.set_ylim(*ylim); ax.axis("off")
    top = 0.96
    if title:
        fig.text(0.03, top, sanitize_text(title), fontsize=14.5, fontweight="bold", color=PALETTE["text"], va="top", ha="left")
        top -= 0.048
    if subtitle:
        fig.text(0.03, top, sanitize_text(subtitle), fontsize=10.0, color=PALETTE["muted"], va="top", ha="left")
        top -= 0.038
    ax.set_position([0.02, 0.03, 0.96, max(0.70, top - 0.04)])
    return fig, ax


def draw_box(ax, x: float, y: float, w: float, h: float, title: str = "", bg_color: Optional[str] = None, border_color: Optional[str] = None, title_color: Optional[str] = None, lw: float = 1.4, radius: float = 1.2, linestyle: str = "-", zorder: int = 1, title_size: float = 10.5):
    patch = FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0.0,rounding_size={radius}", facecolor=bg_color or PALETTE["surface"], edgecolor=border_color or PALETTE["border"], linewidth=lw, linestyle=linestyle, zorder=zorder)
    ax.add_patch(patch)
    if title:
        ax.text(x + 1.4, y + h - 1.6, sanitize_text(title), fontsize=title_size, fontweight="bold", color=title_color or PALETTE["teal"], va="top", ha="left", zorder=zorder + 0.5)
    return patch


def draw_card(ax, x: float, y: float, w: float, h: float, title: str, lines: Sequence[str], header_color: Optional[str] = None, bg_color: Optional[str] = None, border_color: Optional[str] = None, title_size: float = 10.0, body_size: float = 8.8, header_h: float = 5.6, zorder: int = 3):
    hc, bc, hh = header_color or PALETTE["teal"], border_color or (header_color or PALETTE["teal"]), min(header_h, h * 0.38)
    outer = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.0,rounding_size=1.0", facecolor=bg_color or "#FFFFFF", edgecolor=bc, linewidth=1.3, zorder=zorder)
    ax.add_patch(outer)
    hdr = Rectangle((x, y + h - hh), w, hh, facecolor=hc, edgecolor=bc, linewidth=0.8, zorder=zorder + 0.2)
    ax.add_patch(hdr); hdr.set_clip_path(outer)
    ax.text(x + w * 0.5, y + h - hh * 0.5, sanitize_text(title), fontsize=title_size, fontweight="bold", color="#FFFFFF", va="center", ha="center", zorder=zorder + 0.4)
    wrapped = _wrap_lines(lines, max(8, int(w * 1.15)))
    if not wrapped:
        return outer
    body_top, body_bot = y + h - hh - 1.4, y + 1.1
    step = min(3.4, max(2.0, max(2.0, body_top - body_bot) / len(wrapped)))
    eff_sz = body_size if step >= 2.6 else max(6.8, body_size * (step / 2.8))
    cur_y, rendered = body_top, 0
    for ln in wrapped:
        if cur_y < body_bot:
            break
        ax.text(x + 1.3, cur_y, ln, fontsize=eff_sz, color=PALETTE["text"], va="top", ha="left", zorder=zorder + 0.4)
        cur_y -= step; rendered += 1
    if rendered < len(wrapped):
        print(f"[plot_style WARN] Card '{sanitize_text(title, warn=False)}' text overflow: {len(wrapped) - rendered}/{len(wrapped)} line(s) truncated.", file=sys.stderr)
    return outer


def draw_table_grid(ax, x: float, y: float, w: float, h: float, headers: Sequence[str], rows: Sequence[Sequence[str]], col_widths: Optional[Sequence[float]] = None, header_color: Optional[str] = None, font_size: float = 8.6, zorder: int = 3):
    n_cols = max(1, len(headers))
    if col_widths and len(col_widths) == n_cols:
        tot = sum(max(0.0, float(c)) for c in col_widths)
        widths = [w * (max(0.0, float(c)) / tot) for c in col_widths] if tot > 0 else ([w / n_cols] * n_cols)
        if tot <= 0:
            print("[plot_style WARN] draw_table_grid: sum(col_widths) <= 0, falling back to equal widths.", file=sys.stderr)
    else:
        widths = [w / n_cols] * n_cols
    row_h, hc, cx, top_y = h / max(1, 1 + len(rows)), header_color or PALETTE["teal"], x, y + h - h / max(1, 1 + len(rows))
    for ci, htxt in enumerate(headers):
        ax.add_patch(Rectangle((cx, top_y), widths[ci], row_h, facecolor=hc, edgecolor="#FFFFFF", lw=1.0, zorder=zorder))
        ax.text(cx + widths[ci] * 0.5, top_y + row_h * 0.5, sanitize_text(str(htxt)), fontsize=font_size + 0.4, fontweight="bold", color="#FFFFFF", va="center", ha="center", zorder=zorder + 0.3)
        cx += widths[ci]
    for ri, row in enumerate(rows):
        ry, fill, cx = y + h - (ri + 2) * row_h, ("#FFFFFF" if ri % 2 == 0 else PALETTE["surface_alt"]), x
        for ci in range(n_cols):
            val = sanitize_text(str(row[ci])) if ci < len(row) else ""
            ax.add_patch(Rectangle((cx, ry), widths[ci], row_h, facecolor=fill, edgecolor=PALETTE["border"], lw=0.8, zorder=zorder))
            clines = wrap_cjk_text(val, max(6, int(widths[ci] * 1.05))) if val else []
            if len(clines) > 3:
                print(f"[plot_style WARN] Table cell ({ri}, {ci}) overflow truncated to 3 lines.", file=sys.stderr)
                clines = clines[:3]
            ax.text(cx + widths[ci] * 0.5, ry + row_h * 0.5, "\n".join(clines), fontsize=font_size, color=PALETTE["text"], va="center", ha="center", zorder=zorder + 0.3)
            cx += widths[ci]


def draw_arrow(ax, x1: float, y1: float, x2: float, y2: float, label: str = "", color: Optional[str] = None, style: str = "->", rad: float = 0.0, lw: float = 1.6, label_pos: float = 0.5, zorder: int = 4):
    c = color or PALETTE["teal"]
    arr = FancyArrowPatch((x1, y1), (x2, y2), arrowstyle=style, mutation_scale=13, linewidth=lw, color=c, connectionstyle=f"arc3,rad={rad}", zorder=zorder)
    ax.add_patch(arr)
    if label:
        t, dx, dy = max(0.0, min(1.0, float(label_pos))), x2 - x1, y2 - y1
        if rad != 0.0 and math.hypot(dx, dy) > 1e-6:
            cx, cy, omt = 0.5 * (x1 + x2) + rad * dy, 0.5 * (y1 + y2) - rad * dx, 1.0 - t
            mx, my = omt * omt * x1 + 2 * omt * t * cx + t * t * x2, omt * omt * y1 + 2 * omt * t * cy + t * t * y2
        else:
            mx, my = x1 + dx * t, y1 + dy * t
        ax.text(mx, my, sanitize_text(label), fontsize=8.3, color=c, fontweight="bold", va="center", ha="center", bbox=dict(boxstyle="round,pad=0.22", facecolor="#FFFFFF", edgecolor=c, lw=0.8), zorder=zorder + 0.4)
    return arr


def draw_badge(ax, x: float, y: float, text: str, bg: Optional[str] = None, fg: str = "#FFFFFF", size: float = 8.4, zorder: int = 5):
    ax.text(x, y, sanitize_text(text), fontsize=size, fontweight="bold", color=fg, va="center", ha="center", bbox=dict(boxstyle="round,pad=0.28", facecolor=bg or PALETTE["indigo"], edgecolor="none"), zorder=zorder)


def save_fig(fig, path: str | Path, max_width_px: int = 1600, close: bool = True) -> Path:
    out = Path(path); out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out), dpi=fig.dpi, facecolor=fig.get_facecolor())
    if close:
        plt.close(fig)
    if out.suffix.lower() in (".svg", ".pdf", ".eps"):
        return out
    with Image.open(out) as raw:
        im = raw.convert("RGB")
        if max_width_px > 0 and im.width > max_width_px:
            im = im.resize((max_width_px, max(1, int(round(im.height * (max_width_px / float(im.width)))))), Image.Resampling.LANCZOS)
        _save_pil_by_ext(im, out, quality=90)
    return out


def make_check_sheet(image_paths: Sequence[str | Path], out_path: str | Path, cols: int = 3, cell_w: int = 620, cell_h: int = 400) -> List[Path]:
    paths = [Path(p) for p in image_paths]
    if not paths:
        return []
    sc, out = max(1, int(cols)), Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    return make_contact_sheets(
        [(p, p.name[:68]) for p in paths],
        lambda pg, tot: out if tot <= 1 else out.with_name(f"{out.stem}_{pg:02d}{out.suffix or '.png'}"),
        cols=sc, rows=3 if sc >= 3 else 2, cell_w=cell_w, cell_h=cell_h, header_fill=(15, 118, 110),
        header_h=30, font_size=16, label_limit=68, gap=16, pad=18, quality=88, shrink_last_sheet=True,
    )


def main() -> int:
    p = argparse.ArgumentParser(description="Legacy Matplotlib helper & check-sheet builder for course ppt v6.5.")
    p.add_argument("--check-sheet", nargs="+", metavar="IMG", default=[])
    p.add_argument("--out", default="aux_audit.png")
    p.add_argument("--cols", type=int, default=3)
    args = p.parse_args()
    if args.check_sheet:
        print(f"[OK] Generated {len(make_check_sheet(args.check_sheet, args.out, cols=args.cols))} check sheet(s)")
        return 0
    p.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
