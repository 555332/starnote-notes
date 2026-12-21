#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Native .pptx ingestion via python-pptx for StarNote (v4.6 / course ppt v5).

Extracts directly from OOXML without PDF layout heuristics:
- Speaker notes (teacher hints, exam clues, oral answers!) -> `!NOTE:`
- Exact run-level emphasis: bold, red RGB color, underline
- Native PowerPoint tables (structured headers + rows) -> `!TABLE:`
- Lossless embedded media images (ppt/media/*) with SHA-256 deduplication
- Slide titles and reading-order paragraphs
- Complex slide detection (SmartArt, charts, OMML math equations, grouped vector diagrams)
  flagging `needs_visual_fallback = True` for optional PDF visual render fallback.
"""

from __future__ import annotations

import hashlib
import io
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from PIL import Image

try:
    from pptx import Presentation  # type: ignore
    from pptx.enum.dml import MSO_COLOR_TYPE  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

    PPTX_AVAILABLE = True
except Exception:  # pragma: no cover
    Presentation = None  # type: ignore
    MSO_COLOR_TYPE = None  # type: ignore
    MSO_SHAPE_TYPE = None  # type: ignore
    PPTX_AVAILABLE = False

_EXT_MAP = {
    "jpeg": "jpg",
    "jpg": "jpg",
    "png": "png",
    "gif": "gif",
    "bmp": "bmp",
    "tiff": "png",
    "tif": "png",
    "webp": "webp",
}


def _is_red_rgb(rgb: Any) -> bool:
    if rgb is None:
        return False
    try:
        r, g, b = int(rgb[0]), int(rgb[1]), int(rgb[2])
        return r >= 165 and (r - max(g, b)) >= 60
    except Exception:
        return False


def _run_is_red(run: Any) -> bool:
    if MSO_COLOR_TYPE is None:
        return False
    try:
        color = run.font.color
        if color is None or color.type is None:
            return False
        if color.type == MSO_COLOR_TYPE.RGB and color.rgb is not None:
            return _is_red_rgb(color.rgb)
    except Exception:
        return False
    return False


def _shape_has_omml_math(shape: Any) -> bool:
    try:
        xml = shape._element.xml
        return ("a14:m" in xml) or ("m:oMath" in xml) or ("oMathPara" in xml)
    except Exception:
        return False


def _shape_is_smartart(shape: Any) -> bool:
    try:
        xml = shape._element.xml
        return ("drawingml/2006/diagram" in xml) or ("dgm:relIds" in xml)
    except Exception:
        return False


def _iter_shapes_recursive(shapes: Any) -> List[Tuple[Any, int]]:
    """Flatten shapes (including nested group shapes) along with group depth."""
    out: List[Tuple[Any, int]] = []
    if MSO_SHAPE_TYPE is None:
        return out
    for sh in shapes:
        out.append((sh, 0))
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            for sub in sh.shapes:
                out.append((sub, 1))
                if sub.shape_type == MSO_SHAPE_TYPE.GROUP:
                    for sub2 in sub.shapes:
                        out.append((sub2, 2))
    return out


def _save_picture_shape(
    shape: Any,
    assets_dir: Optional[Path],
    slug: str,
    slide_num: int,
    fig_idx: int,
    seen_hashes: Dict[str, str],
) -> Optional[Dict[str, Any]]:
    try:
        image = shape.image
        blob = image.blob
    except Exception:
        return None
    if not blob or len(blob) < 128:
        return None

    digest = hashlib.sha256(blob).hexdigest()[:16]
    raw_ext = (image.ext or "png").lower().lstrip(".")
    ext = _EXT_MAP.get(raw_ext, "png")

    width_px, height_px = 0, 0
    try:
        with Image.open(io.BytesIO(blob)) as im:
            width_px, height_px = im.size
            if raw_ext in ("tif", "tiff", "bmp") and assets_dir is not None:
                buf = io.BytesIO()
                im.convert("RGB").save(buf, format="PNG")
                blob = buf.getvalue()
                ext = "png"
    except (OSError, ValueError) as exc:
        print(f"[WARN] pptx_native 图片转换回退失败，保留原字节: {exc}", file=sys.stderr)

    if width_px and height_px and (width_px < 40 and height_px < 40):
        return None

    rel_file = ""
    if digest in seen_hashes:
        rel_file = seen_hashes[digest]
    elif assets_dir is not None:
        assets_dir.mkdir(parents=True, exist_ok=True)
        fname = f"{slug}_s{slide_num:03d}_media{fig_idx}.{ext}"
        out_path = assets_dir / fname
        out_path.write_bytes(blob)
        rel_file = fname
        seen_hashes[digest] = rel_file

    return {
        "file": rel_file,
        "kind": "pptx_media",
        "sha256": digest,
        "ext": ext,
        "width_px": width_px,
        "height_px": height_px,
        "slide_num": slide_num,
    }


def extract_pptx(
    pptx_path: Path,
    assets_dir: Optional[Path] = None,
    chapter_slug: str = "",
) -> Dict[str, Any]:
    """Extract structured slides, speaker notes, run styles, tables & media from a .pptx file."""
    if not PPTX_AVAILABLE or Presentation is None or MSO_SHAPE_TYPE is None:
        raise RuntimeError("当前 Python 环境缺少 python-pptx，无法原生解析 .pptx。")
    pptx_path = Path(pptx_path).resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX 文件不存在: {pptx_path}")

    slug = chapter_slug or re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", pptx_path.stem).strip("_")[:60] or "deck"
    prs = Presentation(str(pptx_path))
    slide_w = int(prs.slide_width) if prs.slide_width else 0
    slide_h = int(prs.slide_height) if prs.slide_height else 0

    slides_out: List[Dict[str, Any]] = []
    seen_hashes: Dict[str, str] = {}
    fallback_slides: List[int] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        title_text = ""
        title_el = None
        try:
            if slide.shapes.title is not None:
                title_el = slide.shapes.title._element
                if slide.shapes.title.has_text_frame:
                    title_text = slide.shapes.title.text_frame.text.strip()
        except (AttributeError, KeyError, ValueError):
            pass

        speaker_notes = ""
        try:
            if slide.has_notes_slide and slide.notes_slide and slide.notes_slide.notes_text_frame:
                speaker_notes = slide.notes_slide.notes_text_frame.text.strip()
        except (AttributeError, KeyError, ValueError):
            pass

        paragraphs: List[Dict[str, Any]] = []
        red_clues: List[str] = []
        ul_clues: List[str] = []
        bold_clues: List[str] = []
        tables: List[Dict[str, Any]] = []
        images: List[Dict[str, Any]] = []
        fallback_reasons: List[str] = []
        vector_shape_count = 0
        group_count = 0
        fig_seq = 0

        flat_shapes = _iter_shapes_recursive(slide.shapes)
        for sh, _depth in flat_shapes:
            stype = sh.shape_type

            if stype == MSO_SHAPE_TYPE.GROUP:
                group_count += 1
                continue

            if _shape_is_smartart(sh):
                fallback_reasons.append("smartart")
            if _shape_has_omml_math(sh):
                fallback_reasons.append("omml_equation")
            if getattr(sh, "has_chart", False):
                fallback_reasons.append("chart")
            if stype in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM, MSO_SHAPE_TYPE.LINE):
                vector_shape_count += 1

            if stype == MSO_SHAPE_TYPE.PICTURE:
                fig_seq += 1
                info = _save_picture_shape(sh, assets_dir, slug, s_idx, fig_seq, seen_hashes)
                if info is not None:
                    images.append(info)
                continue

            if getattr(sh, "has_table", False):
                tbl = sh.table
                rows_txt: List[List[str]] = []
                for row in tbl.rows:
                    rows_txt.append([cell.text.strip().replace("\r\n", "\n") for cell in row.cells])
                if rows_txt:
                    tables.append({
                        "headers": rows_txt[0],
                        "rows": rows_txt[1:] if len(rows_txt) > 1 else [],
                        "raw_rows": rows_txt,
                    })
                continue

            if getattr(sh, "has_text_frame", False):
                is_title_shape = title_el is not None and getattr(sh, "_element", None) is title_el
                for p in sh.text_frame.paragraphs:
                    full_txt = p.text.strip()
                    if not full_txt:
                        continue
                    runs_meta: List[Dict[str, Any]] = []
                    for run in p.runs:
                        rtxt = run.text
                        if not rtxt:
                            continue
                        is_b = bool(run.font.bold)
                        is_u = bool(run.font.underline)
                        is_r = _run_is_red(run)
                        is_i = bool(run.font.italic)
                        runs_meta.append({
                            "text": rtxt,
                            "bold": is_b,
                            "underline": is_u,
                            "red": is_r,
                            "italic": is_i,
                        })
                        clean_r = rtxt.strip()
                        if clean_r and not is_title_shape:
                            if is_r and clean_r not in red_clues:
                                red_clues.append(clean_r)
                            if is_u and clean_r not in ul_clues:
                                ul_clues.append(clean_r)
                            if is_b and clean_r not in bold_clues:
                                bold_clues.append(clean_r)
                    if not title_text and not paragraphs and len(full_txt) <= 80:
                        title_text = full_txt
                    paragraphs.append({
                        "text": full_txt,
                        "level": int(p.level or 0),
                        "is_title": is_title_shape,
                        "runs": runs_meta,
                    })

        if group_count >= 1 and vector_shape_count >= 3:
            fallback_reasons.append(f"grouped_vectors({group_count}g/{vector_shape_count}s)")
        elif vector_shape_count >= 6:
            fallback_reasons.append(f"dense_vectors({vector_shape_count})")

        seen_r: Set[str] = set()
        uniq_reasons = []
        for r in fallback_reasons:
            if r not in seen_r:
                seen_r.add(r)
                uniq_reasons.append(r)
        needs_fallback = len(uniq_reasons) > 0
        if needs_fallback:
            fallback_slides.append(s_idx)

        slides_out.append({
            "slide_num": s_idx,
            "title": title_text,
            "speaker_notes": speaker_notes,
            "paragraphs": paragraphs,
            "emphasis_clues": {
                "red": red_clues,
                "underline": ul_clues,
                "bold": bold_clues,
            },
            "tables": tables,
            "images": images,
            "needs_visual_fallback": needs_fallback,
            "fallback_reasons": uniq_reasons,
        })

    return {
        "source_file": pptx_path.name,
        "source_type": "pptx_native",
        "slide_count": len(slides_out),
        "slide_width_emu": slide_w,
        "slide_height_emu": slide_h,
        "slides_with_notes": sum(1 for s in slides_out if s["speaker_notes"]),
        "fallback_slides": fallback_slides,
        "slides": slides_out,
    }


def format_pptx_shard_text(deck: Dict[str, Any], rel_asset_prefix: str = "") -> str:
    """Format extracted native PPTX deck into compact worker-ready shard text."""
    lines: List[str] = [
        f"=== SOURCE: {deck.get('source_file', '')} (PPTX Native, {deck.get('slide_count', 0)} slides) ===",
    ]
    for sl in deck.get("slides") or []:
        snum = sl["slide_num"]
        title = sl.get("title") or "(无标题)"
        lines.append(f"\n--- SLIDE P{snum}: {title} ---")
        for p in sl.get("paragraphs") or []:
            if p.get("is_title"):
                continue
            indent = "  " * int(p.get("level", 0))
            lines.append(f"{indent}{p['text']}")
        for idx, tbl in enumerate(sl.get("tables") or [], 1):
            lines.append(f"!TABLE {idx}: headers={tbl.get('headers', [])}")
            for row in tbl.get("rows") or []:
                lines.append(f"  | {' | '.join(row)} |")
        clues = sl.get("emphasis_clues") or {}
        if clues.get("red"):
            lines.append(f"!RED: {' / '.join(clues['red'])}")
        if clues.get("underline"):
            lines.append(f"!UL: {' / '.join(clues['underline'])}")
        if clues.get("bold"):
            lines.append(f"!BOLD: {' / '.join(clues['bold'][:10])}")
        if sl.get("speaker_notes"):
            lines.append(f"!NOTE: {sl['speaker_notes']}")
        for img in sl.get("images") or []:
            fref = f"{rel_asset_prefix}{img['file']}" if img.get("file") else "(embedded)"
            lines.append(f"!FIG: {fref} ({img.get('width_px', 0)}x{img.get('height_px', 0)}, pptx_media)")
        if sl.get("needs_visual_fallback"):
            lines.append(f"!FALLBACK: {', '.join(sl.get('fallback_reasons') or [])}")
    return "\n".join(lines) + "\n"
