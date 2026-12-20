"""
PyMuPDF PDF ingestion, vector diagram region clustering, animation dedup,
intra-PDF page-range sharding, and zero-dep Windows PowerShell COM PPT->PDF converter.
"""

from __future__ import annotations

import hashlib
import json
import math
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import pymupdf as fitz

from .pptx_native import extract_pptx, format_pptx_shard_text

_CHINESE_NUM_MAP = {
    "零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
    "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
}


def parse_chinese_num(s: str) -> Optional[int]:
    s = s.strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if "十" in s:
        parts = s.split("十", 1)
        tens = _CHINESE_NUM_MAP.get(parts[0], 1) if parts[0] else 1
        ones = _CHINESE_NUM_MAP.get(parts[1], 0) if parts[1] else 0
        return tens * 10 + ones
    if len(s) == 1 and s in _CHINESE_NUM_MAP:
        return _CHINESE_NUM_MAP[s]
    return None


def infer_chapter_num(name: str, default: int = 1) -> int:
    m_cn = re.search(r"第\s*([0-9一二三四五六七八九十两]+)\s*章", name)
    if m_cn:
        v = parse_chinese_num(m_cn.group(1))
        if v is not None:
            return v
    m_ch = re.search(r"(?:ch|chapter|lec|lecture|l)[\s_\-]*0*(\d+)", name, re.IGNORECASE)
    if m_ch:
        return int(m_ch.group(1))
    m_lead = re.match(r"^\s*0*(\d+)(?:[\s_\-.]|$)", name)
    if m_lead:
        return int(m_lead.group(1))
    return default


# ---------------------------------------------------------------------------
# 1. Zero-Dependency Windows PowerShell COM .ppt / .pptx -> .pdf Converter
# ---------------------------------------------------------------------------

def _ps_single_quote(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"


def convert_ppt_to_pdf_com(src_path: Path, out_pdf: Path, timeout: int = 180) -> Path:
    """Convert .ppt or .pptx to .pdf using Microsoft PowerPoint COM automation on Windows."""
    if sys.platform != "win32":
        raise RuntimeError("PowerPoint COM 转换仅支持 Windows 平台。")
    src_path = Path(src_path).resolve()
    out_pdf = Path(out_pdf).resolve()
    if not src_path.exists():
        raise FileNotFoundError(f"课件文件不存在: {src_path}")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    ps_script = (
        "$ErrorActionPreference = 'Stop'; "
        f"$src = {_ps_single_quote(str(src_path))}; "
        f"$dst = {_ps_single_quote(str(out_pdf))}; "
        "$ppt = $null; $pres = $null; "
        "try { "
        "$ppt = New-Object -ComObject PowerPoint.Application; "
        "$pres = $ppt.Presentations.Open($src, $true, $false, $false); "
        "$pres.SaveAs($dst, 32); "
        "} finally { "
        "if ($pres -ne $null) { try { $pres.Close() } catch {} }; "
        "if ($ppt -ne $null) { try { $ppt.Quit() } catch {} }; "
        "[System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers(); "
        "}"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    if res.returncode != 0 or not out_pdf.exists():
        raise RuntimeError(f"PowerPoint COM 转 PDF 失败 (code={res.returncode}): {res.stderr[:400]}")
    return out_pdf


# ---------------------------------------------------------------------------
# 2. Vector Diagram Region Clustering (page.get_drawings() bbox clustering)
# ---------------------------------------------------------------------------

def _rects_close(a: fitz.Rect, b: fitz.Rect, margin: float) -> bool:
    return not (
        a.x1 + margin < b.x0
        or b.x1 + margin < a.x0
        or a.y1 + margin < b.y0
        or b.y1 + margin < a.y0
    )


def _rect_area(r: fitz.Rect) -> float:
    return max(0.0, r.width) * max(0.0, r.height)


def _identify_prose_text_rects(page: fitz.Page) -> List[fitz.Rect]:
    """Identify body-text prose columns (long multi-line text blocks) to exclude from diagram clusters."""
    pw = max(1.0, page.rect.width)
    prose: List[fitz.Rect] = []
    for blk in page.get_text("blocks") or []:
        # blk = (x0, y0, x1, y1, text, block_no, block_type)
        if len(blk) < 7 or blk[6] != 0:
            continue
        r = fitz.Rect(blk[0], blk[1], blk[2], blk[3])
        txt = str(blk[4] or "").strip()
        lines = [ln for ln in txt.splitlines() if ln.strip()]
        # Multi-line long text or wide body paragraph is prose, not a short diagram label
        if (len(lines) >= 3 and len(txt) >= 50) or (len(txt) >= 80 and r.width > pw * 0.42):
            prose.append(r)
    return prose


def cluster_vector_diagrams(
    page: fitz.Page,
    merge_margin: float = 16.0,
    min_primitives: int = 3,
    min_width: float = 80.0,
    min_height: float = 50.0,
    padding: float = 8.0,
) -> List[fitz.Rect]:
    """Cluster PyMuPDF vector drawings into tight diagram bounding boxes excluding headers & prose."""
    page_rect = page.rect
    pw, ph = max(1.0, page_rect.width), max(1.0, page_rect.height)
    page_area = pw * ph
    header_y = ph * 0.11
    footer_y = ph * 0.92

    prose_rects = _identify_prose_text_rects(page)
    drawings = page.get_drawings() or []

    cand_items: List[Tuple[fitz.Rect, int]] = []
    for d in drawings:
        r = d.get("rect")
        if not isinstance(r, fitz.Rect) or r.is_empty:
            continue
        r = r & page_rect
        if r.is_empty:
            continue
        area = _rect_area(r)
        # Skip full-slide background fills/borders
        if area > page_area * 0.80 or (r.width > pw * 0.92 and r.height > ph * 0.85):
            continue
        # Skip thin header/footer decorative rules
        if r.y1 <= header_y and r.height < 14.0:
            continue
        if r.y0 >= footer_y and r.height < 18.0:
            continue
        # Skip tiny bullets or single-line text underlines inside body-prose columns
        if r.height < 4.0 and r.width < pw * 0.65:
            if any(_rects_close(r, pr, 3.0) for pr in prose_rects):
                continue
        if r.width < 6.0 and r.height < 6.0:
            continue
        # Skip strokes completely buried inside a pure prose block
        if any(pr.contains(r) and _rect_area(r) < _rect_area(pr) * 0.35 for pr in prose_rects):
            continue
        prim_cnt = max(1, len(d.get("items") or []))
        cand_items.append((r, prim_cnt))

    if not cand_items:
        return []

    # Union-Find clustering of nearby vector primitives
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

    groups: Dict[int, List[Tuple[fitz.Rect, int]]] = {}
    for i in range(n):
        groups.setdefault(_find(i), []).append(cand_items[i])

    # Collect short non-prose text labels so diagram captions/labels aren't clipped off
    label_rects: List[fitz.Rect] = []
    for blk in page.get_text("blocks") or []:
        if len(blk) < 7 or blk[6] != 0:
            continue
        r = fitz.Rect(blk[0], blk[1], blk[2], blk[3])
        if r.y1 <= header_y or r.y0 >= footer_y:
            continue
        if any(pr == r for pr in prose_rects):
            continue
        txt = str(blk[4] or "").strip()
        if txt and len(txt) <= 60:
            label_rects.append(r)

    results: List[fitz.Rect] = []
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
        # Expand gently to absorb short diagram labels touching/inside the cluster
        for lr in label_rects:
            if _rects_close(bbox, lr, 10.0) and not any(pr.intersects(lr) for pr in prose_rects):
                bbox |= lr
        # Apply padding clipped to page bounds
        padded = fitz.Rect(
            max(page_rect.x0, bbox.x0 - padding),
            max(page_rect.y0, bbox.y0 - padding),
            min(page_rect.x1, bbox.x1 + padding),
            min(page_rect.y1, bbox.y1 + padding),
        )
        results.append(padded)

    # Sort top-to-bottom, left-to-right
    results.sort(key=lambda r: (round(r.y0, 1), round(r.x0, 1)))
    return results


def extract_vector_diagram_crops(
    page: fitz.Page,
    out_dir: Path,
    prefix: str,
    dpi: int = 180,
) -> List[Dict[str, Any]]:
    """Crop clustered vector diagram regions on a PDF page into crisp PNGs."""
    regions = cluster_vector_diagrams(page)
    if not regions:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    scale = dpi / 72.0
    mat = fitz.Matrix(scale, scale)
    crops: List[Dict[str, Any]] = []
    for idx, rect in enumerate(regions, 1):
        fname = f"{prefix}_vec{idx}.png"
        out_path = out_dir / fname
        pix = page.get_pixmap(matrix=mat, clip=rect, alpha=False)
        pix.save(str(out_path))
        crops.append({
            "file": fname,
            "kind": "pdf_vector_crop",
            "bbox": [round(rect.x0, 1), round(rect.y0, 1), round(rect.x1, 1), round(rect.y1, 1)],
            "width_px": pix.width,
            "height_px": pix.height,
        })
    return crops


# ---------------------------------------------------------------------------
# 3. Rotation-Aware Raster Image Extraction + Emphasis Clues + Animation Dedup
# ---------------------------------------------------------------------------

def _extract_page_raster_images(
    page: fitz.Page,
    out_dir: Optional[Path],
    prefix: str,
    dpi: int = 160,
) -> Tuple[List[Dict[str, Any]], Set[int]]:
    """Extract visual-coordinate raster image regions respecting page.rotation_matrix."""
    page_rect = page.rect
    rot_mat = page.rotation_matrix
    scale = dpi / 72.0
    render_mat = fitz.Matrix(scale, scale)
    imgs_out: List[Dict[str, Any]] = []
    xrefs: Set[int] = set()
    fig_seq = 0

    for img_info in page.get_images(full=True) or []:
        xref = int(img_info[0])
        xrefs.add(xref)
        rects = page.get_image_rects(xref) or []
        for raw_r in rects:
            # page.get_image_rects returns visual coords in PyMuPDF, clamp & validate with rotation awareness
            r = fitz.Rect(raw_r) & page_rect
            if r.is_empty:
                # Fallback: transform raw rect with rotation_matrix if outside visual rect
                r = (fitz.Rect(raw_r) * rot_mat) & page_rect
            if r.is_empty or r.width < 45 or r.height < 35:
                continue
            # Skip full-slide background wallpaper
            if r.width > page_rect.width * 0.96 and r.height > page_rect.height * 0.96:
                continue
            fig_seq += 1
            fname = ""
            w_px, h_px = int(r.width * scale), int(r.height * scale)
            if out_dir is not None:
                out_dir.mkdir(parents=True, exist_ok=True)
                fname = f"{prefix}_fig{fig_seq}.png"
                pix = page.get_pixmap(matrix=render_mat, clip=r, alpha=False)
                pix.save(str(out_dir / fname))
                w_px, h_px = pix.width, pix.height
            imgs_out.append({
                "file": fname,
                "kind": "pdf_raster",
                "xref": xref,
                "bbox": [round(r.x0, 1), round(r.y0, 1), round(r.x1, 1), round(r.y1, 1)],
                "width_px": w_px,
                "height_px": h_px,
            })
    return imgs_out, xrefs


def _extract_page_text_and_clues(page: fitz.Page) -> Dict[str, Any]:
    d = page.get_text("dict") or {}
    lines_text: List[str] = []
    red_clues: List[str] = []
    bold_clues: List[str] = []
    title_cand = ""
    max_fs = 0.0

    for blk in d.get("blocks") or []:
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines") or []:
            spans = ln.get("spans") or []
            ln_txt = "".join(str(sp.get("text", "")) for sp in spans).strip()
            if not ln_txt:
                continue
            lines_text.append(ln_txt)
            for sp in spans:
                stxt = str(sp.get("text", "")).strip()
                if not stxt:
                    continue
                fs = float(sp.get("size", 0.0))
                if fs > max_fs and len(stxt) <= 80:
                    max_fs = fs
                    title_cand = ln_txt
                color_int = int(sp.get("color", 0))
                r = (color_int >> 16) & 0xFF
                g = (color_int >> 8) & 0xFF
                b = color_int & 0xFF
                if r >= 165 and (r - max(g, b)) >= 60:
                    if stxt not in red_clues:
                        red_clues.append(stxt)
                flags = int(sp.get("flags", 0))
                if (flags & 16) and fs <= max_fs * 0.95:
                    if stxt not in bold_clues:
                        bold_clues.append(stxt)

    return {
        "title": title_cand,
        "text": "\n".join(lines_text),
        "lines": lines_text,
        "red": red_clues,
        "bold": bold_clues[:10],
    }


def _norm_words(text: str) -> Set[str]:
    return set(re.findall(r"[A-Za-z0-9]+|[\u4e00-\u9fff]", text.lower()))


def _is_animation_prefix(prev_page: Dict[str, Any], next_page: Dict[str, Any]) -> bool:
    """Detect progressive animation build where prev_page is a subset of next_page."""
    w_prev = _norm_words(prev_page.get("text", ""))
    w_next = _norm_words(next_page.get("text", ""))
    if not w_prev or len(w_prev) > len(w_next):
        return False
    overlap = len(w_prev & w_next) / max(1, len(w_prev))
    same_title = bool(prev_page.get("title")) and (prev_page["title"] == next_page.get("title"))
    shared_xref = bool(set(prev_page.get("xrefs", ())) & set(next_page.get("xrefs", ())))
    return (overlap >= 0.88 and (same_title or shared_xref)) or (overlap >= 0.94 and len(w_next) > len(w_prev))


def ingest_pdf(
    pdf_path: Path,
    assets_dir: Optional[Path] = None,
    chapter_slug: str = "",
    extract_vectors: bool = True,
    dedup_animations: bool = True,
    page_range: Optional[Tuple[int, int]] = None,
) -> Dict[str, Any]:
    """Ingest a PDF slide deck with rotation-aware crops, vector diagram clustering & animation dedup."""
    pdf_path = Path(pdf_path).resolve()
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF 文件不存在: {pdf_path}")

    slug = chapter_slug or re.sub(r"[^0-9A-Za-z_]+", "_", pdf_path.stem).strip("_") or "deck"
    doc = fitz.open(str(pdf_path))
    total_pages = len(doc)
    start_p = max(1, page_range[0]) if page_range else 1
    end_p = min(total_pages, page_range[1]) if page_range else total_pages

    raw_pages: List[Dict[str, Any]] = []
    for pno in range(start_p, end_p + 1):
        page = doc[pno - 1]
        prefix = f"{slug}_p{pno:03d}"
        tinfo = _extract_page_text_and_clues(page)
        rasters, xrefs = _extract_page_raster_images(page, assets_dir, prefix)
        vectors: List[Dict[str, Any]] = []
        if extract_vectors and assets_dir is not None:
            vectors = extract_vector_diagram_crops(page, assets_dir, prefix)
        elif extract_vectors:
            rects = cluster_vector_diagrams(page)
            vectors = [
                {
                    "file": "",
                    "kind": "pdf_vector_crop",
                    "bbox": [round(r.x0, 1), round(r.y0, 1), round(r.x1, 1), round(r.y1, 1)],
                }
                for r in rects
            ]
        raw_pages.append({
            "page_num": pno,
            "rotation": int(page.rotation),
            "title": tinfo["title"],
            "text": tinfo["text"],
            "lines": tinfo["lines"],
            "emphasis_clues": {"red": tinfo["red"], "bold": tinfo["bold"]},
            "images": rasters + vectors,
            "xrefs": sorted(xrefs),
            "folded_from": [],
        })
    doc.close()

    # Smart animation deduplication: collapse prefix animation frames into final build frame
    pages_out: List[Dict[str, Any]] = []
    if dedup_animations and len(raw_pages) >= 2:
        i = 0
        while i < len(raw_pages):
            cur = raw_pages[i]
            folded: List[int] = []
            while i + 1 < len(raw_pages) and _is_animation_prefix(cur, raw_pages[i + 1]):
                folded.append(cur["page_num"])
                i += 1
                cur = raw_pages[i]
            cur["folded_from"] = folded
            pages_out.append(cur)
            i += 1
    else:
        pages_out = raw_pages

    return {
        "source_file": pdf_path.name,
        "source_type": "pdf_ingest",
        "total_pages": total_pages,
        "page_start": start_p,
        "page_end": end_p,
        "kept_pages": len(pages_out),
        "pages": pages_out,
    }


def format_pdf_shard_text(deck: Dict[str, Any], rel_asset_prefix: str = "") -> str:
    lines: List[str] = [
        f"=== SOURCE: {deck.get('source_file', '')} (PDF P{deck.get('page_start', 1)}-P{deck.get('page_end', 1)} / {deck.get('total_pages', 0)}) ===",
    ]
    for pg in deck.get("pages") or []:
        pno = pg["page_num"]
        folded = pg.get("folded_from") or []
        fold_note = f" [anim folded: {folded}]" if folded else ""
        lines.append(f"\n--- PAGE P{pno}{fold_note}: {pg.get('title') or '(无标题)'} ---")
        for ln in pg.get("lines") or []:
            lines.append(ln)
        clues = pg.get("emphasis_clues") or {}
        if clues.get("red"):
            lines.append(f"!RED: {' / '.join(clues['red'])}")
        if clues.get("bold"):
            lines.append(f"!BOLD: {' / '.join(clues['bold'])}")
        for img in pg.get("images") or []:
            fref = f"{rel_asset_prefix}{img['file']}" if img.get("file") else "(region)"
            lines.append(f"!FIG: {fref} ({img.get('kind', 'pdf_raster')})")
    return "\n".join(lines) + "\n"


def shard_pdf_page_ranges(total_pages: int, max_pages_per_shard: int = 35) -> List[Tuple[int, int]]:
    """Split oversized PDFs into balanced intra-PDF page ranges."""
    if total_pages <= max_pages_per_shard or max_pages_per_shard <= 0:
        return [(1, max(1, total_pages))]
    n_shards = math.ceil(total_pages / max_pages_per_shard)
    base = total_pages // n_shards
    rem = total_pages % n_shards
    ranges: List[Tuple[int, int]] = []
    cur = 1
    for i in range(n_shards):
        span = base + (1 if i < rem else 0)
        ranges.append((cur, cur + span - 1))
        cur += span
    return ranges


def prep_workspace(
    workspace: Path,
    meta_dir: Optional[Path] = None,
    max_pages_per_shard: int = 35,
    index_only: bool = False,
    com_fallback: bool = False,
) -> Dict[str, Any]:
    """Scan and ingest all .pptx, .ppt, and .pdf decks in workspace into v5 shards + manifest."""
    workspace = Path(workspace).resolve()
    meta_dir = Path(meta_dir).resolve() if meta_dir else (workspace / ".tmp" / "notes_build")
    shards_dir = meta_dir / "shards"
    assets_root = workspace / "assets"

    ignore_dirs = {".tmp", ".git", ".ai_notes", "outputs", "assets", "figures", "chapters", "__pycache__"}
    source_files: List[Path] = []
    for p in sorted(workspace.rglob("*")):
        if not p.is_file():
            continue
        if any(part in ignore_dirs for part in p.relative_to(workspace).parts):
            continue
        if p.suffix.lower() in (".pptx", ".ppt", ".pdf"):
            source_files.append(p)

    # Prefer native .pptx if both foo.pptx and foo.pdf exist in the same folder
    pptx_stems = {(p.parent, p.stem.lower()) for p in source_files if p.suffix.lower() == ".pptx"}
    filtered: List[Path] = []
    for p in source_files:
        if p.suffix.lower() == ".pdf" and (p.parent, p.stem.lower()) in pptx_stems:
            continue
        filtered.append(p)

    shards_manifest: List[Dict[str, Any]] = []
    ch_seq = 0
    for src in filtered:
        ch_seq += 1
        ch_num = infer_chapter_num(src.stem, default=ch_seq)
        ch_dir = assets_root / f"ch{ch_num:02d}"
        rel_prefix = f"assets/ch{ch_num:02d}/"
        slug = re.sub(r"[^0-9A-Za-z_]+", "_", src.stem).strip("_") or f"ch{ch_num:02d}"
        ext = src.suffix.lower()

        if index_only:
            count = 0
            if ext == ".pdf":
                with fitz.open(str(src)) as d:
                    count = len(d)
            elif ext == ".pptx":
                from pptx import Presentation
                count = len(Presentation(str(src)).slides)
            shards_manifest.append({
                "shard_id": f"ch{ch_num:02d}_{slug}",
                "chapter_num": ch_num,
                "source_file": str(src.relative_to(workspace)).replace("\\", "/"),
                "source_type": ext.lstrip("."),
                "page_count": count,
            })
            continue

        shards_dir.mkdir(parents=True, exist_ok=True)
        if ext == ".pptx":
            deck = extract_pptx(src, assets_dir=ch_dir, chapter_slug=slug)
            shard_id = f"ch{ch_num:02d}_{slug}"
            txt_path = shards_dir / f"{shard_id}.txt"
            txt_path.write_text(format_pptx_shard_text(deck, rel_asset_prefix=rel_prefix), encoding="utf-8")
            shards_manifest.append({
                "shard_id": shard_id,
                "chapter_num": ch_num,
                "source_file": str(src.relative_to(workspace)).replace("\\", "/"),
                "source_type": "pptx_native",
                "page_count": deck["slide_count"],
                "slides_with_notes": deck["slides_with_notes"],
                "fallback_slides": deck["fallback_slides"],
                "text_file": str(txt_path.relative_to(workspace)).replace("\\", "/"),
            })
        elif ext == ".ppt":
            if com_fallback and sys.platform == "win32":
                conv_pdf = meta_dir / "converted_pdf" / f"{slug}.pdf"
                convert_ppt_to_pdf_com(src, conv_pdf)
                with fitz.open(str(conv_pdf)) as d:
                    n_pg = len(d)
                ranges = shard_pdf_page_ranges(n_pg, max_pages_per_shard)
                for r_idx, (ps, pe) in enumerate(ranges):
                    sfx = chr(ord("a") + r_idx) if len(ranges) > 1 else ""
                    deck = ingest_pdf(conv_pdf, assets_dir=ch_dir, chapter_slug=slug, page_range=(ps, pe))
                    shard_id = f"ch{ch_num:02d}_{slug}{sfx}"
                    txt_path = shards_dir / f"{shard_id}.txt"
                    txt_path.write_text(format_pdf_shard_text(deck, rel_asset_prefix=rel_prefix), encoding="utf-8")
                    shards_manifest.append({
                        "shard_id": shard_id,
                        "chapter_num": ch_num,
                        "source_file": str(src.relative_to(workspace)).replace("\\", "/"),
                        "source_type": "ppt_com_pdf",
                        "page_start": ps,
                        "page_end": pe,
                        "page_count": pe - ps + 1,
                        "text_file": str(txt_path.relative_to(workspace)).replace("\\", "/"),
                    })
            else:
                shards_manifest.append({
                    "shard_id": f"ch{ch_num:02d}_{slug}",
                    "chapter_num": ch_num,
                    "source_file": str(src.relative_to(workspace)).replace("\\", "/"),
                    "source_type": "ppt_needs_com",
                    "note": "传 --com-fallback 通过本机 PowerPoint 自动转 PDF 抽取",
                })
        elif ext == ".pdf":
            with fitz.open(str(src)) as d:
                n_pg = len(d)
            ranges = shard_pdf_page_ranges(n_pg, max_pages_per_shard)
            for r_idx, (ps, pe) in enumerate(ranges):
                sfx = chr(ord("a") + r_idx) if len(ranges) > 1 else ""
                deck = ingest_pdf(src, assets_dir=ch_dir, chapter_slug=slug, page_range=(ps, pe))
                shard_id = f"ch{ch_num:02d}_{slug}{sfx}"
                txt_path = shards_dir / f"{shard_id}.txt"
                txt_path.write_text(format_pdf_shard_text(deck, rel_asset_prefix=rel_prefix), encoding="utf-8")
                shards_manifest.append({
                    "shard_id": shard_id,
                    "chapter_num": ch_num,
                    "source_file": str(src.relative_to(workspace)).replace("\\", "/"),
                    "source_type": "pdf_ingest",
                    "page_start": ps,
                    "page_end": pe,
                    "page_count": pe - ps + 1,
                    "kept_pages": deck["kept_pages"],
                    "text_file": str(txt_path.relative_to(workspace)).replace("\\", "/"),
                })

    manifest = {
        "schema_version": 5,
        "workspace": str(workspace),
        "index_only": index_only,
        "shard_count": len(shards_manifest),
        "shards": shards_manifest,
    }
    if not index_only:
        shards_dir.mkdir(parents=True, exist_ok=True)
        (shards_dir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest
