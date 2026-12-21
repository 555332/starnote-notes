#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF /Outlines, clickable /Link injection, headless Chromium/Edge HTML->PDF
rendering, PyMuPDF outline collapse reconciliation (L1 open, L2 collapsed, X=0),
and cross-platform running headers/footers with measured right-aligned page numbers.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:
    import pymupdf as fitz  # type: ignore
except Exception:
    try:
        import fitz  # type: ignore
    except Exception:
        fitz = None  # type: ignore

from .imaging import find_cjk_font_path
from .state_io import safe_filename

PAGE_W_PT = 595.0
PAGE_H_PT = 842.0

BROWSER_CANDIDATES = [
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
    Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
]


def find_headless_browser() -> Optional[Path]:
    for p in BROWSER_CANDIDATES:
        if p.exists():
            return p
    for name in ("chrome", "google-chrome", "msedge", "chromium", "chromium-browser"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None


@dataclass
class OutlineNode:
    title: str
    page_num: int  # 1-based
    y_px: float
    level: int     # 1, 2, or 3
    children: List["OutlineNode"] = field(default_factory=list)


@dataclass
class TocLinkRect:
    src_page: int       # 1-based
    x_px: float
    y_px: float
    w_px: float
    h_px: float
    dst_page: int       # 1-based
    dst_y_px: float


def _pdf_utf16_hex(text: str) -> str:
    data = b"\xfe\xff" + str(text).encode("utf-16-be")
    return "<" + data.hex().upper() + ">"


def inject_pdf_outlines_and_links(
    pdf_path: Path,
    outline_roots: Sequence[OutlineNode],
    toc_links: Sequence[TocLinkRect],
    page_w_px: float,
    page_h_px: float,
) -> None:
    """
    Append a clean PDF 1.4 incremental update containing hierarchical /Outlines
    (UTF-16BE BOM titles, L1 open, L2 collapsed, X=0 destination) and clickable TOC /Link annotations.
    """
    if not outline_roots and not toc_links:
        return

    raw = pdf_path.read_bytes()
    sx_matches = list(re.finditer(rb"startxref\s+(\d+)\s+%%EOF", raw))
    if not sx_matches:
        raise RuntimeError(f"{pdf_path.name}: 未找到 startxref，无法注入 PDF 目录大纲")
    old_startxref = int(sx_matches[-1].group(1))

    tr_matches = list(re.finditer(rb"trailer\s*<<(.*?)>>\s*startxref", raw, re.S))
    if not tr_matches:
        raise RuntimeError(f"{pdf_path.name}: 未找到 trailer")
    trailer_body = tr_matches[-1].group(1)

    m_size = re.search(rb"/Size\s+(\d+)", trailer_body)
    m_root = re.search(rb"/Root\s+(\d+)\s+0\s+R", trailer_body)
    m_info = re.search(rb"/Info\s+(\d+\s+0\s+R)", trailer_body)
    m_id = re.search(rb"/ID\s+(\[.*?\])", trailer_body, re.S)
    if not m_size or not m_root:
        raise RuntimeError(f"{pdf_path.name}: trailer 缺少 /Size 或 /Root")

    next_obj_id = int(m_size.group(1))
    root_id = int(m_root.group(1))

    objs: Dict[int, bytes] = {}
    for m in re.finditer(rb"(?:^|\n)(\d+)\s+0\s+obj\b(.*?)endobj", raw, re.S):
        objs[int(m.group(1))] = m.group(2)

    cat_body = objs.get(root_id, b"")
    m_pages = re.search(rb"/Pages\s+(\d+)\s+0\s+R", cat_body)
    if not m_pages:
        raise RuntimeError(f"{pdf_path.name}: Catalog 缺少 /Pages")
    pages_id = int(m_pages.group(1))
    pages_body = objs.get(pages_id, b"")
    m_kids = re.search(rb"/Kids\s*\[(.*?)\]", pages_body, re.S)
    if not m_kids:
        raise RuntimeError(f"{pdf_path.name}: Pages 缺少 /Kids")
    page_obj_ids = [int(x) for x in re.findall(rb"(\d+)\s+0\s+R", m_kids.group(1))]
    if not page_obj_ids:
        return

    def alloc_id() -> int:
        nonlocal next_obj_id
        oid = next_obj_id
        next_obj_id += 1
        return oid

    def to_pdf_y(y_px: float) -> float:
        y_pt = PAGE_H_PT - (y_px * (PAGE_H_PT / page_h_px))
        return max(0.0, min(PAGE_H_PT, y_pt))

    def to_pdf_x(x_px: float) -> float:
        x_pt = x_px * (PAGE_W_PT / page_w_px)
        return max(0.0, min(PAGE_W_PT, x_pt))

    updated_objs: Dict[int, bytes] = {}
    outline_root_id = alloc_id() if outline_roots else None

    def assign_ids(nodes: Sequence[OutlineNode]) -> List[Tuple[OutlineNode, int, List[Any]]]:
        res = []
        for nd in nodes:
            oid = alloc_id()
            sub = assign_ids(nd.children)
            res.append((nd, oid, sub))
        return res

    assigned = assign_ids(outline_roots)

    def count_descendants_open(node_tuple: Tuple[OutlineNode, int, List[Any]]) -> int:
        nd, _, sub = node_tuple
        if not sub:
            return 0
        is_open = nd.level == 1
        visible = 0
        for ch_t in sub:
            visible += 1
            if is_open:
                c = count_descendants_open(ch_t)
                if c > 0:
                    visible += c
        return visible if is_open else -len(sub)

    def emit_outline_level(items: List[Tuple[OutlineNode, int, List[Any]]], parent_id: int) -> None:
        for i, (nd, oid, sub) in enumerate(items):
            prev_line = f"/Prev {items[i - 1][1]} 0 R\n" if i > 0 else ""
            next_line = f"/Next {items[i + 1][1]} 0 R\n" if i + 1 < len(items) else ""
            pg_idx = max(0, min(len(page_obj_ids) - 1, nd.page_num - 1))
            pg_ref = page_obj_ids[pg_idx]
            dest_y = to_pdf_y(nd.y_px)
            children_lines = ""
            if sub:
                cnt_val = count_descendants_open((nd, oid, sub))
                children_lines = f"/First {sub[0][1]} 0 R\n/Last {sub[-1][1]} 0 R\n/Count {cnt_val}\n"
            body_str = (
                f"<<\n/Title {_pdf_utf16_hex(nd.title)}\n"
                f"/Parent {parent_id} 0 R\n"
                f"{prev_line}{next_line}{children_lines}"
                f"/Dest [{pg_ref} 0 R /XYZ 0 {dest_y:.2f} 0]\n>>"
            )
            updated_objs[oid] = body_str.encode("ascii")
            if sub:
                emit_outline_level(sub, oid)

    if outline_root_id is not None and assigned:
        total_top_visible = len(assigned)
        for ch_t in assigned:
            c = count_descendants_open(ch_t)
            if c > 0:
                total_top_visible += c
        root_outline_str = (
            f"<<\n/Type /Outlines\n/First {assigned[0][1]} 0 R\n"
            f"/Last {assigned[-1][1]} 0 R\n/Count {total_top_visible}\n>>"
        )
        updated_objs[outline_root_id] = root_outline_str.encode("ascii")
        emit_outline_level(assigned, outline_root_id)

        cat_clean = cat_body.strip()
        if cat_clean.startswith(b"<<") and cat_clean.endswith(b">>"):
            inner_cat = cat_clean[2:-2]
            inner_cat = re.sub(rb"/Outlines\s+\d+\s+0\s+R", b"", inner_cat)
            inner_cat = re.sub(rb"/PageMode\s+/\w+", b"", inner_cat)
            new_cat = (
                b"<<\n" + inner_cat.strip()
                + f"\n/Outlines {outline_root_id} 0 R\n/PageMode /UseOutlines\n>>".encode("ascii")
            )
            updated_objs[root_id] = new_cat

    links_by_page: Dict[int, List[int]] = {}
    for lnk in toc_links:
        src_idx = max(0, min(len(page_obj_ids) - 1, lnk.src_page - 1))
        dst_idx = max(0, min(len(page_obj_ids) - 1, lnk.dst_page - 1))
        annot_id = alloc_id()
        x1 = to_pdf_x(lnk.x_px)
        x2 = to_pdf_x(lnk.x_px + lnk.w_px)
        y_top = to_pdf_y(lnk.y_px)
        y_bot = to_pdf_y(lnk.y_px + lnk.h_px)
        dst_y = to_pdf_y(lnk.dst_y_px)
        annot_str = (
            f"<<\n/Type /Annot\n/Subtype /Link\n"
            f"/Rect [{x1:.2f} {min(y_bot, y_top):.2f} {x2:.2f} {max(y_bot, y_top):.2f}]\n"
            f"/Border [0 0 0]\n/H /I\n"
            f"/Dest [{page_obj_ids[dst_idx]} 0 R /XYZ 0 {dst_y:.2f} 0]\n>>"
        )
        updated_objs[annot_id] = annot_str.encode("ascii")
        links_by_page.setdefault(src_idx, []).append(annot_id)

    for src_idx, annot_ids in links_by_page.items():
        pg_oid = page_obj_ids[src_idx]
        pg_body = objs.get(pg_oid, b"")
        m_ann = re.search(rb"/Annots\s+(\d+)\s+0\s+R", pg_body)
        refs_str = " ".join(f"{aid} 0 R" for aid in annot_ids)
        if m_ann:
            ann_arr_id = int(m_ann.group(1))
            old_arr = objs.get(ann_arr_id, b"[ ]").decode("ascii", errors="ignore")
            inner = old_arr.strip().lstrip("[").rstrip("]").strip()
            combined = f"[ {inner} {refs_str} ]".strip()
            updated_objs[ann_arr_id] = combined.encode("ascii")
        else:
            pg_clean = pg_body.strip()
            if pg_clean.startswith(b"<<") and pg_clean.endswith(b">>"):
                inner_pg = pg_clean[2:-2].strip()
                updated_objs[pg_oid] = (
                    b"<<\n" + inner_pg + f"\n/Annots [ {refs_str} ]\n>>".encode("ascii")
                )

    if not updated_objs:
        return

    buf = bytearray(raw)
    if not buf.endswith(b"\n"):
        buf.extend(b"\n")

    offsets: Dict[int, int] = {}
    for oid in sorted(updated_objs.keys()):
        offsets[oid] = len(buf)
        buf.extend(f"{oid} 0 obj\n".encode("ascii"))
        buf.extend(updated_objs[oid])
        buf.extend(b"\nendobj\n")

    xref_offset = len(buf)
    buf.extend(b"xref\n")
    sorted_ids = sorted(offsets.keys())
    groups: List[List[int]] = []
    for oid in sorted_ids:
        if not groups or oid != groups[-1][-1] + 1:
            groups.append([oid])
        else:
            groups[-1].append(oid)

    for grp in groups:
        buf.extend(f"{grp[0]} {len(grp)}\n".encode("ascii"))
        for oid in grp:
            buf.extend(f"{offsets[oid]:010d} 00000 n \n".encode("ascii"))

    info_line = f"/Info {m_info.group(1).decode('ascii')}\n" if m_info else ""
    id_line = f"/ID {m_id.group(1).decode('latin1')}\n" if m_id else ""
    trailer_str = (
        "trailer\n<<\n"
        f"/Size {next_obj_id}\n"
        f"/Root {root_id} 0 R\n"
        f"{info_line}"
        f"/Prev {old_startxref}\n"
        f"{id_line}"
        ">>\n"
        f"startxref\n{xref_offset}\n%%EOF\n"
    )
    buf.extend(trailer_str.encode("latin1"))
    pdf_path.write_bytes(bytes(buf))


def _add_running_headers_and_footers_fitz(
    doc: Any,
    header_title: str,
    skip_first_page: bool = False,
) -> None:
    """Stamp clean running header & right-aligned measured page number footer across pages."""
    font_path = find_cjk_font_path(prefer_bold=False)
    font_obj: Any = None
    use_fontfile = False
    if font_path is not None:
        try:
            font_obj = fitz.Font(fontfile=str(font_path))
            use_fontfile = True
        except Exception:
            font_obj = None
    if font_obj is None:
        try:
            font_obj = fitz.Font("china-s")
        except Exception:
            font_obj = None

    margin_x = 39.7  # 14mm horizontal page margin
    fontsize = 8.0
    total = len(doc)
    for idx in range(total):
        if skip_first_page and idx == 0 and total > 1:
            continue
        page = doc[idx]
        pw, ph = page.rect.width, page.rect.height
        if use_fontfile and font_path is not None:
            page.insert_font(fontname="starnote_cjk", fontfile=str(font_path))
            fname = "starnote_cjk"
        else:
            fname = "china-s"

        page.insert_text(
            fitz.Point(margin_x, 24.0),
            header_title[:56],
            fontname=fname,
            fontsize=fontsize,
            color=(0.45, 0.50, 0.57),
        )
        pg_label = f"第 {idx + 1} / {total} 页"
        if font_obj is not None:
            try:
                label_w = float(font_obj.text_length(pg_label, fontsize=fontsize))
            except Exception:
                label_w = len(pg_label) * fontsize * 0.72
        else:
            label_w = len(pg_label) * fontsize * 0.72
        pg_x = max(margin_x, pw - margin_x - label_w)
        page.insert_text(
            fitz.Point(pg_x, ph - 19.0),
            pg_label,
            fontname=fname,
            fontsize=fontsize,
            color=(0.45, 0.50, 0.57),
        )


def _scan_toc_tokens_fitz(doc: Any) -> Dict[str, Tuple[int, float]]:
    token_locations: Dict[str, Tuple[int, float]] = {}
    anchor_re = re.compile(r"\[\[TOC:([^\]]+)\]\]")

    for pno in range(len(doc)):
        page = doc[pno]
        text = page.get_text("text") or ""
        for m in anchor_re.finditer(text):
            tok = m.group(1)
            if tok not in token_locations:
                rects = page.search_for(f"[[TOC:{tok}]]")
                y_pt = max(0.0, rects[0].y0 - 6.0) if rects else 34.0
                token_locations[tok] = (pno + 1, y_pt)
    return token_locations


def _resolve_outline_destinations_fitz(
    doc: Any,
    outline_spec: Sequence[Dict[str, Any]],
    token_locations: Optional[Dict[str, Tuple[int, float]]] = None,
) -> List[List[Any]]:
    """
    Build PyMuPDF `set_toc()` entries with explicit X=0 destination (`fitz.Point(0.0, y_pt)`)
    instead of PyMuPDF's legacy default X=72 offset.
    """
    if token_locations is None:
        token_locations = _scan_toc_tokens_fitz(doc)

    toc_entries: List[List[Any]] = []
    last_page = 1
    prev_lvl = 0
    for item in outline_spec:
        tok = str(item.get("token", ""))
        lvl = int(item.get("level", 1))
        if lvl > prev_lvl + 1:
            lvl = prev_lvl + 1
        if tok in token_locations:
            pg, y_pt = token_locations[tok]
            last_page = max(last_page, pg)
        else:
            pg, y_pt = last_page, 34.0
            needle = str(item.get("match", "") or item.get("title", "")).strip()
            if needle:
                for pno in range(last_page - 1, len(doc)):
                    rects = doc[pno].search_for(needle[:18])
                    if rects:
                        pg = pno + 1
                        y_pt = max(0.0, rects[0].y0 - 6.0)
                        last_page = pg
                        break
        dest = {
            "kind": fitz.LINK_GOTO,
            "page": max(0, pg - 1),
            "to": fitz.Point(0.0, float(y_pt)),
            "zoom": 0.0,
        }
        toc_entries.append([lvl, str(item["title"]), pg, dest])
        prev_lvl = lvl
    return toc_entries


def render_html_to_pdf_via_browser(
    out_pdf: Path,
    html_str: str,
    outline_spec: Sequence[Dict[str, Any]],
    header_title: str,
    meta_dir: Path,
    author: str = "ppt-to-starnote-notes",
    has_cover: bool = False,
    out_token_pages: Optional[Dict[str, int]] = None,
) -> Tuple[int, int]:
    """Render styled HTML via headless Chrome/Edge and stamp PyMuPDF native /Outlines + headers/footers."""
    browser = find_headless_browser()
    if browser is None:
        raise RuntimeError("未找到 Chrome 或 Edge 无头浏览器。")
    if fitz is None:
        raise RuntimeError("当前 Python 环境缺少 PyMuPDF (fitz)。")

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    meta_dir.mkdir(parents=True, exist_ok=True)
    tmp_html = meta_dir / f"_pdf_src_{safe_filename(out_pdf.stem)}.html"
    tmp_raw = meta_dir / f"_pdf_raw_{safe_filename(out_pdf.stem)}.pdf"
    tmp_html.write_text(html_str, encoding="utf-8")
    if tmp_raw.exists():
        tmp_raw.unlink()

    cmd = [
        str(browser),
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        "--run-all-compositor-stages-before-draw",
        "--virtual-time-budget=25000",
        f"--print-to-pdf={tmp_raw}",
        tmp_html.resolve().as_uri(),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
    if res.returncode != 0 or not tmp_raw.exists():
        raise RuntimeError(f"无头浏览器导出 PDF 失败 (code={res.returncode}): {res.stderr[:400]}")

    doc = fitz.open(str(tmp_raw))
    token_locations = _scan_toc_tokens_fitz(doc)
    token_pages = {k: v[0] for k, v in token_locations.items()}

    if "[[PG:" in html_str:
        doc.close()
        html_pass2 = re.sub(
            r"\[\[PG:([^\]]+)\]\]",
            lambda m: str(token_pages.get(m.group(1), "?")),
            html_str,
        )
        tmp_html.write_text(html_pass2, encoding="utf-8")
        if tmp_raw.exists():
            tmp_raw.unlink()
        res2 = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
        if res2.returncode != 0 or not tmp_raw.exists():
            raise RuntimeError(f"无头浏览器二次导出 PDF 失败 (code={res2.returncode}): {res2.stderr[:400]}")
        doc = fitz.open(str(tmp_raw))
        token_locations = _scan_toc_tokens_fitz(doc)
        token_pages = {k: v[0] for k, v in token_locations.items()}

    if out_token_pages is not None:
        out_token_pages.update(token_pages)

    toc_entries = _resolve_outline_destinations_fitz(doc, outline_spec, token_locations=token_locations)
    _add_running_headers_and_footers_fitz(doc, header_title, skip_first_page=has_cover)
    if toc_entries:
        # collapse=2 keeps Level 1 chapters OPEN and collapses Level 2 sections (matching Qt engine)
        doc.set_toc(toc_entries, collapse=2)
    doc.set_metadata({
        "title": header_title,
        "author": author,
        "subject": "course ppt v5 StarNote 复习笔记（MathML · 内联 SVG · 原生分层书签）",
    })
    doc.xref_set_key(doc.pdf_catalog(), "PageMode", "/UseOutlines")
    try:
        doc.subset_fonts()
    except Exception as exc:
        print(f"[WARN] PyMuPDF 字体子集化失败（将继续保存未子集化 PDF）: {exc}", file=sys.stderr)
    doc.save(str(out_pdf), deflate=True, garbage=3)
    total_pages = len(doc)
    max_depth = max((int(e[0]) for e in toc_entries), default=0)
    doc.close()

    for tmp_f in (tmp_raw, tmp_html):
        try:
            if tmp_f.exists():
                tmp_f.unlink()
        except Exception:
            pass
    return total_pages, max_depth
