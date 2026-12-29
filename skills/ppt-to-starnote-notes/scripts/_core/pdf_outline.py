#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Headless Chromium/Edge HTML->PDF compiler with isolated profile, CSS @page headers, and PyMuPDF /Outlines."""

from __future__ import annotations

from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:
    import pymupdf as fitz  # type: ignore
except Exception:
    try:
        import fitz  # type: ignore
    except Exception:
        fitz = None  # type: ignore

from .state_io import safe_filename

PAGE_W_PT, PAGE_H_PT = 595.0, 842.0
_RE_TOC_ANCHOR = re.compile(r"\[\[TOC:([^\]]+)\]\]")
_RE_PG_REF = re.compile(r"\[\[PG:([^\]]+)\]\]")

BROWSER_CANDIDATES = (
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
    Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
)


def find_headless_browser() -> Optional[Path]:
    for p in BROWSER_CANDIDATES:
        if p.exists():
            return p
    for name in ("chrome", "google-chrome", "msedge", "chromium", "chromium-browser"):
        if hit := shutil.which(name):
            return Path(hit)
    return None


def _inject_running_header_css(html_str: str, header_title: str, skip_first_page: bool = False) -> str:
    """Inject Chrome-native CSS @page margin boxes (0 ms Python overhead vs PyMuPDF TTF stamping)."""
    # Escape backslashes, quotes, newlines, and `</` so titles can never break out of `<style>`.
    safe_title = re.sub(r"[\r\n]+", " ", str(header_title or "")[:56])
    safe_title = safe_title.replace("\\", "\\\\").replace('"', '\\"').replace("</", r"<\/")
    first_rule = "@page :first { @top-left { content: none; } @bottom-right { content: none; } }" if skip_first_page else ""
    font = 'font-size:8pt;color:#64748B;font-family:"Microsoft YaHei","PingFang SC",sans-serif;'
    css = (
        f'<style>@page {{@top-left{{content:"{safe_title}";{font}vertical-align:bottom;padding-bottom:4mm;}}'
        f'@bottom-right{{content:"第 " counter(page) " / " counter(pages) " 页";{font}vertical-align:top;padding-top:4mm;}}}}'
        f"{first_rule}</style>"
    )
    idx = html_str.lower().find("</head>")
    return (html_str[:idx] + css + html_str[idx:]) if idx != -1 else (css + html_str)


def _scan_toc_tokens_fitz(doc: Any) -> Dict[str, Tuple[int, float]]:
    """Single-pass span scan for [[TOC:...]] anchors (avoids per-token page.search_for)."""
    locs: Dict[str, Tuple[int, float]] = {}
    for pno in range(len(doc)):
        for blk in doc[pno].get_text("dict").get("blocks", ()):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", ()):
                line_txt = "".join(sp.get("text", "") for sp in ln.get("spans", ()))
                if "[[TOC:" not in line_txt:
                    continue
                y0 = max(0.0, float(ln["bbox"][1]) - 6.0) if ln.get("bbox") else 34.0
                for m in _RE_TOC_ANCHOR.finditer(line_txt):
                    locs.setdefault(m.group(1), (pno + 1, y0))
    return locs


def _resolve_outline_destinations_fitz(
    doc: Any, outline_spec: Sequence[Dict[str, Any]], token_locations: Optional[Dict[str, Tuple[int, float]]] = None,
) -> List[List[Any]]:
    """Build PyMuPDF set_toc() entries with explicit X=0 destination and clamped level >= 1."""
    locs = _scan_toc_tokens_fitz(doc) if token_locations is None else token_locations
    entries: List[List[Any]] = []
    last_page, prev_lvl = 1, 0
    for item in outline_spec:
        tok = str(item.get("token", ""))
        lvl = max(1, min(int(item.get("level", 1)), prev_lvl + 1))
        if tok in locs:
            pg, y_pt = locs[tok]
            last_page = max(last_page, pg)
        else:
            pg, y_pt = last_page, 34.0
            if needle := str(item.get("match") or item.get("title") or "").strip():
                for pno in range(last_page - 1, len(doc)):
                    if rects := doc[pno].search_for(needle[:18]):
                        pg, y_pt, last_page = pno + 1, max(0.0, rects[0].y0 - 6.0), pno + 1
                        break
        dest = {"kind": fitz.LINK_GOTO, "page": max(0, pg - 1), "to": fitz.Point(0.0, float(y_pt)), "zoom": 0.0}
        entries.append([lvl, str(item["title"]), pg, dest])
        prev_lvl = lvl
    return entries


def _run_chrome_print(browser: Path, tmp_html: Path, tmp_raw: Path, profile_dir: Path) -> None:
    if tmp_raw.exists():
        tmp_raw.unlink()
    cmd = [
        str(browser), "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
        "--no-first-run", "--no-default-browser-check", "--disable-extensions",
        "--disable-background-networking", "--disable-sync",
        "--run-all-compositor-stages-before-draw",
        f"--user-data-dir={profile_dir}", f"--print-to-pdf={tmp_raw}",
        tmp_html.resolve().as_uri(),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
    if res.returncode != 0 or not tmp_raw.exists():
        raise RuntimeError(f"无头浏览器导出 PDF 失败 (code={res.returncode}): {res.stderr[:400]}")


def render_html_to_pdf_via_browser(
    out_pdf: Path, html_str: str, outline_spec: Sequence[Dict[str, Any]], header_title: str,
    meta_dir: Path, author: str = "ppt-to-starnote-notes", has_cover: bool = False,
    out_token_pages: Optional[Dict[str, int]] = None,
) -> Tuple[int, int]:
    """Render styled HTML via headless Chrome/Edge with native @page headers & PyMuPDF /Outlines."""
    browser = find_headless_browser()
    if browser is None:
        raise RuntimeError("未找到 Chrome 或 Edge 无头浏览器。")
    if fitz is None:
        raise RuntimeError("当前 Python 环境缺少 PyMuPDF (fitz)。")

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    meta_dir.mkdir(parents=True, exist_ok=True)
    styled_html = _inject_running_header_css(html_str, header_title, skip_first_page=has_cover)
    tmp_html = meta_dir / f"_pdf_src_{safe_filename(out_pdf.stem)}.html"
    tmp_raw = meta_dir / f"_pdf_raw_{safe_filename(out_pdf.stem)}.pdf"
    profile_dir = Path(tempfile.mkdtemp(prefix="starnote_chrome_"))
    try:
        tmp_html.write_text(styled_html, encoding="utf-8")
        _run_chrome_print(browser, tmp_html, tmp_raw, profile_dir)
        doc = fitz.open(str(tmp_raw))
        locs = _scan_toc_tokens_fitz(doc)
        token_pages = {k: v[0] for k, v in locs.items()}
        # Only pay for pass-2 Chrome cold-start when a [[PG:...]] references a real TOC anchor.
        if "[[PG:" in styled_html and any(m.group(1) in token_pages for m in _RE_PG_REF.finditer(styled_html)):
            doc.close()
            tmp_html.write_text(_RE_PG_REF.sub(lambda m: str(token_pages.get(m.group(1), m.group(0))), styled_html), encoding="utf-8")
            _run_chrome_print(browser, tmp_html, tmp_raw, profile_dir)
            doc = fitz.open(str(tmp_raw))
            locs = _scan_toc_tokens_fitz(doc)
            token_pages = {k: v[0] for k, v in locs.items()}
        if out_token_pages is not None:
            out_token_pages.update(token_pages)
        toc_entries = _resolve_outline_destinations_fitz(doc, outline_spec, token_locations=locs)
        if toc_entries:
            doc.set_toc(toc_entries, collapse=2)
        doc.set_metadata({"title": header_title, "author": author, "subject": "course ppt v6.5 StarNote 复习笔记（MathML · 内联 SVG · 原生分层书签）"})
        doc.xref_set_key(doc.pdf_catalog(), "PageMode", "/UseOutlines")
        doc.save(str(out_pdf), deflate=True, garbage=1)
        total_pages, max_depth = len(doc), max((int(e[0]) for e in toc_entries), default=0)
        doc.close()
        return total_pages, max_depth
    finally:
        for tmp_f in (tmp_raw, tmp_html):
            try:
                tmp_f.unlink(missing_ok=True)
            except OSError:
                pass
        shutil.rmtree(profile_dir, ignore_errors=True)
