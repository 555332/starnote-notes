"""
Portrait A4 StarNote PDF Compiler & Verifier for v5.0.

Key guarantees:
- Auto-merges split shards (ch04a.json + ch04b.json) by chapter_num; seamlessly auto-migrates
  v4 JSONs into v5 in memory when needed (zero data loss).
- Headless Edge/Chrome A4 PDF rendering with native MathML Core & crisp inline SVG diagrams.
- Two-pass [[PG:...]] syllabus page-number resolution.
- Native PyMuPDF 2/3-level /Outlines with L1 OPEN, L2 COLLAPSED (collapse=2), and X=0.0
  destination (fitz.Point(0.0, y_pt)).
- Strict HTML & PDF verification (--verify): checks zero duplicate DOM IDs, valid HTML tags,
  zero external CDN links, valid PDF outlines & collapse state, and renders verify_pdf_sheet.png.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf as fitz
from PIL import Image, ImageDraw, ImageFont

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None  # type: ignore

from ..schema.migrate import migrate_v4_chapter_to_v5, migrate_v4_config_to_v5
from ..schema.model import SCHEMA_VERSION
from .web_app import build_v5_html_document, export_web_app

BROWSER_CANDIDATES = [
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
]


def natural_sort_key(text: str) -> List[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name)).strip("_")
    return cleaned[:56] or "starnote"


def find_headless_browser() -> Optional[Path]:
    for p in BROWSER_CANDIDATES:
        if p.exists():
            return p
    for name in ("msedge", "chrome", "google-chrome", "chromium", "chromium-browser"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None


def load_course_config_v5(
    workspace: Path,
    meta_dir: Path,
    config_arg: str = "",
    course_name_arg: str = "",
    out_prefix_arg: str = "",
) -> Dict[str, Any]:
    cfg: Dict[str, Any] = {}
    cands: List[Path] = []
    if config_arg:
        cands.append(Path(config_arg))
    cands.extend([workspace / "course_config.json", meta_dir / "course_config.json"])
    for cand in cands:
        if cand.exists():
            raw = json.loads(cand.read_text(encoding="utf-8"))
            cfg = migrate_v4_config_to_v5(raw)
            break
    course_name = course_name_arg or cfg.get("course_name") or (workspace.name if workspace.name not in (".", "") else "课程")
    cfg["schema_version"] = SCHEMA_VERSION
    cfg["course_name"] = course_name
    cfg["subtitle"] = cfg.get("subtitle") or "StarNote v5 · MathML · 矢量图示 · 教练合一复习笔记"
    cfg["author"] = cfg.get("author") or "ppt-to-starnote-notes-v5"
    cfg["out_prefix"] = out_prefix_arg or cfg.get("out_prefix") or f"{course_name}复习笔记_v5"
    if not isinstance(cfg.get("appendix"), dict):
        cfg["appendix"] = {}
    return cfg


def load_and_merge_chapters_v5(
    data_dir: Path,
    only_chapter: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """Load all chapter JSONs from data_dir, auto-migrating v4 -> v5 if needed, and merge shards."""
    data_dir = Path(data_dir)
    if not data_dir.exists():
        raise FileNotFoundError(f"章节 JSON 目录不存在: {data_dir}")
    files = sorted(data_dir.glob("*.json"), key=lambda p: natural_sort_key(p.name))
    if not files:
        raise FileNotFoundError(f"章节 JSON 目录为空: {data_dir}")

    grouped: Dict[int, List[Dict[str, Any]]] = {}
    for fp in files:
        raw = json.loads(fp.read_text(encoding="utf-8"))
        if not isinstance(raw, dict) or "chapter_num" not in raw:
            continue
        ch_v5 = migrate_v4_chapter_to_v5(raw) if raw.get("schema_version") != SCHEMA_VERSION else raw
        ch_num = int(ch_v5["chapter_num"])
        if only_chapter is not None and ch_num != only_chapter:
            continue
        grouped.setdefault(ch_num, []).append(ch_v5)

    merged: List[Dict[str, Any]] = []
    for ch_num, shards in sorted(grouped.items()):
        if len(shards) == 1:
            merged.append(shards[0])
            continue
        base = dict(shards[0])
        sec_index: Dict[str, Dict[str, Any]] = {}
        merged_secs: List[Dict[str, Any]] = []
        for sh in shards:
            for sec in sh.get("sections") or []:
                sid = str(sec.get("sec_id") or "").strip()
                if sid and sid in sec_index:
                    ex_sec = sec_index[sid]
                    ex_sec["knowledge_points"] = list(ex_sec.get("knowledge_points") or []) + list(sec.get("knowledge_points") or [])
                    ex_sec["exercises"] = list(ex_sec.get("exercises") or []) + list(sec.get("exercises") or [])
                else:
                    ns = dict(sec)
                    if sid:
                        sec_index[sid] = ns
                    merged_secs.append(ns)
        base["sections"] = merged_secs
        for list_k in ("mock_exercises", "exercise_refs", "terms", "formulas", "comparisons", "uncertainties"):
            comb: List[Any] = []
            for sh in shards:
                comb.extend(sh.get(list_k) or [])
            base[list_k] = comb
        merged.append(base)
    return merged


# ---------------------------------------------------------------------------
# PyMuPDF Running Headers/Footers + Token Scan + L1-open / L2-collapsed /Outlines
# ---------------------------------------------------------------------------

def _scan_toc_tokens(doc: fitz.Document) -> Dict[str, Tuple[int, float]]:
    locs: Dict[str, Tuple[int, float]] = {}
    pat = re.compile(r"\[\[TOC:([^\]]+)\]\]")
    for pno in range(len(doc)):
        page = doc[pno]
        txt = page.get_text("text") or ""
        for m in pat.finditer(txt):
            tok = m.group(1)
            if tok not in locs:
                rects = page.search_for(f"[[TOC:{tok}]]")
                y_pt = max(0.0, float(rects[0].y0) - 6.0) if rects else 34.0
                locs[tok] = (pno + 1, y_pt)
    return locs


def _build_toc_entries(
    doc: fitz.Document,
    outline_spec: Sequence[Dict[str, Any]],
    token_locations: Dict[str, Tuple[int, float]],
) -> List[List[Any]]:
    entries: List[List[Any]] = []
    last_pg = 1
    prev_lvl = 0
    for item in outline_spec:
        tok = str(item.get("token") or "")
        lvl = int(item.get("level", 1))
        if lvl > prev_lvl + 1:
            lvl = prev_lvl + 1
        if tok in token_locations:
            pg, y_pt = token_locations[tok]
            last_pg = max(last_pg, pg)
        else:
            pg, y_pt = last_pg, 34.0
            needle = str(item.get("match") or item.get("title") or "").strip()
            if needle:
                for pno in range(last_pg - 1, len(doc)):
                    rects = doc[pno].search_for(needle[:18])
                    if rects:
                        pg = pno + 1
                        y_pt = max(0.0, float(rects[0].y0) - 6.0)
                        last_pg = pg
                        break
        # Explicit X=0.0 destination (fitz.Point(0.0, y_pt)); omit 'collapse' key so set_toc(..., collapse=2)
        # keeps L1 OPEN (/Count > 0) and L2 COLLAPSED (/Count < 0)!
        dest = {
            "kind": fitz.LINK_GOTO,
            "page": max(0, pg - 1),
            "to": fitz.Point(0.0, float(y_pt)),
        }
        entries.append([lvl, str(item["title"]), pg, dest])
        prev_lvl = lvl
    return entries


def _stamp_headers_footers(doc: fitz.Document, header_title: str) -> None:
    font_path = Path(r"C:\Windows\Fonts\msyh.ttc")
    total = len(doc)
    for idx in range(total):
        page = doc[idx]
        pw, ph = page.rect.width, page.rect.height
        if font_path.exists():
            page.insert_font(fontname="msyh", fontfile=str(font_path))
            fname = "msyh"
        else:
            fname = "china-s"
        page.insert_text(
            fitz.Point(39.7, 24.0),
            header_title[:56],
            fontname=fname,
            fontsize=8.0,
            color=(0.42, 0.48, 0.55),
        )
        page.insert_text(
            fitz.Point(pw - 102.0, ph - 18.0),
            f"第 {idx + 1} / {total} 页",
            fontname=fname,
            fontsize=8.0,
            color=(0.42, 0.48, 0.55),
        )


def render_html_to_pdf(
    out_pdf: Path,
    html_str: str,
    outline_spec: Sequence[Dict[str, Any]],
    header_title: str,
    meta_dir: Path,
    author: str = "ppt-to-starnote-notes-v5",
) -> Tuple[int, int]:
    """Print HTML via headless Edge/Chrome, resolve two-pass [[PG:...]], and write L1-open/L2-collapsed /Outlines."""
    browser = find_headless_browser()
    if browser is None:
        raise RuntimeError("未找到本机 Edge 或 Chrome 无头浏览器，无法渲染 PDF。")

    out_pdf = Path(out_pdf).resolve()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    meta_dir = Path(meta_dir).resolve()
    meta_dir.mkdir(parents=True, exist_ok=True)

    tmp_html = meta_dir / f"_v5_src_{safe_filename(out_pdf.stem)}.html"
    tmp_raw = meta_dir / f"_v5_raw_{safe_filename(out_pdf.stem)}.pdf"

    def _print_once(source_html: str) -> None:
        tmp_html.write_text(source_html, encoding="utf-8")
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
            raise RuntimeError(f"无头浏览器打印 PDF 失败 (code={res.returncode}): {res.stderr[:400]}")

    _print_once(html_str)
    doc = fitz.open(str(tmp_raw))
    tok_locs = _scan_toc_tokens(doc)
    tok_pages = {k: v[0] for k, v in tok_locs.items()}

    # Two-pass [[PG:...]] replacement for exact syllabus page numbers
    if "[[PG:" in html_str:
        doc.close()
        html_p2 = re.sub(r"\[\[PG:([^\]]+)\]\]", lambda m: str(tok_pages.get(m.group(1), "?")), html_str)
        _print_once(html_p2)
        doc = fitz.open(str(tmp_raw))
        tok_locs = _scan_toc_tokens(doc)

    toc_entries = _build_toc_entries(doc, outline_spec, tok_locs)
    _stamp_headers_footers(doc, header_title)
    if toc_entries:
        # collapse=2 -> Level 1 OPEN, Level 2 COLLAPSED (hiding L3 until expanded), all dests X=0.0
        doc.set_toc(toc_entries, collapse=2)

    doc.set_metadata({
        "title": header_title,
        "author": author,
        "subject": "StarNote v5 复习笔记（MathML · SVG 矢量图 · 原生分层书签）",
    })
    doc.xref_set_key(doc.pdf_catalog(), "PageMode", "/UseOutlines")
    try:
        doc.subset_fonts()
    except Exception:
        pass
    doc.save(str(out_pdf), deflate=True, garbage=3)
    total_pages = len(doc)
    max_depth = max((int(e[0]) for e in toc_entries), default=0)
    doc.close()

    for f in (tmp_raw, tmp_html):
        try:
            if f.exists():
                f.unlink()
        except Exception:
            pass
    return total_pages, max_depth


# ---------------------------------------------------------------------------
# Verification Utilities (HTML + PDF Outlines/Collapse/X=0 + Audit Sheet)
# ---------------------------------------------------------------------------

_VOID_TAGS = frozenset({
    "area", "base", "br", "col", "embed", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr", "mspace",
})
_SVG_SELF_OR_FOREIGN = frozenset({"svg", "math"})


class _StrictHtmlAuditor(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=False)
        self.ids: Dict[str, int] = {}
        self.external_cdn: List[str] = []
        self.stack: List[str] = []
        self.errors: List[str] = []
        self._in_raw_foreign = 0

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if "id" in attr_map and attr_map["id"]:
            did = attr_map["id"]
            self.ids[did] = self.ids.get(did, 0) + 1
        if t in ("script", "link"):
            url = attr_map.get("src") or attr_map.get("href") or ""
            if re.match(r"^https?://", url, re.IGNORECASE):
                self.external_cdn.append(url)
        if t in _SVG_SELF_OR_FOREIGN:
            self._in_raw_foreign += 1
            self.stack.append(t)
            return
        if self._in_raw_foreign > 0:
            return
        if t not in _VOID_TAGS:
            self.stack.append(t)

    def handle_startendtag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if "id" in attr_map and attr_map["id"]:
            did = attr_map["id"]
            self.ids[did] = self.ids.get(did, 0) + 1

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in _SVG_SELF_OR_FOREIGN:
            if self._in_raw_foreign > 0:
                self._in_raw_foreign -= 1
            if self.stack and self.stack[-1] == t:
                self.stack.pop()
            else:
                self.errors.append(f"不匹配的闭合标签 </{t}>")
            return
        if self._in_raw_foreign > 0 or t in _VOID_TAGS:
            return
        if not self.stack:
            self.errors.append(f"多余的闭合标签 </{t}>")
            return
        if self.stack[-1] == t:
            self.stack.pop()
        else:
            self.errors.append(f"标签嵌套错位: 期望 </{self.stack[-1]}>, 实际 </{t}>")


def verify_html_integrity(html_text: str) -> List[str]:
    """Verify HTML well-formedness, zero duplicate DOM IDs, and zero external CDN links."""
    auditor = _StrictHtmlAuditor()
    auditor.feed(html_text)
    auditor.close()
    errs = list(auditor.errors)
    if auditor.stack:
        errs.append(f"存在未闭合标签: {auditor.stack[:8]}")
    dup_ids = [k for k, v in auditor.ids.items() if v > 1]
    if dup_ids:
        errs.append(f"存在重复 DOM ID ({len(dup_ids)} 个): {dup_ids[:10]}")
    if auditor.external_cdn:
        errs.append(f"检测到外部 CDN 引用（违反 100% 离线要求）: {auditor.external_cdn[:5]}")
    return errs


def verify_pdf_v5(
    pdf_path: Path,
    min_outline_depth: int = 2,
    render_sheet_to: Optional[Path] = None,
) -> List[str]:
    """Verify PDF page count, native /Outlines hierarchy, L1 open / L2 collapsed, X=0 dest, and render sheet."""
    errs: List[str] = []
    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        return [f"{pdf_path.name}: 文件不存在"]

    doc = fitz.open(str(pdf_path))
    pg_count = len(doc)
    if pg_count <= 0:
        doc.close()
        return [f"{pdf_path.name}: 页数为 0"]

    toc = doc.get_toc(simple=False)
    if not toc:
        errs.append(f"{pdf_path.name}: 未检测到原生 PDF /Outlines")
    else:
        max_d = max(int(r[0]) for r in toc)
        if max_d < min_outline_depth:
            errs.append(f"{pdf_path.name}: 目录层级不足 (期望 >= {min_outline_depth}, 实际 {max_d})")
        prev_lvl = 0
        for row in toc:
            lvl, title, pg, info = int(row[0]), str(row[1]), int(row[2]), row[3] if len(row) > 3 else {}
            if not title.strip():
                errs.append(f"{pdf_path.name}: 存在空书签标题")
                break
            if pg < 1 or pg > pg_count:
                errs.append(f"{pdf_path.name}: 书签 '{title}' 页码越界 ({pg}/{pg_count})")
                break
            if lvl > prev_lvl + 1:
                errs.append(f"{pdf_path.name}: 书签 '{title}' 层级跳跃异常 ({prev_lvl} -> {lvl})")
                break
            if isinstance(info, dict) and "to" in info and info["to"] is not None:
                if abs(float(info["to"].x)) > 1.0:
                    errs.append(f"{pdf_path.name}: 书签 '{title}' X 目标不为 0 (x={info['to'].x})")
            if lvl == 1 and isinstance(info, dict) and info.get("collapse") is True:
                errs.append(f"{pdf_path.name}: 一级书签 '{title}' 不应默认折叠")
            if lvl == 2 and isinstance(info, dict) and info.get("collapse") is False:
                errs.append(f"{pdf_path.name}: 含子项的二级书签 '{title}' 应默认折叠")
            prev_lvl = lvl

    # Check zero leftover [[PG:...]] placeholders
    for pno in range(pg_count):
        if "[[PG:" in (doc[pno].get_text("text") or ""):
            errs.append(f"{pdf_path.name}: 第 {pno + 1} 页残留未替换的 [[PG:...]] 占位符")
            break

    if render_sheet_to is not None:
        sample = sorted({0, min(1, pg_count - 1), min(2, pg_count - 1), pg_count - 1})[:4]
        cell_w, cell_h = 540, 760
        cols = 2
        rows = (len(sample) + 1) // 2
        canvas = Image.new("RGB", (cols * cell_w + 48, rows * (cell_h + 36) + 32), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)
        font: Any = None
        for fp_f in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
            if os.path.exists(fp_f):
                try:
                    font = ImageFont.truetype(fp_f, 14)
                    break
                except Exception:
                    pass
        if font is None:
            font = ImageFont.load_default()
        for idx, pno in enumerate(sample):
            pg = doc[pno]
            sc = cell_w / max(1.0, pg.rect.width)
            pix = pg.get_pixmap(matrix=fitz.Matrix(sc, sc), alpha=False)
            im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            im.thumbnail((cell_w, cell_h), Image.Resampling.LANCZOS)
            r, c = divmod(idx, cols)
            x0, y0 = 16 + c * (cell_w + 16), 16 + r * (cell_h + 36)
            draw.text((x0 + 6, y0 + 2), f"{pdf_path.name} P.{pno + 1}/{pg_count}", fill=(20, 83, 45), font=font)
            canvas.paste(im, (x0, y0 + 24))
        render_sheet_to = Path(render_sheet_to)
        render_sheet_to.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(render_sheet_to, format="PNG", optimize=True)
    doc.close()

    if PdfReader is not None:
        try:
            reader = PdfReader(str(pdf_path))
            if reader.is_encrypted:
                errs.append(f"{pdf_path.name}: PDF 不应加密")
            elif not reader.outline:
                errs.append(f"{pdf_path.name}: pypdf 未读出原生 Outlines")
        except Exception as exc:
            errs.append(f"{pdf_path.name}: pypdf 校验失败 ({exc})")
    return errs


def compile_starnote_v5(
    workspace: Path,
    meta_dir: Optional[Path] = None,
    data_dir: Optional[Path] = None,
    config_path: str = "",
    course_name: str = "",
    out_prefix: str = "",
    out_dir: Optional[Path] = None,
    outline_depth: str = "auto",
    only_chapter: Optional[int] = None,
    export_pdf: bool = True,
    export_web: bool = False,
    verify: bool = False,
) -> Dict[str, Any]:
    """High-level v5 compilation entrypoint producing Portrait A4 PDF and/or Offline Interactive Web."""
    workspace = Path(workspace).resolve()
    meta_dir = Path(meta_dir).resolve() if meta_dir else (workspace / ".tmp" / "notes_build")
    data_dir = Path(data_dir).resolve() if data_dir else (meta_dir / "chapters")
    out_root = Path(out_dir).resolve() if out_dir else workspace

    cfg = load_course_config_v5(workspace, meta_dir, config_path, course_name, out_prefix)
    chapters = load_and_merge_chapters_v5(data_dir, only_chapter=only_chapter)
    prefix = cfg["out_prefix"]

    result: Dict[str, Any] = {
        "course_name": cfg["course_name"],
        "chapter_count": len(chapters),
        "pdf_path": None,
        "pdf_pages": 0,
        "pdf_outline_depth": 0,
        "web_path": None,
        "verify_errors": [],
        "verify_sheet": None,
    }

    if export_pdf:
        pdf_built = build_v5_html_document(
            chapters=chapters,
            cfg=cfg,
            workspace=workspace,
            for_pdf=True,
            outline_depth=outline_depth,
            include_appendix=(only_chapter is None),
        )
        if verify:
            result["verify_errors"].extend(verify_html_integrity(pdf_built["html"]))
        pdf_name = f"preview_ch{only_chapter:02d}.pdf" if only_chapter is not None else f"{prefix}.pdf"
        target_pdf = (meta_dir if only_chapter is not None else out_root) / pdf_name
        pages, max_d = render_html_to_pdf(
            out_pdf=target_pdf,
            html_str=pdf_built["html"],
            outline_spec=pdf_built["outline_spec"],
            header_title=cfg["course_name"],
            meta_dir=meta_dir,
            author=cfg["author"],
        )
        result["pdf_path"] = str(target_pdf)
        result["pdf_pages"] = pages
        result["pdf_outline_depth"] = max_d
        if verify:
            sheet_p = meta_dir / "verify_pdf_sheet.png"
            min_d = 2 if outline_depth == "2" else min(3, max(2, max_d))
            result["verify_errors"].extend(verify_pdf_v5(target_pdf, min_outline_depth=min_d, render_sheet_to=sheet_p))
            result["verify_sheet"] = str(sheet_p)

    if export_web:
        web_name = f"preview_ch{only_chapter:02d}.html" if only_chapter is not None else f"{prefix}_网页版.html"
        target_html = (meta_dir if only_chapter is not None else out_root) / web_name
        export_web_app(
            chapters=chapters,
            cfg=cfg,
            workspace=workspace,
            out_html=target_html,
            outline_depth=outline_depth,
            include_appendix=(only_chapter is None),
        )
        result["web_path"] = str(target_html)
        if verify:
            result["verify_errors"].extend(verify_html_integrity(target_html.read_text(encoding="utf-8")))

    return result
