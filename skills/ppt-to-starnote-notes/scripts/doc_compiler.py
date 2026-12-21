#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Course-agnostic StarNote Portrait A4 .pdf (with native 2/3-level /Outlines),
offline interactive WebP HTML (--web), and optional on-demand Word .docx (--with-docx)
compiler for ppt-to-starnote-notes (v4.5).

Modularized over `scripts/_core/` while preserving 100% of v4 CLI flags and public helpers:
- PyMuPDF outline collapse reconciled with Qt (L1 open, L2 collapsed, X=0 destination).
- Measured right-aligned page numbers & cross-platform CJK font fallback.
- Surfaces font-subsetting errors to stderr instead of silently swallowing exceptions.
- Filters non-chapter metadata JSONs during chapter discovery & merge.
- Atomic `build_state.json` updates & single-pass HTML template substitution.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from PIL import Image, ImageDraw

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _core.docx_export import (  # noqa: E402,F401
    _docx_footer_xml,
    _docx_styles_xml,
    _format_exam_suffix,
    verify_docx_file,
    write_docx_notes,
    write_uncertainties_docx,
)
from _core.imaging import find_cjk_font_path, load_pil_font  # noqa: E402
from _core.pdf_outline import (  # noqa: E402,F401
    BROWSER_CANDIDATES,
    PAGE_H_PT,
    PAGE_W_PT,
    OutlineNode,
    TocLinkRect,
    _add_running_headers_and_footers_fitz,
    _pdf_utf16_hex,
    _resolve_outline_destinations_fitz,
    _scan_toc_tokens_fitz,
    find_headless_browser,
    inject_pdf_outlines_and_links,
    render_html_to_pdf_via_browser,
)
from _core.rich_text import (  # noqa: E402,F401
    _clean_chapter_title,
    _protect_code_plus_tokens,
    _restore_code_plus_tokens,
    format_chapter_heading,
    strip_rich_markup,
)
from _core.schema_spec import (  # noqa: E402,F401
    DEFAULT_SIX_DIM_INDEX,
    DIR_SLIDE_EXACT,
    DIR_SLIDE_PAT,
    FORBIDDEN_PATTERNS as FORBIDDEN_TEXT_PATTERNS,
    NON_CHAPTER_JSON_NAMES,
    compact_orig_caption,
    is_dir_or_cover_slide,
)
from _core.state_io import (  # noqa: E402,F401
    natural_sort_key,
    now_iso,
    rel_to_workspace,
    safe_filename,
    safe_workspace_relpath,
    setup_win32_utf8_stdio,
    update_build_state_section,
)
from _core.web_template import substitute_template  # noqa: E402

try:
    import pymupdf as fitz  # type: ignore
except Exception:
    try:
        import fitz  # type: ignore
    except Exception:
        fitz = None  # type: ignore

try:
    from pypdf import PdfReader  # type: ignore
except Exception:
    PdfReader = None  # type: ignore

_PYSIDE6_IMPORT_ERR: Optional[Exception] = None
try:
    from PySide6.QtCore import QModelIndex, QPointF, QRectF, QSize, Qt
    from PySide6.QtGui import (
        QColor,
        QFont,
        QFontDatabase,
        QFontMetrics,
        QImage,
        QPageLayout,
        QPageSize,
        QPainter,
        QPdfWriter,
        QPen,
    )
    from PySide6.QtPdf import QPdfBookmarkModel, QPdfDocument
    from PySide6.QtWidgets import QApplication
except Exception as _qt_exc:  # pragma: no cover - optional when using HTML+PyMuPDF engine
    _PYSIDE6_IMPORT_ERR = _qt_exc
    QModelIndex = QPointF = QRectF = QSize = Qt = Any  # type: ignore
    QColor = QFont = QFontDatabase = QFontMetrics = QImage = Any  # type: ignore
    QPageLayout = QPageSize = QPainter = QPdfWriter = QPen = Any  # type: ignore
    QPdfBookmarkModel = QPdfDocument = QApplication = Any  # type: ignore

setup_win32_utf8_stdio()


def init_qt() -> Any:
    if _PYSIDE6_IMPORT_ERR is not None:
        raise RuntimeError(
            f"当前 Python 环境缺少 PySide6（{_PYSIDE6_IMPORT_ERR}），无法执行 Qt PDF 渲染；"
            "请安装 PyMuPDF + Edge/Chrome，或使用 --no-pdf --web 仅生成网页版。"
        )
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    for fp in (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\consola.ttf",
    ):
        if os.path.exists(fp):
            QFontDatabase.addApplicationFont(fp)
    cjk_fp = find_cjk_font_path(prefer_bold=False)
    if cjk_fp is not None:
        QFontDatabase.addApplicationFont(str(cjk_fp))
    return app


def load_course_config(
    workspace: Path,
    meta_dir: Path,
    config_arg: str,
    course_name_arg: str,
    out_prefix_arg: str,
) -> Dict[str, Any]:
    cfg: Dict[str, Any] = {}
    candidates: List[Path] = []
    if config_arg:
        cp = Path(config_arg)
        candidates.append(cp if cp.is_absolute() else (workspace / cp))
    candidates.extend([workspace / "course_config.json", meta_dir / "course_config.json"])
    for cand in candidates:
        if cand.exists():
            try:
                loaded = json.loads(cand.read_text(encoding="utf-8"))
                if isinstance(loaded, dict):
                    cfg = loaded
                    break
            except Exception as exc:
                print(f"[WARN] 无法读取配置文件 {cand}: {exc}")

    course_name = course_name_arg or cfg.get("course_name") or (workspace.name if workspace.name not in (".", "") else "课程")
    cfg["course_name"] = course_name
    cfg["subtitle"] = cfg.get("subtitle") or "StarNote 精选配图 · 重点高亮 · 教练合一复习笔记"
    cfg["author"] = cfg.get("author") or "course ppt v5"
    cfg["out_prefix"] = out_prefix_arg or cfg.get("out_prefix") or f"{course_name}复习笔记"
    cfg["six_dim_index"] = cfg.get("six_dim_index") or DEFAULT_SIX_DIM_INDEX
    cfg["appendix"] = cfg.get("appendix") if isinstance(cfg.get("appendix"), dict) else {}
    return cfg


def dedup_list(lst: List[Any]) -> List[Any]:
    seen = set()
    out = []
    for x in lst:
        key = json.dumps(x, ensure_ascii=False, sort_keys=True) if isinstance(x, (dict, list)) else str(x)
        if key not in seen:
            seen.add(key)
            out.append(x)
    return out


def _is_chapter_json_doc(data: Any) -> bool:
    if not isinstance(data, dict):
        return False
    ch_num = data.get("chapter_num")
    if not isinstance(ch_num, int) or isinstance(ch_num, bool):
        return False
    if not isinstance(data.get("sections"), list):
        return False
    return True


def load_and_merge_chapters(data_dir: Path, only_chapter: Optional[int] = None) -> List[Dict[str, Any]]:
    if not data_dir.exists():
        raise FileNotFoundError(f"章节 JSON 目录不存在: {data_dir}")
    files = sorted(
        (p for p in data_dir.glob("*.json") if p.name.lower() not in NON_CHAPTER_JSON_NAMES),
        key=lambda p: natural_sort_key(p.name),
    )
    if not files:
        raise FileNotFoundError(f"章节 JSON 目录为空: {data_dir}")

    grouped: Dict[int, List[Dict[str, Any]]] = {}
    for fp in files:
        try:
            data = json.loads(fp.read_text(encoding="utf-8"))
        except Exception as exc:
            print(f"[WARN] 跳过无法解析的 JSON 文件 {fp.name}: {exc}", file=sys.stderr)
            continue
        if not _is_chapter_json_doc(data):
            print(f"[WARN] 跳过非章节元数据 JSON 文件: {fp.name}", file=sys.stderr)
            continue
        ch_num = int(data["chapter_num"])
        if only_chapter is not None and ch_num != only_chapter:
            continue
        grouped.setdefault(ch_num, []).append(data)

    merged_chapters: List[Dict[str, Any]] = []
    for ch_num, shards in sorted(grouped.items()):
        if len(shards) == 1:
            ch = shards[0]
            if "protocols" not in ch and "mechanisms" in ch:
                ch["protocols"] = ch["mechanisms"]
            merged_chapters.append(ch)
            continue

        base = dict(shards[0])
        frameworks = [
            str(s.get("knowledge_framework") or "").strip()
            for s in shards
            if str(s.get("knowledge_framework") or "").strip()
        ]
        base["knowledge_framework"] = "\n".join(dedup_list(frameworks))
        ppt_ranges = [
            str(s.get("ppt_range") or "").strip()
            for s in shards
            if str(s.get("ppt_range") or "").strip()
        ]
        base["ppt_range"] = "；".join(dedup_list(ppt_ranges))
        for k in (
            "learning_objectives",
            "key_points_and_pitfalls",
            "coverage_table",
            "image_table",
            "aux_table",
            "terms",
            "formulas",
            "comparisons",
            "uncertainties",
            "exercises",
            "mock_exercises",
            "exercise_refs",
        ):
            combined: List[Any] = []
            for s in shards:
                combined.extend(s.get(k, []) or [])
            base[k] = dedup_list(combined)

        merged_sections: List[Dict[str, Any]] = []
        sec_index: Dict[str, Dict[str, Any]] = {}
        for s in shards:
            for sec in s.get("sections", []) or []:
                sid_key = str(sec.get("sec_id", "") or "").strip()
                if sid_key and sid_key in sec_index:
                    existing = sec_index[sid_key]
                    existing["knowledge_points"] = list(existing.get("knowledge_points") or []) + list(sec.get("knowledge_points") or [])
                    if str(sec.get("exam_level") or "").strip().lower() == "core":
                        existing["exam_level"] = "core"
                    elif not existing.get("exam_level") and sec.get("exam_level"):
                        existing["exam_level"] = sec["exam_level"]
                    if sec.get("named_exercises"):
                        existing["named_exercises"] = dedup_list(list(existing.get("named_exercises") or []) + list(sec["named_exercises"]))
                    if sec.get("exercises"):
                        existing["exercises"] = list(existing.get("exercises") or []) + list(sec["exercises"])
                    if sec.get("exercise_refs"):
                        existing["exercise_refs"] = dedup_list(list(existing.get("exercise_refs") or []) + list(sec["exercise_refs"]))
                    if sec.get("summary"):
                        cur_sum = existing.get("summary")
                        new_sum = sec["summary"]
                        if isinstance(cur_sum, list) or isinstance(new_sum, list):
                            cur_list = list(cur_sum) if isinstance(cur_sum, list) else ([cur_sum] if str(cur_sum or "").strip() else [])
                            new_list = list(new_sum) if isinstance(new_sum, list) else ([new_sum] if str(new_sum or "").strip() else [])
                            existing["summary"] = dedup_list([x for x in (cur_list + new_list) if str(x if x is not None else "").strip()])
                        else:
                            cur_s = str(cur_sum or "").strip()
                            new_s = str(new_sum or "").strip()
                            if new_s and new_s not in cur_s:
                                existing["summary"] = (cur_s + "\n" + new_s).strip() if cur_s else new_s
                else:
                    sec_copy = dict(sec)
                    sec_copy["knowledge_points"] = list(sec.get("knowledge_points") or [])
                    merged_sections.append(sec_copy)
                    if sid_key:
                        sec_index[sid_key] = sec_copy
        base["sections"] = merged_sections

        combined_proto: List[Any] = []
        for s in shards:
            combined_proto.extend((s.get("protocols") or s.get("mechanisms") or []))
        base["protocols"] = dedup_list(combined_proto)

        merged_sc: Dict[str, Any] = {"core": [], "exam": [], "named": []}
        sc_title = ""
        has_sc = False
        for s in shards:
            sc = s.get("syllabus_card")
            if isinstance(sc, dict):
                has_sc = True
                if not sc_title and sc.get("title"):
                    sc_title = str(sc["title"])
                for sk in ("core", "exam", "named"):
                    merged_sc[sk].extend(sc.get(sk) or [])
        if has_sc:
            if sc_title:
                merged_sc["title"] = sc_title
            for sk in ("core", "exam", "named"):
                merged_sc[sk] = dedup_list(merged_sc[sk])
            base["syllabus_card"] = merged_sc

        merged_chapters.append(base)

    if only_chapter is not None and not merged_chapters:
        raise ValueError(f"未在 {data_dir} 中找到第 {only_chapter} 章的 JSON 数据。")
    if not merged_chapters:
        raise FileNotFoundError(f"目录 {data_dir} 中未找到有效的章节 JSON 文件。")
    return merged_chapters


def collect_global_summaries(chapters: Sequence[Dict[str, Any]], cfg: Dict[str, Any]) -> Dict[str, Any]:
    terms: List[Dict[str, Any]] = []
    formulas: List[Dict[str, Any]] = []
    protocols: List[Dict[str, Any]] = []
    comparisons: List[Dict[str, Any]] = []
    uncertainties: List[Dict[str, Any]] = []
    pitfalls: List[Dict[str, str]] = []
    total_kps = 0
    total_orig = 0
    total_aux = 0
    total_exercises = 0

    for ch in chapters:
        ch_label = format_chapter_heading(ch["chapter_num"], ch["chapter_title"])
        total_exercises += len(ch.get("mock_exercises", []) or []) + len(ch.get("exercises", []) or [])
        for t in ch.get("terms", []) or []:
            terms.append({"chapter": ch_label, **t})
        for f in ch.get("formulas", []) or []:
            formulas.append({"chapter": ch_label, **f})
        for p in (ch.get("protocols") or ch.get("mechanisms") or []):
            protocols.append({"chapter": ch_label, **p})
        for c in ch.get("comparisons", []) or []:
            comparisons.append({"chapter": ch_label, **c})
        for u in ch.get("uncertainties", []) or []:
            uncertainties.append({"chapter": ch_label, **u})
        for pf in ch.get("key_points_and_pitfalls", []) or []:
            pitfalls.append({"chapter": ch_label, "kp": "全章重点", "detail": str(pf)})

        for sec in ch.get("sections", []) or []:
            total_exercises += len(sec.get("exercises", []) or [])
            for kp in sec.get("knowledge_points", []) or []:
                total_kps += 1
                total_orig += len(kp.get("original_images", []) or [])
                total_aux += len(kp.get("aux_figures", []) or [])
                total_exercises += len(kp.get("exercises", []) or [])
                for p in kp.get("pitfalls", []) or []:
                    pitfalls.append({"chapter": ch_label, "kp": f"{kp['kp_id']} {kp['kp_title']}", "detail": str(p)})

    six_dim: List[Dict[str, Any]] = []
    for dim in cfg["six_dim_index"]:
        label = dim["label"]
        kws = [str(k).lower() for k in dim.get("keywords", [])]
        matched: List[str] = []
        for ch in chapters:
            for sec in ch.get("sections", []) or []:
                for kp in sec.get("knowledge_points", []) or []:
                    blob = (
                        f"{kp.get('kp_title', '')} {kp.get('definition', '')} "
                        f"{kp.get('mechanism', '')} {' '.join(kp.get('formulas', []) or [])} "
                        f"{' '.join(kp.get('pitfalls', []) or [])}"
                    ).lower()
                    if any(kw in blob for kw in kws):
                        matched.append(f"第{ch['chapter_num']}章 {kp['kp_id']} {kp['kp_title']}")
        six_dim.append({
            "label": label,
            "count": len(matched),
            "items": matched[:40],
        })

    return {
        "terms": terms,
        "formulas": formulas,
        "protocols": protocols,
        "comparisons": comparisons,
        "uncertainties": uncertainties,
        "pitfalls": pitfalls,
        "six_dim": six_dim,
        "stats": {
            "chapters": len(chapters),
            "kps": total_kps,
            "original_images": total_orig,
            "aux_figures": total_aux,
            "exercises": total_exercises,
        },
    }


# ---------------------------------------------------------------------------
# 3-Pass Portrait A4 PDF Renderer Fallback (QPdfWriter + QPainter)
# ---------------------------------------------------------------------------

def render_blocks_to_pdf(
    out_pdf: Path,
    blocks: List[Dict[str, Any]],
    workspace: Path,
    footer_title: str,
    build_toc_links: bool = True,
) -> Tuple[int, List[OutlineNode]]:
    init_qt()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    dpi = 150
    w_px = int(round(PAGE_W_PT / 72.0 * dpi))
    h_px = int(round(PAGE_H_PT / 72.0 * dpi))
    ml, mr, mt, mb = 72, 72, 76, 78
    cw = w_px - ml - mr

    f_cover_title = QFont("Microsoft YaHei", 24, QFont.Weight.Bold)
    f_cover_sub = QFont("Microsoft YaHei", 13)
    f_h1 = QFont("Microsoft YaHei", 17, QFont.Weight.Bold)
    f_h2 = QFont("Microsoft YaHei", 13, QFont.Weight.Bold)
    f_h3 = QFont("Microsoft YaHei", 11, QFont.Weight.Bold)
    f_body = QFont("Microsoft YaHei", 9.5)
    f_bold = QFont("Microsoft YaHei", 9.5, QFont.Weight.Bold)
    f_small = QFont("Microsoft YaHei", 8.5)
    f_small_b = QFont("Microsoft YaHei", 8.5, QFont.Weight.Bold)

    metric_dev = QImage(1, 1, QImage.Format_ARGB32)
    dpm = int(round(dpi / 0.0254))
    metric_dev.setDotsPerMeterX(dpm)
    metric_dev.setDotsPerMeterY(dpm)

    fm_cache: Dict[int, QFontMetrics] = {}

    def get_fm(font: QFont) -> QFontMetrics:
        key = id(font)
        if key not in fm_cache:
            fm_cache[key] = QFontMetrics(font, metric_dev)
        return fm_cache[key]

    img_dim_cache: Dict[str, Tuple[int, int]] = {}

    def img_draw_size(
        rel_p: str,
        max_w_px: Optional[int] = None,
        max_h_px: int = 560,
        max_scale: float = 1.45,
    ) -> Tuple[int, int]:
        norm = str(rel_p).replace("\\", "/")
        if norm not in img_dim_cache:
            fp, err = safe_workspace_relpath(workspace, norm)
            if not err and fp is not None and fp.exists():
                try:
                    with Image.open(fp) as im:
                        img_dim_cache[norm] = im.size
                except Exception:
                    img_dim_cache[norm] = (600, 360)
            else:
                img_dim_cache[norm] = (600, 120)
        iw, ih = img_dim_cache[norm]
        target_w = cw if max_w_px is None else max_w_px
        sc = min(target_w / max(1, iw), max_h_px / max(1, ih), max_scale)
        return max(40, int(iw * sc)), max(30, int(ih * sc))

    def measure_text_rect(font: QFont, text: str, width: int) -> int:
        fm = get_fm(font)
        rect = fm.boundingRect(0, 0, max(40, width), 20000, Qt.TextWordWrap | Qt.AlignLeft, str(text))
        return max(fm.lineSpacing(), rect.height())

    def measure_table_parts(headers: Sequence[str], rows: Sequence[Sequence[Any]]) -> Tuple[List[int], int, List[int]]:
        n_cols = max(1, len(headers))
        col_w = cw // n_cols
        col_ws = [col_w] * n_cols
        col_ws[-1] += cw - sum(col_ws)
        hdr_h = max(34, max((measure_text_rect(f_small_b, str(h), col_ws[i] - 14) + 14) for i, h in enumerate(headers)))
        row_hs: List[int] = []
        for row in rows:
            rh = 28
            for i in range(n_cols):
                val = str(row[i]) if i < len(row) else ""
                rh = max(rh, measure_text_rect(f_small, val, col_ws[i] - 14) + 12)
            row_hs.append(rh)
        return col_ws, hdr_h, row_hs

    def measure_card_h(lines: List[Tuple[str, bool, str]]) -> int:
        total = 22
        for txt, is_b, _ in lines:
            font = f_bold if is_b else f_body
            total += measure_text_rect(font, txt, cw - 34) + 6
        return max(48, total)

    def run_pass(
        active_blocks: List[Dict[str, Any]],
        dry_run: bool,
        toc_page_map: Dict[str, Tuple[int, float]],
        total_pages_hint: int = 0,
        writer_path: Optional[Path] = None,
    ) -> Tuple[int, Dict[str, Tuple[int, float]], List[OutlineNode], List[TocLinkRect]]:
        writer: Optional[QPdfWriter] = None
        painter: Optional[QPainter] = None
        if not dry_run:
            assert writer_path is not None
            writer = QPdfWriter(str(writer_path))
            writer.setResolution(dpi)
            writer.setPageSize(QPageSize(QPageSize.A4))
            writer.setPageOrientation(QPageLayout.Portrait)
            painter = QPainter(writer)

        cur_page = 1
        y = mt
        anchor_pos: Dict[str, Tuple[int, float]] = {}
        outline_roots: List[OutlineNode] = []
        cur_ch_node: Optional[OutlineNode] = None
        cur_sec_node: Optional[OutlineNode] = None
        toc_rects: List[TocLinkRect] = []

        def draw_footer(pg: int) -> None:
            if painter is None:
                return
            painter.save()
            painter.setFont(f_small)
            painter.setPen(QColor("#64748B"))
            painter.drawLine(ml, h_px - mb + 14, w_px - mr, h_px - mb + 14)
            tot_str = f" / {total_pages_hint}" if total_pages_hint else ""
            painter.drawText(
                QRectF(ml, h_px - mb + 18, cw, 32),
                Qt.AlignCenter,
                f"{footer_title}    第 {pg}{tot_str} 页",
            )
            painter.restore()

        def new_page() -> None:
            nonlocal cur_page, y
            if not dry_run:
                draw_footer(cur_page)
                assert writer is not None
                writer.newPage()
            cur_page += 1
            y = mt

        def ensure_space(needed_h: int) -> None:
            if y + needed_h > h_px - mb:
                new_page()

        for blk in active_blocks:
            btype = blk["type"]
            if btype == "page_break":
                if y > mt + 10:
                    new_page()
                continue

            if btype == "cover":
                if y > mt + 10:
                    new_page()
                if not dry_run and painter is not None:
                    painter.save()
                    painter.fillRect(QRectF(ml, mt + 210, cw, 10), QColor("#14532D"))
                    painter.setFont(f_cover_title)
                    painter.setPen(QColor("#14532D"))
                    painter.drawText(QRectF(ml, mt + 260, cw, 180), Qt.AlignHCenter | Qt.TextWordWrap, blk["title"])
                    painter.setFont(f_cover_sub)
                    painter.setPen(QColor("#475569"))
                    painter.drawText(QRectF(ml, mt + 430, cw, 110), Qt.AlignHCenter | Qt.TextWordWrap, blk.get("subtitle", ""))
                    meta_lines = blk.get("meta_lines") or []
                    if blk.get("compact_cover", True):
                        if meta_lines:
                            painter.setPen(QPen(QColor("#CBD5E1"), 2))
                            painter.drawLine(ml + cw // 4, mt + 570, ml + cw - cw // 4, mt + 570)
                            painter.setFont(f_body)
                            painter.setPen(QColor("#64748B"))
                            painter.drawText(
                                QRectF(ml + 40, mt + 600, cw - 80, 140),
                                Qt.AlignHCenter | Qt.TextWordWrap,
                                "\n".join(meta_lines),
                            )
                    else:
                        box_y = mt + 560
                        painter.fillRect(QRectF(ml + 40, box_y, cw - 80, 220), QColor("#ECFDF5"))
                        painter.setPen(QPen(QColor("#14532D"), 3))
                        painter.drawRect(QRectF(ml + 40, box_y, cw - 80, 220))
                        painter.setFont(f_body)
                        painter.setPen(QColor("#1F2937"))
                        painter.drawText(
                            QRectF(ml + 70, box_y + 24, cw - 140, 175),
                            Qt.AlignLeft | Qt.TextWordWrap,
                            "\n".join(meta_lines),
                        )
                    painter.restore()
                if "anchor" in blk:
                    anchor_pos[blk["anchor"]] = (cur_page, float(mt))
                    outline_roots.append(OutlineNode(blk.get("outline_title", blk["title"]), cur_page, float(mt), 1))
                y = h_px - mb
                continue

            if btype == "toc_row":
                row_h = 38
                ensure_space(row_h)
                dst_anchor = blk["target_anchor"]
                dst_pg, dst_y = toc_page_map.get(dst_anchor, (1, float(mt)))
                if not dry_run and painter is not None:
                    painter.save()
                    if blk.get("indent", 0) == 0:
                        painter.fillRect(QRectF(ml, y, cw, row_h - 4), QColor("#F8FAFC"))
                        painter.setFont(f_bold)
                        painter.setPen(QColor("#14532D"))
                    else:
                        painter.setFont(f_body)
                        painter.setPen(QColor("#334155"))
                    x_off = ml + 14 + blk.get("indent", 0) * 24
                    painter.drawText(QRectF(x_off, y + 6, cw - 120, row_h - 8), Qt.AlignLeft | Qt.AlignVCenter, blk["label"])
                    painter.setPen(QColor("#64748B"))
                    painter.drawText(QRectF(ml, y + 6, cw - 14, row_h - 8), Qt.AlignRight | Qt.AlignVCenter, f"P.{dst_pg}")
                    painter.setPen(QPen(QColor("#E2E8F0"), 1))
                    painter.drawLine(ml, y + row_h - 4, ml + cw, y + row_h - 4)
                    painter.restore()
                if build_toc_links and dst_anchor in toc_page_map:
                    toc_rects.append(
                        TocLinkRect(
                            src_page=cur_page,
                            x_px=float(ml),
                            y_px=float(y),
                            w_px=float(cw),
                            h_px=float(row_h - 2),
                            dst_page=dst_pg,
                            dst_y_px=dst_y,
                        )
                    )
                y += row_h
                continue

            if btype == "h1":
                if blk.get("page_break") and y > mt + 10:
                    new_page()
                th = measure_text_rect(f_h1, blk["text"], cw - 20) + 28
                ensure_space(th + 55)
                if not dry_run and painter is not None:
                    painter.save()
                    painter.fillRect(QRectF(ml, y, 8, th - 10), QColor("#14532D"))
                    painter.fillRect(QRectF(ml + 8, y, cw - 8, th - 10), QColor("#ECFDF5"))
                    painter.setFont(f_h1)
                    painter.setPen(QColor("#14532D"))
                    painter.drawText(QRectF(ml + 20, y + 8, cw - 28, th - 16), Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap, blk["text"])
                    painter.restore()
                if "anchor" in blk:
                    anchor_pos[blk["anchor"]] = (cur_page, float(y))
                nd = OutlineNode(blk.get("outline_title", blk["text"]), cur_page, float(y), 1)
                outline_roots.append(nd)
                cur_ch_node = nd
                cur_sec_node = None
                y += th + 12
                continue

            if btype == "h2":
                th = measure_text_rect(f_h2, blk["text"], cw - 18) + 22
                ensure_space(th + 46)
                if not dry_run and painter is not None:
                    painter.save()
                    painter.fillRect(QRectF(ml, y, 6, th - 6), QColor("#14532D"))
                    painter.fillRect(QRectF(ml + 6, y, cw - 6, th - 6), QColor("#ECFDF5"))
                    painter.setFont(f_h2)
                    painter.setPen(QColor("#0F172A"))
                    painter.drawText(QRectF(ml + 14, y + 4, cw - 18, th - 10), Qt.AlignLeft | Qt.TextWordWrap, blk["text"])
                    painter.restore()
                if "anchor" in blk:
                    anchor_pos[blk["anchor"]] = (cur_page, float(y))
                nd = OutlineNode(blk.get("outline_title", blk["text"]), cur_page, float(y), 2)
                if cur_ch_node is not None:
                    cur_ch_node.children.append(nd)
                else:
                    outline_roots.append(nd)
                cur_sec_node = nd
                y += th + 8
                continue

            if btype == "h3":
                th = measure_text_rect(f_h3, blk["text"], cw - 10) + 14
                ensure_space(th + 42)
                if not dry_run and painter is not None:
                    painter.save()
                    painter.setFont(f_h3)
                    painter.setPen(QColor("#0F172A"))
                    painter.drawText(QRectF(ml, y + 2, cw, th - 4), Qt.AlignLeft | Qt.TextWordWrap, blk["text"])
                    painter.restore()
                if "anchor" in blk:
                    anchor_pos[blk["anchor"]] = (cur_page, float(y))
                if not blk.get("skip_outline"):
                    nd = OutlineNode(blk.get("outline_title", blk["text"]), cur_page, float(y), 3)
                    if cur_sec_node is not None:
                        cur_sec_node.children.append(nd)
                    elif cur_ch_node is not None:
                        cur_ch_node.children.append(nd)
                y += th + 4
                continue

            if btype == "para":
                font = f_bold if blk.get("bold") else f_body
                th = measure_text_rect(font, blk["text"], cw)
                ensure_space(th + 10)
                if not dry_run and painter is not None:
                    painter.save()
                    painter.setFont(font)
                    painter.setPen(QColor(blk.get("color", "#1F2937")))
                    painter.drawText(QRectF(ml, y, cw, th + 6), Qt.AlignLeft | Qt.TextWordWrap, blk["text"])
                    painter.restore()
                y += th + 10
                continue

            if btype == "labeled":
                lbl_txt = str(blk["label"])
                body_txt = str(blk["text"])
                lbl_h = measure_text_rect(f_bold, lbl_txt, cw)
                segs = body_txt.split("\n")
                first_sh = measure_text_rect(f_body, segs[0] or " ", cw) if segs else 0
                ensure_space(lbl_h + first_sh + 14)
                if not dry_run and painter is not None:
                    painter.save()
                    painter.setFont(f_bold)
                    painter.setPen(QColor("#14532D"))
                    painter.drawText(QRectF(ml, y, cw, lbl_h + 4), Qt.AlignLeft | Qt.TextWordWrap, lbl_txt)
                    painter.restore()
                y += lbl_h + 4
                for seg in segs:
                    sh = measure_text_rect(f_body, seg or " ", cw)
                    ensure_space(sh + 6)
                    if not dry_run and painter is not None:
                        painter.save()
                        painter.setFont(f_body)
                        painter.setPen(QColor("#1F2937"))
                        painter.drawText(QRectF(ml, y, cw, sh + 4), Qt.AlignLeft | Qt.TextWordWrap, seg)
                        painter.restore()
                    y += sh + 6
                y += 4
                continue

            if btype == "card":
                ch_h = measure_card_h(blk["lines"])
                bg_col = QColor(blk.get("bg", "#ECFDF5"))
                acc_col = QColor(blk.get("accent", "#14532D"))
                if ch_h <= (h_px - mt - mb):
                    ensure_space(ch_h + 10)
                    if not dry_run and painter is not None:
                        painter.save()
                        painter.fillRect(QRectF(ml, y, cw, ch_h), bg_col)
                        painter.fillRect(QRectF(ml, y, 6, ch_h), acc_col)
                        cy = y + 12
                        for txt, is_b, col in blk["lines"]:
                            font = f_bold if is_b else f_body
                            lh = measure_text_rect(font, txt, cw - 34)
                            painter.setFont(font)
                            painter.setPen(QColor(col))
                            painter.drawText(QRectF(ml + 18, cy, cw - 34, lh + 4), Qt.AlignLeft | Qt.TextWordWrap, txt)
                            cy += lh + 6
                        painter.restore()
                    y += ch_h + 12
                else:
                    measured_lines = []
                    for txt, is_b, col in blk["lines"]:
                        font = f_bold if is_b else f_body
                        lh = measure_text_rect(font, txt, cw - 34)
                        measured_lines.append((txt, font, col, lh))
                    idx_l = 0
                    while idx_l < len(measured_lines):
                        first_lh = measured_lines[idx_l][3]
                        if y + first_lh + 28 > h_px - mb:
                            new_page()
                        avail_h = (h_px - mb) - y
                        chunk = []
                        chunk_h = 22
                        while idx_l < len(measured_lines):
                            item = measured_lines[idx_l]
                            add_h = item[3] + 6
                            if chunk and chunk_h + add_h > avail_h:
                                break
                            chunk.append(item)
                            chunk_h += add_h
                            idx_l += 1
                        draw_h = min(max(44, chunk_h), h_px - mb - y)
                        if not dry_run and painter is not None:
                            painter.save()
                            painter.fillRect(QRectF(ml, y, cw, draw_h), bg_col)
                            painter.fillRect(QRectF(ml, y, 6, draw_h), acc_col)
                            cy = y + 12
                            for txt, font, col, lh in chunk:
                                painter.setFont(font)
                                painter.setPen(QColor(col))
                                painter.drawText(QRectF(ml + 18, cy, cw - 34, lh + 4), Qt.AlignLeft | Qt.TextWordWrap, txt)
                                cy += lh + 6
                            painter.restore()
                        y += draw_h + 10
                        if idx_l < len(measured_lines):
                            new_page()
                continue

            if btype == "table":
                headers = blk["headers"]
                rows = blk["rows"]
                col_ws, hdr_h, row_hs = measure_table_parts(headers, rows)
                ensure_space(hdr_h + (row_hs[0] if row_hs else 28) + 8)

                def draw_table_hdr(ty: int) -> int:
                    if not dry_run and painter is not None:
                        painter.save()
                        cx = ml
                        for ci, htxt in enumerate(headers):
                            painter.fillRect(QRectF(cx, ty, col_ws[ci], hdr_h), QColor("#14532D"))
                            painter.setPen(QPen(QColor("#FFFFFF"), 1))
                            painter.drawRect(QRectF(cx, ty, col_ws[ci], hdr_h))
                            painter.setFont(f_small_b)
                            painter.setPen(QColor("#FFFFFF"))
                            painter.drawText(QRectF(cx + 7, ty + 5, col_ws[ci] - 14, hdr_h - 10), Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap, str(htxt))
                            cx += col_ws[ci]
                        painter.restore()
                    return ty + hdr_h

                y = draw_table_hdr(y)
                for r_idx, row in enumerate(rows):
                    rh = row_hs[r_idx]
                    if y + rh > h_px - mb:
                        new_page()
                        y = draw_table_hdr(y)
                    if not dry_run and painter is not None:
                        painter.save()
                        fill = "#FFFFFF" if r_idx % 2 == 0 else "#F8FAFC"
                        cx = ml
                        for ci in range(len(headers)):
                            val = str(row[ci]) if ci < len(row) else ""
                            painter.fillRect(QRectF(cx, y, col_ws[ci], rh), QColor(fill))
                            painter.setPen(QPen(QColor("#CBD5E1"), 1))
                            painter.drawRect(QRectF(cx, y, col_ws[ci], rh))
                            painter.setFont(f_small)
                            painter.setPen(QColor("#1F2937"))
                            painter.drawText(QRectF(cx + 7, y + 5, col_ws[ci] - 14, rh - 10), Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap, val)
                            cx += col_ws[ci]
                        painter.restore()
                    y += rh
                y += 14
                continue

            if btype == "image":
                dw, dh = img_draw_size(blk["file"], max_w_px=cw, max_h_px=blk.get("max_h", 520))
                cap_h = measure_text_rect(f_small, blk["caption"], cw)
                total_h = dh + cap_h + 18
                ensure_space(total_h)
                if not dry_run and painter is not None:
                    painter.save()
                    ix = ml + (cw - dw) // 2
                    fp, err = safe_workspace_relpath(workspace, str(blk["file"]))
                    if not err and fp is not None and fp.exists():
                        qim = QImage(str(fp))
                        if not qim.isNull():
                            painter.drawImage(QRectF(ix, y, dw, dh), qim)
                            bd_col = "#14532D" if blk.get("is_aux") else "#E2E8F0"
                            painter.setPen(QPen(QColor(bd_col), 2 if blk.get("is_aux") else 1))
                            painter.drawRect(QRectF(ix, y, dw, dh))
                    painter.setFont(f_small)
                    painter.setPen(QColor("#14532D" if blk.get("is_aux") else "#475569"))
                    painter.drawText(QRectF(ml, y + dh + 6, cw, cap_h + 4), Qt.AlignHCenter | Qt.TextWordWrap, blk["caption"])
                    painter.restore()
                y += total_h
                continue

            if btype == "image_pair":
                pair_items = blk.get("items") or []
                if len(pair_items) == 2:
                    gap = 18
                    col_w = (cw - gap) // 2
                    max_h_pair = blk.get("max_h", 330)
                    dims = [
                        img_draw_size(it["file"], max_w_px=col_w - 8, max_h_px=max_h_pair, max_scale=1.35)
                        for it in pair_items
                    ]
                    row_img_h = max(dims[0][1], dims[1][1])
                    cap_hs = [measure_text_rect(f_small, it.get("caption", ""), col_w - 8) for it in pair_items]
                    row_cap_h = max(cap_hs[0], cap_hs[1])
                    total_h = row_img_h + row_cap_h + 22
                    ensure_space(total_h)
                    if not dry_run and painter is not None:
                        painter.save()
                        for col_i, it in enumerate(pair_items):
                            col_x = ml + col_i * (col_w + gap)
                            dw, dh = dims[col_i]
                            ix = col_x + (col_w - dw) // 2
                            iy = y + (row_img_h - dh) // 2
                            painter.setPen(QPen(QColor("#E2E8F0"), 1))
                            painter.drawRect(QRectF(col_x, y, col_w, row_img_h + row_cap_h + 12))
                            fp, err = safe_workspace_relpath(workspace, str(it["file"]))
                            if not err and fp is not None and fp.exists():
                                qim = QImage(str(fp))
                                if not qim.isNull():
                                    painter.drawImage(QRectF(ix, iy + 4, dw, dh), qim)
                            painter.setFont(f_small)
                            painter.setPen(QColor("#475569"))
                            painter.drawText(
                                QRectF(col_x + 4, y + row_img_h + 7, col_w - 8, row_cap_h + 4),
                                Qt.AlignHCenter | Qt.TextWordWrap,
                                it.get("caption", ""),
                            )
                        painter.restore()
                    y += total_h
                continue

        if not dry_run:
            draw_footer(cur_page)
            assert painter is not None
            painter.end()

        return cur_page, anchor_pos, outline_roots, toc_rects

    _, anchors1, _, _ = run_pass(blocks, dry_run=True, toc_page_map={})
    total_pgs, anchors2, _, _ = run_pass(blocks, dry_run=True, toc_page_map=anchors1)
    total_pgs, _, final_outlines, final_toc_links = run_pass(
        blocks,
        dry_run=False,
        toc_page_map=anchors2,
        total_pages_hint=total_pgs,
        writer_path=out_pdf,
    )
    inject_pdf_outlines_and_links(out_pdf, final_outlines, final_toc_links, float(w_px), float(h_px))
    return total_pgs, final_outlines


def build_cheatsheet_pdf_html(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    course_name: str,
    include_cover: bool = False,
) -> Tuple[str, List[Dict[str, Any]]]:
    web_mod = _load_web_exporter()
    esc = web_mod.esc
    r_inline = web_mod.render_rich_inline
    r_tbl = web_mod.render_table_html
    anc = web_mod.anchor_div

    title = f"{course_name}考前速查小册子"
    outline_spec: List[Dict[str, Any]] = []
    sections_html: List[str] = []
    if include_cover:
        outline_spec.append({"level": 1, "title": "封面", "token": "cs-cover", "match": title})
        sections_html.append(
            f'<section class="cover-hero chapter-block">{anc("cs-cover")}'
            f'<div class="cover-eyebrow">{esc(course_name)} · EXAM CHEATSHEET</div>'
            f'<h1 class="cover-title">{esc(title)}</h1>'
            f'<div class="cover-sub">高频公式 × 易错陷阱 × 核心对比 × 术语速览</div>'
            f'<div class="cover-stats">'
            f'<div class="stat-card"><div class="stat-k">覆盖范围</div><div class="stat-v">第 {chapters[0]["chapter_num"]}–{chapters[-1]["chapter_num"]} 章</div><div class="stat-d">共 {len(chapters)} 章精华浓缩</div></div>'
            f'<div class="stat-card"><div class="stat-k">定量与术语</div><div class="stat-v">{len(summaries["formulas"])} 公式 · {len(summaries["terms"])} 术语</div><div class="stat-d">速查定位</div></div>'
            f'<div class="stat-card"><div class="stat-k">避坑清单</div><div class="stat-v">{len(summaries["pitfalls"])} 条易错陷阱</div><div class="stat-d">考前 10 分钟过一遍</div></div>'
            f'</div></section>'
        )

    def _sec_cls() -> str:
        return "chapter-block is-first-block" if not sections_html else "chapter-block"

    if summaries["formulas"]:
        outline_spec.append({"level": 1, "title": "一、核心公式与计算速查", "token": "cs-formulas", "match": "核心公式与计算速查"})
        f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
        sections_html.append(f'<section class="{_sec_cls()}">{anc("cs-formulas")}<h1 class="ch-title">一、核心公式与计算速查</h1>{r_tbl(["章节", "公式名", "表达式", "参数与条件"], f_rows)}</section>')

    if summaries["pitfalls"]:
        outline_spec.append({"level": 1, "title": "二、高频易错点与陷阱清单", "token": "cs-pitfalls", "match": "高频易错点与陷阱清单"})
        p_rows = [[x["chapter"], x["kp"], x["detail"]] for x in summaries["pitfalls"]]
        sections_html.append(f'<section class="{_sec_cls()}">{anc("cs-pitfalls")}<h1 class="ch-title">二、高频易错点与陷阱清单</h1>{r_tbl(["章节", "知识点", "避坑要点"], p_rows)}</section>')

    if summaries["comparisons"] or summaries["protocols"]:
        outline_spec.append({"level": 1, "title": "三、核心对比与机制辨析", "token": "cs-comparisons", "match": "核心对比与机制辨析"})
        c_parts = [f'<section class="{_sec_cls()}">{anc("cs-comparisons")}<h1 class="ch-title">三、核心对比与机制辨析</h1>']
        for comp in summaries["comparisons"]:
            if comp.get("title"):
                c_parts.append(f'<div class="tbl-title">[{esc(comp.get("chapter", ""))}] {r_inline(comp["title"], preserve_br=False)}</div>')
            if comp.get("headers"):
                c_parts.append(r_tbl(comp["headers"], comp.get("rows", [])))
        if summaries["protocols"]:
            pr_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")] for x in summaries["protocols"]]
            c_parts.append('<h2 class="sec-title">核心机制 / 协议概览</h2>' + r_tbl(["章节", "名称", "范围", "核心机制"], pr_rows))
        c_parts.append("</section>")
        sections_html.append("".join(c_parts))

    if summaries["terms"]:
        outline_spec.append({"level": 1, "title": "四、核心术语速记表", "token": "cs-terms", "match": "核心术语速记表"})
        t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
        sections_html.append(f'<section class="{_sec_cls()}">{anc("cs-terms")}<h1 class="ch-title">四、核心术语速记表</h1>{r_tbl(["章节", "术语", "缩写", "精确释义"], t_rows)}</section>')

    full_html = substitute_template(
        web_mod.TEMPLATE_HTML,
        {
            "<!--__BODY_CLASS__-->": ' class="pdf-export"',
            "<!--__PAGE_TITLE__-->": esc(title),
            "<!--__BRAND_TEXT__-->": esc(course_name),
            "<!--__QUIZ_BTNS__-->": "",
            "<!--__CORE_BANNER_TEXT__-->": "",
            "<!--__TOC_NAV__-->": "",
            "<!--__MAIN_CONTENT__-->": "\n".join(sections_html),
            "__STORE_KEY_JS__": '"cs"',
            "__CHK_KEY_JS__": '"cs_chk"',
        },
    )
    return full_html, outline_spec


def _probe_image_ratio(workspace: Optional[Path], rel_file: str) -> float:
    if workspace is None or not rel_file:
        return 1.5
    fp, err = safe_workspace_relpath(workspace, rel_file)
    if err or fp is None or not fp.exists():
        return 1.5
    try:
        with Image.open(fp) as im:
            w, h = im.size
            return w / max(1.0, float(h))
    except Exception:
        return 1.5


def build_study_blocks(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    title: str,
    subtitle: str,
    include_cover: bool = True,
    include_print_toc: bool = False,
    include_globals: bool = True,
    include_audit_tables: bool = False,
    workspace: Optional[Path] = None,
    appendix: Optional[Dict[str, Any]] = None,
    outline_depth: str = "auto",
) -> List[Dict[str, Any]]:
    blocks: List[Dict[str, Any]] = []
    st = summaries["stats"]
    has_appendix = isinstance(appendix, dict) and any(
        appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms")
    )
    has_globals = include_globals and (
        len(chapters) > 1
        or bool(summaries["terms"])
        or bool(summaries["formulas"])
        or bool(summaries["protocols"])
        or bool(summaries["comparisons"])
    )

    if include_cover:
        blocks.append({
            "type": "cover",
            "title": title,
            "subtitle": subtitle,
            "anchor": "cover",
            "outline_title": "封面",
            "compact_cover": not include_print_toc,
            "meta_lines": [
                f"共 {st['chapters']} 章 · {st['kps']} 个知识点",
                f"原课件图 {st['original_images']} 张 · 自绘辅助图 {st['aux_figures']} 张",
            ],
        })

    if include_print_toc:
        blocks.append({"type": "h1", "text": "全书目录", "anchor": "toc", "outline_title": "全书目录", "page_break": True})
        for ch in chapters:
            blocks.append({
                "type": "toc_row",
                "label": format_chapter_heading(ch["chapter_num"], ch["chapter_title"]),
                "target_anchor": f"ch_{ch['chapter_num']}",
                "indent": 0,
            })
            for sec in ch.get("sections", []) or []:
                s_core = str(sec.get("exam_level", "") or "").strip().lower() == "core"
                blocks.append({
                    "type": "toc_row",
                    "label": ("★ " if s_core else "") + f"{sec['sec_id']} {sec['sec_title']}",
                    "target_anchor": f"sec_{ch['chapter_num']}_{sec['sec_id']}",
                    "indent": 1,
                })
        if has_globals:
            blocks.append({"type": "toc_row", "label": "全书核心汇总", "target_anchor": "global_summary", "indent": 0})
        if has_appendix:
            app_title = str((appendix or {}).get("title") or "复习大纲考前速查专题")
            blocks.append({"type": "toc_row", "label": f"★ {app_title}", "target_anchor": "syllabus_appendix", "indent": 0})

    for idx_ch, ch in enumerate(chapters):
        ch_num = ch["chapter_num"]
        ch_heading = format_chapter_heading(ch_num, ch["chapter_title"])
        blocks.append({
            "type": "h1",
            "text": ch_heading,
            "anchor": f"ch_{ch_num}",
            "outline_title": ch_heading,
            "page_break": True if (include_cover or include_print_toc or idx_ch > 0) else False,
        })
        if ch.get("ppt_range"):
            blocks.append({"type": "labeled", "label": "课件范围", "text": ch["ppt_range"]})

        sc = ch.get("syllabus_card")
        has_sc = isinstance(sc, dict) and bool(sc.get("core") or sc.get("exam") or sc.get("named"))
        if has_sc:
            sc_title = str(sc.get("title") or f"第{ch_num}章 复习大纲高频考点")
            sc_lines: List[Tuple[str, bool, str]] = [(f"★ {sc_title}", True, "#92400E")]
            for item in (sc.get("core") or []):
                sc_lines.append((f"• {item}", False, "#1F2937"))
            if sc.get("exam"):
                sc_lines.append((f"一般考点：{'；'.join(sc['exam'])}", False, "#475569"))
            if sc.get("named"):
                sc_lines.append((f"点名习题 / 实验 / 图表：{' ｜ '.join(sc['named'])}", True, "#B45309"))
            blocks.append({"type": "card", "bg": "#FFFBEB", "accent": "#D97706", "lines": sc_lines})

        if include_audit_tables and not has_sc:
            if ch.get("knowledge_framework"):
                blocks.append({
                    "type": "card",
                    "bg": "#ECFDF5",
                    "accent": "#14532D",
                    "lines": [("知识框架总览", True, "#14532D"), (ch["knowledge_framework"], False, "#1F2937")],
                })
            if ch.get("learning_objectives"):
                blocks.append({
                    "type": "card",
                    "bg": "#EEF2FF",
                    "accent": "#4338CA",
                    "lines": [("学习目标", True, "#4338CA")] + [(f"• {x}", False, "#1F2937") for x in ch["learning_objectives"]],
                })
            if ch.get("key_points_and_pitfalls"):
                blocks.append({
                    "type": "card",
                    "bg": "#FFFBEB",
                    "accent": "#B45309",
                    "lines": [("重难点与易错提示", True, "#B45309")] + [(f"• {x}", False, "#1F2937") for x in ch["key_points_and_pitfalls"]],
                })

        def _join_block_val(val: Any) -> str:
            if isinstance(val, list):
                return "\n".join(strip_rich_markup(x) for x in val if str(x if x is not None else "").strip())
            return strip_rich_markup(val)

        def _append_qt_exercise_card(
            ex: Dict[str, Any],
            default_num: str,
            default_type: str,
            accent_hex: str,
            title_hex: str,
        ) -> None:
            if ex.get("ref_only"):
                _append_qt_exercise_refs([ex], "大纲点名 · 书本自查题（原题见教材，自行翻书）")
                return
            q_num = str(ex.get("number") or default_num)
            syl_tag = " [★ 大纲点名]" if ex.get("syllabus_named") else ""
            q_lines: List[Tuple[str, bool, str]] = [
                (f"{q_num}（{ex.get('type', default_type)}）{syl_tag}", True, title_hex),
                (strip_rich_markup(ex.get("stem") or ex.get("question") or ""), False, "#111827"),
            ]
            for opt in ex.get("options", []) or []:
                q_lines.append((f"  {strip_rich_markup(opt)}", False, "#334155"))
            q_lines.append((f"【参考答案】{strip_rich_markup(ex.get('answer', ''))}", True, "#14532D"))
            expl = strip_rich_markup(ex.get("ppt_explanation") or ex.get("explanation") or "")
            supp = strip_rich_markup(ex.get("supplement_explanation") or "")
            if expl:
                tag = "【AI补充解析】" if ex.get("ai_supplemented") and not ex.get("ppt_explanation") else "【解析】"
                q_lines.append((f"{tag}{expl}", False, "#1F2937"))
            if supp:
                q_lines.append((f"【补充解析】{supp}", False, "#1F2937"))
            blocks.append({"type": "card", "bg": "#F8FAFC", "accent": accent_hex, "lines": q_lines})

        def _append_qt_exercise_refs(refs: Any, heading: str) -> None:
            if not refs:
                return
            lines: List[Tuple[str, bool, str]] = [(f"📖 {heading}", True, "#B45309")]
            for item in refs:
                if isinstance(item, str):
                    t = strip_rich_markup(item)
                    if t:
                        lines.append((f"• {t}", False, "#1F2937"))
                elif isinstance(item, dict):
                    t = strip_rich_markup(item.get("title") or item.get("number") or "")
                    if not t:
                        continue
                    src = strip_rich_markup(item.get("source") or "")
                    note = strip_rich_markup(item.get("syllabus_note") or item.get("note") or "")
                    line = f"• {t}" + (f" [{src}]" if src else "") + (f" — {note}" if note else "")
                    lines.append((line, False, "#1F2937"))
            if len(lines) > 1:
                blocks.append({"type": "card", "bg": "#FFFBEB", "accent": "#D97706", "lines": lines})

        _append_qt_exercise_refs(ch.get("exercise_refs"), "本章大纲点名 · 书本自查题（原题见教材，自行翻书）")

        for sec in ch.get("sections", []) or []:
            sec_anchor = f"sec_{ch_num}_{sec['sec_id']}"
            sec_base = f"{sec['sec_id']} {sec['sec_title']}"
            sec_lvl = str(sec.get("exam_level", "") or "").strip().lower()
            sec_core = sec_lvl == "core"
            sec_sfx = _format_exam_suffix(sec_lvl, sec.get("named_exercises"))
            blocks.append({
                "type": "h2",
                "text": f"{sec_base}{sec_sfx}",
                "anchor": sec_anchor,
                "outline_title": ("★ " if sec_core else "") + sec_base,
                "is_core": sec_core,
            })
            sec_sum = _join_block_val(sec.get("summary"))
            if sec_sum:
                blocks.append({"type": "para", "text": sec_sum, "color": "#526071"})

            for kp in sec.get("knowledge_points", []) or []:
                kp_base = f"{kp['kp_id']} {kp['kp_title']}"
                kp_lvl = str(kp.get("exam_level", "") or "").strip().lower()
                kp_core = kp_lvl == "core"
                kp_sfx = _format_exam_suffix(kp_lvl, kp.get("named_exercises"))
                src_p = f"（{kp['ppt_source']}）" if kp.get("ppt_source") else ""
                blocks.append({
                    "type": "h3",
                    "text": f"{kp_base}{src_p}{kp_sfx}",
                    "anchor": f"kp_{ch_num}_{kp['kp_id']}",
                    "outline_title": ("★ " if kp_core else "") + kp_base,
                    "is_core": kp_core,
                    "skip_outline": outline_depth == "2",
                })
                qt_img_buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
                for oimg in kp.get("original_images", []) or []:
                    if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
                        continue
                    ak = str(oimg.get("after") or oimg.get("anchor") or oimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    qt_img_buckets.setdefault(ak, ([], []))[0].append(oimg)
                for aimg in kp.get("aux_figures", []) or []:
                    if not isinstance(aimg, dict):
                        continue
                    ak = str(aimg.get("after") or aimg.get("anchor") or aimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    qt_img_buckets.setdefault(ak, ([], []))[1].append(aimg)

                def _emit_qt_imgs(anchor_key: str) -> None:
                    o_l, a_l = qt_img_buckets.pop(anchor_key, ([], []))
                    if not o_l and not a_l:
                        return
                    normal_buf: List[Dict[str, str]] = []

                    def _flush_norm() -> None:
                        nonlocal normal_buf
                        i = 0
                        while i + 1 < len(normal_buf):
                            blocks.append({"type": "image_pair", "items": [normal_buf[i], normal_buf[i + 1]], "max_h": 330})
                            i += 2
                        if i < len(normal_buf):
                            blocks.append({"type": "image", "file": normal_buf[i]["file"], "caption": normal_buf[i]["caption"], "max_h": 410})
                        normal_buf = []

                    for oimg in o_l:
                        rel_f = str(oimg.get("file", "") or "").replace("\\", "/").strip()
                        if not rel_f:
                            continue
                        cap = compact_orig_caption(oimg)
                        ratio = _probe_image_ratio(workspace, rel_f)
                        if ratio > 2.3 or str(oimg.get("layout", "") or "").strip().lower() == "full":
                            _flush_norm()
                            blocks.append({"type": "image", "file": rel_f, "caption": cap, "max_h": 450})
                        else:
                            normal_buf.append({"file": rel_f, "caption": cap})
                    _flush_norm()
                    for aimg in a_l:
                        cap = strip_rich_markup(aimg.get("caption", "非原图") or "").strip()
                        if aimg.get("legend") and len(str(aimg["legend"])) <= 45:
                            cap = f"{cap}（{strip_rich_markup(aimg['legend'])}）"
                        rel_f = str(aimg.get("file", "") or "").replace("\\", "/").strip()
                        if not rel_f:
                            if isinstance(aimg.get("svg_spec"), dict):
                                blocks.append({"type": "card", "bg": "#ECFDF5", "accent": "#14532D", "lines": [(f"[内联矢量图（Qt 回退略）] {cap}", False, "#14532D")]})
                            continue
                        blocks.append({"type": "image", "file": rel_f, "caption": cap, "max_h": 520, "is_aux": True})

                def_txt = _join_block_val(kp.get("definition"))
                if def_txt:
                    blocks.append({"type": "para", "text": def_txt, "color": "#1F2937"})
                    _emit_qt_imgs("definition")
                mech_val = kp.get("mechanism")
                mech_t = strip_rich_markup(kp.get("mechanism_title") or "").strip()
                if isinstance(mech_val, list) and any(k.startswith("mechanism:") for k in qt_img_buckets):
                    if def_txt or mech_t:
                        blocks.append({"type": "para", "text": mech_t or "原理与要点", "bold": True, "color": "#14532D"})
                    for m_i, m_item in enumerate(mech_val):
                        mt = _join_block_val(m_item)
                        if mt:
                            blocks.append({"type": "para", "text": mt, "color": "#1F2937"})
                        _emit_qt_imgs(f"mechanism:{m_i}")
                    _emit_qt_imgs("mechanism")
                else:
                    mech_txt = _join_block_val(mech_val)
                    if mech_txt:
                        if def_txt or mech_t:
                            blocks.append({"type": "labeled", "label": mech_t or "原理与要点", "text": mech_txt})
                        else:
                            blocks.append({"type": "para", "text": mech_txt, "color": "#1F2937"})
                        _emit_qt_imgs("mechanism")
                if kp.get("steps"):
                    st_title = strip_rich_markup(kp.get("steps_title") or "").strip() or "执行步骤"
                    st_lines = [(st_title, True, "#14532D")]
                    for st_i, st_item in enumerate(kp["steps"], 1):
                        if isinstance(st_item, dict):
                            t_s = strip_rich_markup(st_item.get("title", ""))
                            d_s = strip_rich_markup(st_item.get("desc", ""))
                            st_lines.append((f"{st_i}. {t_s}" + (f"：{d_s}" if d_s else ""), False, "#1F2937"))
                        else:
                            st_lines.append((f"{st_i}. {strip_rich_markup(st_item)}", False, "#1F2937"))
                    blocks.append({"type": "card", "bg": "#F8FAFC", "accent": "#14532D", "lines": st_lines})
                    _emit_qt_imgs("steps")
                _emit_qt_imgs("_default")
                if kp.get("formulas"):
                    blocks.append({
                        "type": "card",
                        "bg": "#ECFDF5",
                        "accent": "#14532D",
                        "lines": [("公式与定量关系", True, "#14532D")] + [(strip_rich_markup(f), False, "#1F2937") for f in kp["formulas"]],
                    })
                    _emit_qt_imgs("formulas")
                if kp.get("code"):
                    if isinstance(kp["code"], dict):
                        c_raw = str(kp["code"].get("code", ""))
                        c_note = strip_rich_markup(kp["code"].get("notes", "") or "")
                        c_title = strip_rich_markup(kp["code"].get("title") or "代码与配置") or "代码与配置"
                    else:
                        c_raw = str(kp["code"])
                        c_note = ""
                        c_title = "代码与配置"
                    if c_raw.strip():
                        c_lines: List[Tuple[str, bool, str]] = [(c_title, True, "#334155"), (c_raw, False, "#0F172A")]
                        if c_note:
                            c_lines.append((f"说明：{c_note}", False, "#475569"))
                        blocks.append({"type": "card", "bg": "#F1F5F9", "accent": "#334155", "lines": c_lines})
                    _emit_qt_imgs("code")
                if kp.get("fields"):
                    rows = [[strip_rich_markup(f.get("name", "")), strip_rich_markup(f.get("size_or_type", f.get("size", ""))), strip_rich_markup(f.get("meaning", ""))] for f in kp["fields"]]
                    blocks.append({"type": "table", "headers": ["字段 / 参数", "位宽 / 类型", "精确含义"], "rows": rows})
                    _emit_qt_imgs("fields")
                for t_idx, tbl in enumerate(kp.get("tables", []) or []):
                    if tbl.get("title"):
                        blocks.append({"type": "para", "text": f"表：{strip_rich_markup(tbl['title'])}", "bold": True, "color": "#14532D"})
                    if tbl.get("headers"):
                        clean_rows = [[strip_rich_markup(cell) for cell in r] for r in tbl.get("rows", [])]
                        blocks.append({"type": "table", "headers": [strip_rich_markup(h) for h in tbl["headers"]], "rows": clean_rows})
                    _emit_qt_imgs(f"tables:{t_idx}")
                if kp.get("tables"):
                    _emit_qt_imgs("tables")
                ex_valid_qt = [ex_t for ex in (kp.get("examples", []) or []) if (ex_t := _join_block_val(ex))]
                for ex_i, ex_txt in enumerate(ex_valid_qt, 1):
                    ex_lbl = "实例说明" if len(ex_valid_qt) == 1 else f"实例说明 {ex_i}"
                    blocks.append({"type": "labeled", "label": ex_lbl, "text": ex_txt})
                if ex_valid_qt:
                    _emit_qt_imgs("examples")
                for rem_k in list(qt_img_buckets.keys()):
                    _emit_qt_imgs(rem_k)

                if kp.get("pitfalls"):
                    blocks.append({
                        "type": "card",
                        "bg": "#FEF2F2",
                        "accent": "#DC2626",
                        "lines": [("易错点提醒", True, "#DC2626")] + [(f"• {strip_rich_markup(p)}", False, "#1F2937") for p in kp["pitfalls"]],
                    })

                for co in kp.get("callouts", []) or []:
                    if not isinstance(co, dict):
                        continue
                    raw_style = co.get("style")
                    co_style = "exam" if (raw_style is None or str(raw_style).strip() == "") else (
                        str(raw_style).strip().lower() if str(raw_style).strip().lower() in ("exam", "tip", "warn", "note") else "tip"
                    )
                    co_txt = _join_block_val(co.get("content"))
                    if not co_txt:
                        continue
                    st_map = {
                        "exam": ("#FFFBEB", "#D97706", "#B45309"),
                        "tip": ("#ECFDF5", "#14532D", "#14532D"),
                        "warn": ("#FEF2F2", "#DC2626", "#B91C1C"),
                        "note": ("#EFF6FF", "#1D4ED8", "#1E40AF"),
                    }
                    bg_c, acc_c, hd_c = st_map[co_style]
                    co_lines: List[Tuple[str, bool, str]] = []
                    co_head = strip_rich_markup(co.get("heading") or "")
                    if co_head:
                        co_lines.append((co_head, True, hd_c))
                    for ln in co_txt.split("\n"):
                        if ln.strip():
                            co_lines.append((ln, False, "#1F2937"))
                    if co_lines:
                        blocks.append({"type": "card", "bg": bg_c, "accent": acc_c, "lines": co_lines})

                if kp.get("teacher_notes"):
                    tn_raw = kp["teacher_notes"]
                    tn_list = [tn_raw] if isinstance(tn_raw, str) else list(tn_raw)
                    tn_lines = [("讲师备注与课堂提示", True, "#0F766E")] + [
                        (strip_rich_markup(x), False, "#1F2937") for x in tn_list if str(x or "").strip()
                    ]
                    if len(tn_lines) > 1:
                        blocks.append({"type": "card", "bg": "#F0FDFA", "accent": "#0F766E", "lines": tn_lines})

                for iex_idx, iex in enumerate(kp.get("exercises", []) or [], 1):
                    if isinstance(iex, dict):
                        _append_qt_exercise_card(iex, f"随堂练习 {iex_idx}", "随堂练习", "#0284C7", "#0369A1")
                _append_qt_exercise_refs(kp.get("exercise_refs"), "大纲点名 · 书本自查题（原题见教材，自行翻书）")

            for sex_idx, sex in enumerate(sec.get("exercises", []) or [], 1):
                if isinstance(sex, dict):
                    _append_qt_exercise_card(sex, f"随堂练习 {sex_idx}", "随堂练习", "#0284C7", "#0369A1")
            _append_qt_exercise_refs(sec.get("exercise_refs"), "本节大纲点名 · 书本自查题（原题见教材，自行翻书）")

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        if ch_mock_exs:
            ex_title = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            blocks.append({
                "type": "h2",
                "text": ex_title,
                "anchor": f"ex_{ch_num}",
                "outline_title": f"本章模拟练习与解析 ({len(ch_mock_exs)}题)",
            })
            for ex_idx, ex in enumerate(ch_mock_exs, 1):
                if isinstance(ex, dict):
                    _append_qt_exercise_card(ex, f"模拟练习 {ex_idx}", "模拟练习", "#14532D", "#1D4ED8")

        if include_audit_tables and ch.get("coverage_table"):
            blocks.append({
                "type": "h2",
                "text": f"第{ch_num}章 课件覆盖对照表",
                "anchor": f"cov_{ch_num}",
                "outline_title": f"第{ch_num}章 覆盖对照表",
            })
            rows = [[x.get("source", ""), x.get("topic", ""), x.get("target_sec", ""), x.get("status", "已覆盖")] for x in ch["coverage_table"]]
            blocks.append({"type": "table", "headers": ["课件来源", "主题", "对应章节", "状态"], "rows": rows})

    if has_globals:
        blocks.append({"type": "h1", "text": "全书核心汇总", "anchor": "global_summary", "outline_title": "全书核心汇总", "page_break": True})
        if summaries["terms"]:
            blocks.append({"type": "h2", "text": "核心术语汇总", "anchor": "g_terms", "outline_title": "核心术语汇总"})
            t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
            blocks.append({"type": "table", "headers": ["章节", "术语", "缩写", "精确释义"], "rows": t_rows})
        if summaries["formulas"]:
            blocks.append({"type": "h2", "text": "核心公式汇总", "anchor": "g_formulas", "outline_title": "核心公式汇总"})
            f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
            blocks.append({"type": "table", "headers": ["章节", "公式", "表达式", "变量与条件"], "rows": f_rows})
        if summaries["protocols"]:
            blocks.append({"type": "h2", "text": "核心机制与协议汇总", "anchor": "g_proto", "outline_title": "核心机制与协议"})
            p_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")] for x in summaries["protocols"]]
            blocks.append({"type": "table", "headers": ["章节", "名称", "层次/范围", "要点"], "rows": p_rows})
        if summaries["comparisons"]:
            blocks.append({"type": "h2", "text": "重要对比辨析汇总", "anchor": "g_comp", "outline_title": "重要对比辨析"})
            for comp in summaries["comparisons"]:
                if comp.get("title"):
                    blocks.append({"type": "para", "text": f"[{comp.get('chapter', '')}] {comp['title']}", "bold": True, "color": "#4338CA"})
                if comp.get("headers"):
                    blocks.append({"type": "table", "headers": comp["headers"], "rows": comp.get("rows", [])})
        if include_audit_tables and summaries["six_dim"]:
            blocks.append({"type": "h2", "text": "考前六维复习索引", "anchor": "g_6dim", "outline_title": "考前六维索引"})
            s_rows = [[d["label"], str(d["count"]), "；".join(d["items"][:10]) + (" 等" if len(d["items"]) > 10 else "")] for d in summaries["six_dim"]]
            blocks.append({"type": "table", "headers": ["维度", "命中数", "代表知识点"], "rows": s_rows})

    if has_appendix:
        app = appendix or {}
        app_title = str(app.get("title") or "复习大纲考前速查专题")
        blocks.append({"type": "h1", "text": f"★ {app_title}", "anchor": "syllabus_appendix", "outline_title": f"★ {app_title}", "page_break": True})
        if app.get("intro"):
            blocks.append({"type": "para", "text": str(app["intro"]), "color": "#334155"})
        if app.get("syllabus_outline"):
            blocks.append({"type": "h2", "text": "复习大纲正文与索引", "anchor": "app_syllabus", "outline_title": "★ 复习大纲正文与索引", "is_core": True})
            for ch_idx_s, ch_grp in enumerate(app["syllabus_outline"], 1):
                if not isinstance(ch_grp, dict):
                    continue
                items = ch_grp.get("items") or []
                if not items:
                    continue
                ch_head = strip_rich_markup(ch_grp.get("chapter") or f"第 {ch_idx_s} 章")
                blocks.append({
                    "type": "h3",
                    "text": ch_head,
                    "anchor": f"app_syl_{ch_idx_s}",
                    "outline_title": ch_head,
                    "is_core": True,
                    "skip_outline": outline_depth == "2",
                })
                s_rows = []
                for it in items:
                    if not isinstance(it, dict):
                        continue
                    tgts = " / ".join(
                        str(t.get("label") or t.get("ref") or "").strip()
                        for t in (it.get("targets") or [])
                        if isinstance(t, dict) and (t.get("label") or t.get("ref"))
                    ) or "—"
                    s_rows.append([str(it.get("num", "") or ""), strip_rich_markup(it.get("text", "") or ""), tgts])
                if s_rows:
                    blocks.append({"type": "table", "headers": ["序号", "大纲考点内容", "关联章节 / 知识点"], "rows": s_rows})
        if app.get("checklist"):
            blocks.append({"type": "h2", "text": "考前点名习题与实验打卡表", "anchor": "app_checklist", "outline_title": "★ 考前点名习题打卡表", "is_core": True})
            c_rows = [
                ["□", x.get("chapter", ""), x.get("item", x.get("label", "")), x.get("points", x.get("desc", "")), x.get("target_sec", "")]
                for x in app["checklist"]
                if isinstance(x, dict)
            ]
            blocks.append({"type": "table", "headers": ["打卡", "章节", "点名习题 / 实验 / 图表", "核心考点与答题关键", "小节"], "rows": c_rows})
        if app.get("comparisons"):
            blocks.append({"type": "h2", "text": "横向归纳比较详解", "anchor": "app_comparisons", "outline_title": "★ 横向归纳比较", "is_core": True})
            for c_idx, comp in enumerate(app["comparisons"], 1):
                if not isinstance(comp, dict):
                    continue
                ctitle = str(comp.get("title") or f"横向对比 {c_idx}")
                blocks.append({"type": "h3", "text": ctitle, "anchor": f"app_cmp_{c_idx}", "outline_title": ctitle, "is_core": True})
                if comp.get("headers"):
                    blocks.append({"type": "table", "headers": comp["headers"], "rows": comp.get("rows", [])})
        if app.get("commands"):
            blocks.append({"type": "h2", "text": "核心命令 / 工具速查", "anchor": "app_commands", "outline_title": "★ 核心命令速查", "is_core": True})
            cmds = app["commands"]
            if isinstance(cmds, dict) and cmds.get("headers"):
                blocks.append({"type": "table", "headers": cmds["headers"], "rows": cmds.get("rows", [])})
            else:
                cmd_rows = [
                    [c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))]
                    for c in cmds
                    if isinstance(c, dict)
                ]
                blocks.append({"type": "table", "headers": ["类别", "命令 / 工具", "常用法与考点说明"], "rows": cmd_rows})
        if app.get("terms"):
            blocks.append({"type": "h2", "text": "必知核心术语速记", "anchor": "app_terms", "outline_title": "★ 必知术语速记", "is_core": True})
            t_rows = [
                [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))]
                for t in app["terms"]
                if isinstance(t, dict)
            ]
            blocks.append({"type": "table", "headers": ["术语", "全称 / 缩写", "核心释义与考点"], "rows": t_rows})

    return blocks


def build_cheatsheet_blocks(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    course_name: str,
    include_print_toc: bool = False,
) -> List[Dict[str, Any]]:
    blocks: List[Dict[str, Any]] = [
        {
            "type": "cover",
            "title": f"{course_name} 考前速查小册子",
            "subtitle": "高频公式 × 易错陷阱 × 核心对比 × 术语速览（自带原生目录大纲）",
            "anchor": "cs_cover",
            "outline_title": "封面",
            "compact_cover": not include_print_toc,
            "meta_lines": [
                f"覆盖章节：第 {chapters[0]['chapter_num']}–{chapters[-1]['chapter_num']} 章（共 {len(chapters)} 章）",
                f"{len(summaries['formulas'])} 条公式 · {len(summaries['pitfalls'])} 条易错陷阱 · {len(summaries['terms'])} 条术语",
            ],
        },
    ]
    if include_print_toc:
        blocks.extend([
            {"type": "h1", "text": "速查目录", "anchor": "cs_toc", "outline_title": "速查目录", "page_break": True},
            {"type": "toc_row", "label": "一、考前六维高频索引", "target_anchor": "cs_6dim", "indent": 0},
            {"type": "toc_row", "label": "二、核心公式与计算速查表", "target_anchor": "cs_formulas", "indent": 0},
            {"type": "toc_row", "label": "三、高频易错点与考题陷阱清单", "target_anchor": "cs_pitfalls", "indent": 0},
            {"type": "toc_row", "label": "四、核心对比与机制辨析", "target_anchor": "cs_comparisons", "indent": 0},
            {"type": "toc_row", "label": "五、核心术语速记表", "target_anchor": "cs_terms", "indent": 0},
        ])

    blocks.append({"type": "h1", "text": "一、考前六维高频索引", "anchor": "cs_6dim", "outline_title": "一、考前六维索引", "page_break": True})
    s_rows = [[d["label"], str(d["count"]), "；".join(d["items"][:12])] for d in summaries["six_dim"]]
    blocks.append({"type": "table", "headers": ["考查维度", "覆盖数", "核心知识点"], "rows": s_rows})

    blocks.append({"type": "h1", "text": "二、核心公式与计算速查", "anchor": "cs_formulas", "outline_title": "二、核心公式速查", "page_break": True})
    if summaries["formulas"]:
        f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
        blocks.append({"type": "table", "headers": ["章节", "公式名", "表达式", "参数与条件"], "rows": f_rows})
    else:
        blocks.append({"type": "para", "text": "本课程分片未记录独立定量公式。"})

    blocks.append({"type": "h1", "text": "三、高频易错点与陷阱清单", "anchor": "cs_pitfalls", "outline_title": "三、高频易错点", "page_break": True})
    if summaries["pitfalls"]:
        p_rows = [[x["chapter"], x["kp"], x["detail"]] for x in summaries["pitfalls"]]
        blocks.append({"type": "table", "headers": ["章节", "知识点", "避坑要点"], "rows": p_rows})

    blocks.append({"type": "h1", "text": "四、核心对比与机制辨析", "anchor": "cs_comparisons", "outline_title": "四、核心对比辨析", "page_break": True})
    if summaries["comparisons"]:
        for comp in summaries["comparisons"]:
            if comp.get("title"):
                blocks.append({"type": "para", "text": f"[{comp.get('chapter', '')}] {comp['title']}", "bold": True, "color": "#4338CA"})
            if comp.get("headers"):
                blocks.append({"type": "table", "headers": comp["headers"], "rows": comp.get("rows", [])})
    if summaries["protocols"]:
        blocks.append({"type": "h2", "text": "核心机制 / 协议一图概览", "anchor": "cs_proto", "outline_title": "核心机制概览"})
        pr_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")] for x in summaries["protocols"]]
        blocks.append({"type": "table", "headers": ["章节", "名称", "范围", "核心机制"], "rows": pr_rows})

    blocks.append({"type": "h1", "text": "五、核心术语速记表", "anchor": "cs_terms", "outline_title": "五、核心术语速记", "page_break": True})
    if summaries["terms"]:
        t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
        blocks.append({"type": "table", "headers": ["章节", "术语", "缩写", "精确释义"], "rows": t_rows})
    return blocks


# ---------------------------------------------------------------------------
# Verification Suite (--verify)
# ---------------------------------------------------------------------------

def _count_bookmarks_recursive(
    model: Any,
    parent: Any = None,
    depth: int = 1,
) -> Tuple[int, int, List[Tuple[str, int, int]]]:
    if parent is None:
        parent = QModelIndex()
    cnt = model.rowCount(parent)
    items: List[Tuple[str, int, int]] = []
    max_depth = 0
    for r in range(cnt):
        idx = model.index(r, 0, parent)
        title = str(model.data(idx, Qt.DisplayRole) or "")
        pg = int(model.data(idx, int(QPdfBookmarkModel.Role.Page)) or 0)
        items.append((title, pg, depth))
        max_depth = max(max_depth, depth)
        _, sub_depth, sub = _count_bookmarks_recursive(model, idx, depth + 1)
        if sub:
            max_depth = max(max_depth, sub_depth)
            items.extend(sub)
    return len(items), max_depth, items


def verify_pdf_file(
    pdf_path: Path,
    expect_toc_links: bool = False,
    min_outline_depth: int = 1,
    render_sheet_to: Optional[Path] = None,
) -> List[str]:
    errs: List[str] = []
    if not pdf_path.exists():
        return [f"{pdf_path.name}: 文件不存在"]

    pg_count = 0

    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            pg_count = len(doc)
            if pg_count <= 0:
                errs.append(f"{pdf_path.name}: 页数为 0")
                doc.close()
                return errs
            toc = doc.get_toc(simple=False)
            if not toc:
                errs.append(f"{pdf_path.name}: PyMuPDF 未读出任何原生目录大纲（0条）")
            else:
                max_depth = max(int(row[0]) for row in toc)
                if max_depth < min_outline_depth:
                    errs.append(f"{pdf_path.name}: 原生目录大纲层级不足（期望>={min_outline_depth}级，实际{max_depth}级）")
                prev_lvl = 0
                for row in toc:
                    lvl, b_title, b_pg = int(row[0]), str(row[1]), int(row[2])
                    if not b_title.strip():
                        errs.append(f"{pdf_path.name}: 存在空标题书签")
                        break
                    if b_pg < 1 or b_pg > pg_count:
                        errs.append(f"{pdf_path.name}: 书签 '{b_title}' 页码越界 ({b_pg}/{pg_count})")
                        break
                    if lvl > prev_lvl + 1:
                        errs.append(f"{pdf_path.name}: 书签 '{b_title}' 层级跳跃异常 ({prev_lvl} -> {lvl})")
                        break
                    prev_lvl = lvl

            if render_sheet_to is not None:
                sample_pages = sorted({0, min(1, pg_count - 1), min(2, pg_count - 1), pg_count - 1})[:4]
                cell_w, cell_h = 540, 760
                cols = 2
                rows = (len(sample_pages) + 1) // 2
                canvas = Image.new("RGB", (cols * cell_w + 48, rows * (cell_h + 36) + 32), (241, 245, 249))
                draw = ImageDraw.Draw(canvas)
                label_font = load_pil_font(14, prefer_bold=False)
                for i, p_idx in enumerate(sample_pages):
                    pg = doc[p_idx]
                    sc = cell_w / max(1.0, pg.rect.width)
                    pix = pg.get_pixmap(matrix=fitz.Matrix(sc, sc), alpha=False)
                    pg_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    pg_im.thumbnail((cell_w, cell_h), Image.Resampling.LANCZOS)
                    r, c = divmod(i, cols)
                    x0, y0 = 16 + c * (cell_w + 16), 16 + r * (cell_h + 36)
                    draw.text((x0 + 6, y0 + 2), f"{pdf_path.name} P.{p_idx + 1}/{pg_count}", fill=(20, 83, 45), font=label_font)
                    canvas.paste(pg_im, (x0, y0 + 24))
                render_sheet_to.parent.mkdir(parents=True, exist_ok=True)
                canvas.save(render_sheet_to, format="PNG", optimize=True)
            doc.close()
        except Exception as exc:
            errs.append(f"{pdf_path.name}: PyMuPDF 校验失败 ({exc})")

    if PdfReader is not None:
        try:
            reader = PdfReader(str(pdf_path))
            if reader.is_encrypted:
                errs.append(f"{pdf_path.name}: PDF 不应加密")
            elif not reader.outline:
                errs.append(f"{pdf_path.name}: pypdf 未检测到有效的 PDF Outlines")
        except Exception as exc:
            errs.append(f"{pdf_path.name}: pypdf 校验失败 ({exc})")

    if fitz is None and _PYSIDE6_IMPORT_ERR is None:
        init_qt()
        doc_qt = QPdfDocument()
        status = doc_qt.load(str(pdf_path))
        if status != QPdfDocument.Error.None_:
            return [f"{pdf_path.name}: QPdfDocument 加载失败 ({status})"]
        pg_count = doc_qt.pageCount()
        bm_model = QPdfBookmarkModel()
        bm_model.setDocument(doc_qt)
        total_bm, max_depth, _ = _count_bookmarks_recursive(bm_model)
        if total_bm == 0:
            errs.append(f"{pdf_path.name}: QPdfBookmarkModel 未读出任何原生目录大纲（0条）")
        elif max_depth < min_outline_depth:
            errs.append(f"{pdf_path.name}: 原生目录大纲层级不足（期望>={min_outline_depth}级，实际{max_depth}级）")
        bm_model.setDocument(None)
        doc_qt.close()

    if expect_toc_links:
        raw = pdf_path.read_bytes()
        if b"/Subtype /Link" not in raw:
            errs.append(f"{pdf_path.name}: 未检测到目录页可点击内部跳转 (/Subtype /Link)")

    return errs


def update_compiled_state(meta_dir: Path, compiled_info: Dict[str, Any]) -> None:
    update_build_state_section(meta_dir, "compiled", compiled_info)


def _load_web_exporter():
    script_dir = str(Path(__file__).resolve().parent)
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    import web_exporter  # type: ignore

    return web_exporter


def _resolve_pdf_engine(requested: str, want_print_toc: bool) -> str:
    if want_print_toc and requested == "auto":
        if _PYSIDE6_IMPORT_ERR is None:
            return "qt"
    if requested == "qt":
        return "qt"
    has_html_stack = (fitz is not None) and (find_headless_browser() is not None)
    if requested == "html":
        if not has_html_stack:
            raise RuntimeError("已指定 --engine html，但当前环境缺少 Chrome/Edge 无头浏览器或 PyMuPDF (fitz)。")
        return "html"
    if has_html_stack:
        return "html"
    if _PYSIDE6_IMPORT_ERR is None:
        print("[INFO] 未检测到无头浏览器或 PyMuPDF，自动回退至 Qt PDF 引擎。")
        return "qt"
    raise RuntimeError("缺少 PDF 渲染依赖：请安装 PyMuPDF + Edge/Chrome，或使用含 PySide6 的 Python 解释器。")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Compile validated chapter JSONs into PDF-first course ppt v5 StarNote .pdf (MathML, inline SVG, 2/3-level outlines), interactive offline quiz Web HTML (--web), and on-demand .docx (--with-docx)."
    )
    parser.add_argument("--workspace", default=".", help="Workspace root directory.")
    parser.add_argument("--meta-dir", default="", help="Metadata dir (default: <workspace>/.tmp/notes_build).")
    parser.add_argument("--data-dir", default="", help="Chapter JSON dir (default: <meta-dir>/chapters).")
    parser.add_argument("--course-name", default="", help="Display course name for cover and filenames.")
    parser.add_argument("--out-prefix", default="", help="Output file prefix (default: <course-name>复习笔记).")
    parser.add_argument("--config", default="", help="Optional course_config.json path.")
    parser.add_argument("--engine", choices=("auto", "html", "qt"), default="auto", help="PDF engine: auto (HTML+Browser+PyMuPDF preferred), html, or qt fallback.")
    parser.add_argument("--outline-depth", choices=("auto", "2", "3"), default="auto", help="Native PDF bookmark depth: auto (3-level if KPs exist else 2-level), 2 (Chapter->Section), or 3.")
    parser.add_argument("--only-chapter", type=int, default=None, help="Fast preview build for a single chapter into <meta-dir>/preview_chXX.*")
    parser.add_argument("--cheatsheet", action="store_true", help="Also generate <course-name>考前速查小册子.pdf.")
    parser.add_argument("--split-chapters", action="store_true", help="Also export per-chapter outlined PDFs to <workspace>/chapters/.")
    parser.add_argument("--web", action="store_true", help="Also export standalone single-file offline interactive WebP HTML reader (<out-prefix>_网页版.html).")
    parser.add_argument("--single-file", action="store_true", help="Backward-compatible flag: standalone single-file HTML is now default when --web is used.")
    parser.add_argument("--external-assets", action="store_true", help="When used with --web, write WebP/JPEG into an external <out-prefix>_网页版资源/ folder instead of embedding Base64 inside one .html file.")
    parser.add_argument("--with-docx", action="store_true", help="Opt-in: also generate Word .docx and 待确认与遗漏清单.docx (default OFF).")
    parser.add_argument("--no-docx", action="store_true", help="Backward-compatible flag: explicitly skip .docx compilation.")
    parser.add_argument("--with-cover", action="store_true", help="Opt-in: include a standalone cover page at the start of PDF (default OFF, start directly at Chapter 1).")
    parser.add_argument("--with-print-toc", action="store_true", help="Opt-in: include printed TOC pages with /Link annotations (default OFF, native /Outlines always embedded).")
    parser.add_argument("--with-audit-tables", action="store_true", help="Opt-in: include chapter coverage_table and book-end six-dim index (default OFF).")
    parser.add_argument("--with-global-summary", action="store_true", help="书末附带全书精华汇总（术语/公式/机制/对比），默认关闭避免与正文重复")
    parser.add_argument("--pdf-img-max-w", type=int, default=0, help="Optional max width px for PDF original images (0=default 1300).")
    parser.add_argument("--pdf-img-quality", type=int, default=0, help="Optional JPEG quality 50-95 for PDF images (0=default 84).")
    parser.add_argument("--no-pdf", action="store_true", help="Skip .pdf compilation.")
    parser.add_argument("--verify", action="store_true", help="Run PDF outline/page, media & web integrity verification.")
    args = parser.parse_args()

    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta_dir / "chapters")
    cfg = load_course_config(workspace, meta_dir, args.config, args.course_name, args.out_prefix)

    want_docx = bool(args.with_docx) and not bool(args.no_docx)
    want_cover = bool(args.with_cover)
    want_print_toc = bool(args.with_print_toc)
    want_audit = bool(args.with_audit_tables)
    want_global_summary = bool(args.with_global_summary)
    want_single_file = not bool(args.external_assets)
    pdf_engine = "" if args.no_pdf else _resolve_pdf_engine(args.engine, want_print_toc)

    chapters = load_and_merge_chapters(data_dir, only_chapter=args.only_chapter)
    summaries = collect_global_summaries(chapters, cfg)
    appendix_cfg = cfg.get("appendix") or {}
    compiled_records: Dict[str, Any] = {}
    verify_targets_docx: List[Path] = []
    verify_targets_pdf: List[Tuple[Path, bool, int, Optional[Path]]] = []
    verify_targets_web: List[Tuple[Path, List[str]]] = []

    def _compile_study_pdf(
        target_pdf: Path,
        sub_chapters: Sequence[Dict[str, Any]],
        sub_summaries: Dict[str, Any],
        doc_title: str,
        doc_subtitle: str,
        include_globals: bool,
        include_appendix: bool,
        sheet_out: Optional[Path],
        out_token_pages: Optional[Dict[str, int]] = None,
    ) -> Tuple[int, int]:
        if pdf_engine == "html":
            web_mod = _load_web_exporter()
            sub_cfg = dict(cfg)
            sub_cfg["subtitle"] = doc_subtitle
            built = web_mod.build_html_document(
                chapters=sub_chapters,
                summaries=sub_summaries,
                cfg=sub_cfg,
                workspace=workspace,
                out_prefix=doc_title,
                res_dir=meta_dir / "pdf_imgs",
                res_folder_name="pdf_imgs",
                for_pdf=True,
                single_file=False,
                outline_depth=args.outline_depth,
                include_cover=want_cover,
                include_globals=include_globals,
                include_appendix=include_appendix,
                pdf_img_max_w=(args.pdf_img_max_w or None),
                pdf_img_quality=(args.pdf_img_quality or None),
            )
            pgs, max_d = render_html_to_pdf_via_browser(
                out_pdf=target_pdf,
                html_str=built["html"],
                outline_spec=built["outline_spec"],
                header_title=doc_title,
                meta_dir=meta_dir,
                author=cfg["author"],
                has_cover=want_cover,
                out_token_pages=out_token_pages,
            )
            exp_depth = 2 if args.outline_depth == "2" else min(3, max(2, max_d))
            verify_targets_pdf.append((target_pdf, False, exp_depth, sheet_out))
            return pgs, max_d
        blks = build_study_blocks(
            sub_chapters,
            sub_summaries,
            doc_title,
            doc_subtitle,
            include_cover=want_cover,
            include_print_toc=want_print_toc,
            include_globals=include_globals,
            include_audit_tables=want_audit,
            workspace=workspace,
            appendix=appendix_cfg if include_appendix else None,
            outline_depth=args.outline_depth,
        )
        pgs, _ = render_blocks_to_pdf(target_pdf, blks, workspace, doc_title, build_toc_links=want_print_toc)
        exp_depth = 2 if args.outline_depth == "2" else 3
        verify_targets_pdf.append((target_pdf, want_print_toc, exp_depth, sheet_out))
        return pgs, exp_depth

    if args.only_chapter is not None:
        ch = chapters[0]
        ch_tag = f"ch{ch['chapter_num']:02d}"
        preview_title = f"{cfg['course_name']} {format_chapter_heading(ch['chapter_num'], ch['chapter_title'])}（单章预览）"
        if want_docx:
            dp = meta_dir / f"preview_{ch_tag}.docx"
            write_docx_notes(
                dp, chapters, summaries, workspace, preview_title,
                ch.get("ppt_range", ""), include_audit_tables=want_audit,
            )
            verify_targets_docx.append(dp)
            compiled_records[f"preview_{ch_tag}_docx"] = rel_to_workspace(dp, workspace)
        if not args.no_pdf:
            pp = meta_dir / f"preview_{ch_tag}.pdf"
            pgs, max_d = _compile_study_pdf(
                pp, chapters, summaries, preview_title, ch.get("ppt_range", ""),
                include_globals=False, include_appendix=False, sheet_out=meta_dir / f"verify_{ch_tag}_sheet.png",
            )
            compiled_records[f"preview_{ch_tag}_pdf"] = str(pp)
            size_mb = pp.stat().st_size / (1024 * 1024)
            print(f"[PREVIEW] 第 {ch['chapter_num']} 章预览完成（engine={pdf_engine}）：{pgs} 页, {size_mb:.2f} MB, 原生 {max_d} 级大纲 -> {pp}")
        if args.web:
            web_mod = _load_web_exporter()
            web_res = web_mod.export_web_reader(
                chapters=chapters, summaries=summaries, cfg=cfg, workspace=workspace,
                out_prefix=f"preview_{ch_tag}", out_dir=meta_dir,
                single_file=want_single_file, outline_depth=args.outline_depth,
            )
            verify_targets_web.append((web_res["html_path"], web_res.get("missing_images", [])))
            compiled_records[f"preview_{ch_tag}_web"] = str(web_res["html_path"])
    else:
        if want_docx:
            main_docx = workspace / f"{cfg['out_prefix']}.docx"
            write_docx_notes(
                main_docx, chapters, summaries, workspace, cfg["out_prefix"],
                cfg["subtitle"], include_audit_tables=want_audit, appendix=appendix_cfg,
            )
            unc_docx = workspace / "待确认与遗漏清单.docx"
            write_uncertainties_docx(unc_docx, summaries["uncertainties"], cfg["course_name"])
            verify_targets_docx.extend([main_docx, unc_docx])
            compiled_records["docx"] = main_docx.name
            compiled_records["uncertainties"] = unc_docx.name
            print(f"[DOCX] 已按需生成：{main_docx.name} & {unc_docx.name}")

        main_pdf_page_map: Dict[str, int] = {}
        if not args.no_pdf:
            main_pdf = workspace / f"{cfg['out_prefix']}.pdf"
            pgs, max_d = _compile_study_pdf(
                main_pdf, chapters, summaries, cfg["out_prefix"], cfg["subtitle"],
                include_globals=want_global_summary, include_appendix=True, sheet_out=meta_dir / "verify_pdf_sheet.png",
                out_token_pages=main_pdf_page_map,
            )
            compiled_records["pdf"] = main_pdf.name
            size_mb = main_pdf.stat().st_size / (1024 * 1024)
            print(f"[PDF] 已生成：{main_pdf.name}（engine={pdf_engine}，{pgs} 页，{size_mb:.2f} MB，原生 {max_d} 级大纲书签）")

        if args.cheatsheet and not args.no_pdf:
            cs_pdf = workspace / f"{cfg['course_name']}考前速查小册子.pdf"
            if pdf_engine == "html":
                cs_html, cs_spec = build_cheatsheet_pdf_html(chapters, summaries, cfg["course_name"], include_cover=want_cover)
                cs_pgs, _ = render_html_to_pdf_via_browser(
                    cs_pdf, cs_html, cs_spec, f"{cfg['course_name']}考前速查小册子", meta_dir, author=cfg["author"], has_cover=want_cover
                )
                verify_targets_pdf.append((cs_pdf, False, 1, None))
            else:
                cs_blks = build_cheatsheet_blocks(chapters, summaries, cfg["course_name"], include_print_toc=want_print_toc)
                cs_pgs, _ = render_blocks_to_pdf(cs_pdf, cs_blks, workspace, f"{cfg['course_name']} 考前速查", build_toc_links=want_print_toc)
                verify_targets_pdf.append((cs_pdf, want_print_toc, 1, None))
            compiled_records["cheatsheet"] = cs_pdf.name
            print(f"[CHEATSHEET] 已生成：{cs_pdf.name}（{cs_pgs} 页）")

        if args.split_chapters and not args.no_pdf:
            split_dir = workspace / "chapters"
            split_paths: List[str] = []
            for ch in chapters:
                ch_sum = collect_global_summaries([ch], cfg)
                ch_title = f"第{ch['chapter_num']:02d}章_{safe_filename(_clean_chapter_title(ch['chapter_title']))}"
                sp_pdf = split_dir / f"{ch_title}.pdf"
                sp_pgs, _ = _compile_study_pdf(
                    sp_pdf, [ch], ch_sum,
                    f"{cfg['course_name']} {format_chapter_heading(ch['chapter_num'], ch['chapter_title'])}",
                    ch.get("ppt_range", ""), include_globals=False, include_appendix=False, sheet_out=None,
                )
                split_paths.append(rel_to_workspace(sp_pdf, workspace))
                print(f"[SPLIT] 已生成：{rel_to_workspace(sp_pdf, workspace)}（{sp_pgs} 页）")
            compiled_records["split_chapters"] = split_paths

        if args.web:
            web_mod = _load_web_exporter()
            web_res = web_mod.export_web_reader(
                chapters=chapters, summaries=summaries, cfg=cfg, workspace=workspace,
                out_prefix=cfg["out_prefix"], single_file=want_single_file, outline_depth=args.outline_depth,
                include_globals=want_global_summary, page_map=main_pdf_page_map or None,
            )
            verify_targets_web.append((web_res["html_path"], web_res.get("missing_images", [])))
            compiled_records["web_html"] = web_res["html_path"].name
            if not want_single_file:
                compiled_records["web_res_dir"] = web_res["res_dir"].name

    update_compiled_state(meta_dir, compiled_records)

    if args.verify:
        all_errs: List[str] = []
        for dp in verify_targets_docx:
            all_errs.extend(verify_docx_file(dp))
        for pp, has_toc, min_depth, sheet_p in verify_targets_pdf:
            all_errs.extend(
                verify_pdf_file(pp, expect_toc_links=has_toc, min_outline_depth=min_depth, render_sheet_to=sheet_p)
            )
        if verify_targets_web:
            web_mod = _load_web_exporter()
            for wp, miss_imgs in verify_targets_web:
                if miss_imgs:
                    all_errs.append(f"{wp.name}: 存在 {len(miss_imgs)} 张源文件缺失的图片 -> {miss_imgs[:5]}")
                all_errs.extend(web_mod.verify_web_output(wp))
        if all_errs:
            print(f"[VERIFY FAIL] 发现 {len(all_errs)} 项问题：")
            for idx, err in enumerate(all_errs, 1):
                print(f"  {idx:02d}. {err}")
            return 1
        print(
            f"[VERIFY PASS] 全部校验通过！PDF={len(verify_targets_pdf)} 份，DOCX={len(verify_targets_docx)} 份，WEB={len(verify_targets_web)} 份（原生大纲/媒体/链接均有效）"
        )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
