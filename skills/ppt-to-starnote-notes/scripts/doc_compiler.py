#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Course-agnostic StarNote Portrait A4 .pdf (with mandatory 3-level native /Outlines),
offline interactive WebP HTML (--web), and optional on-demand Word .docx (--with-docx)
compiler for ppt-to-starnote-notes (v2).

Features:
- Automatically merges split shards (e.g. ch04a.json + ch04b.json) by chapter_num.
- Default compact StarNote PDF layout:
  * Always embeds native 3-level PDF /Outlines bookmark tree (Chapter -> Section -> KP,
    with ★ prefix on exam_level=='core' items).
  * No printed TOC page by default (opt-in via --with-print-toc).
  * No bloated cover explanation box, no chapter coverage tables or six-dim index by
    default (opt-in via --with-audit-tables).
  * Automatic 2-column side-by-side image_pair layout for consecutive normal original
    slides (skips directory/cover slides, 1-line compact captions; aux & ultra-wide
    figures occupy full width) to eliminate half-page white holes.
  * Full syllabus-fusion support: chapter syllabus_card, section/KP exam_level &
    named_exercises badges, and course_config.json appendix.
- Optional --web exporting standalone single-file offline WebP HTML reader via web_exporter.py (pass --external-assets for external asset folder).
- Optional --with-docx generating Portrait A4 .docx + '待确认与遗漏清单.docx' (--no-docx
  retained for CLI backward compatibility).
- Optional --cheatsheet, --split-chapters, --only-chapter <N>, and --verify.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

from PIL import Image, ImageDraw, ImageFont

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

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

BROWSER_CANDIDATES = [
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
]

DEFAULT_SIX_DIM_INDEX: List[Dict[str, Any]] = [
    {"label": "一、核心概念与定义", "keywords": ["概念", "定义", "特征", "模型", "体系", "基本"]},
    {"label": "二、关键原理与机制", "keywords": ["原理", "机制", "过程", "流程", "算法", "控制", "调度", "协议"]},
    {"label": "三、公式与定量计算", "keywords": ["公式", "计算", "效率", "速率", "概率", "时延", "吞吐", "开销"]},
    {"label": "四、重要对比与辨析", "keywords": ["对比", "区别", "比较", "异同", "优缺点", "适用"]},
    {"label": "五、典型例题与案例", "keywords": ["例题", "案例", "实例", "推导", "演示"]},
    {"label": "六、易错点与高频考点", "keywords": ["易错", "陷阱", "注意", "混淆", "考点", "高频"]},
]

FORBIDDEN_TEXT_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("Markdown标题", re.compile(r"(?:^|\n)\s*#{1,6}\s+")),
    ("Markdown代码围栏", re.compile(r"```")),
    ("Markdown表格线", re.compile(r"\|\s*:?-{2,}:?\s*\|")),
    ("Markdown反引号", re.compile(r"`[^`\n]+`")),
    ("偷懒词(见PPT)", re.compile(r"(?:详见|见)\s*(?:原)?(?:PPT|课件|幻灯片)")),
    ("偷懒词(同上)", re.compile(r"(?:^|[，。；：\s])同上(?:$|[，。；：\s])")),
    ("偷懒词(略。)", re.compile(r"(?<![策省忽简粗大概])略[。．.]")),
]

_RE_STRIP_HL_RED = re.compile(r"(?<!=)==(?!\s)((?:(?!==)[^\n])+?)(?<!\s)==(?!=)")
_RE_STRIP_HL_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+)")
_RE_STRIP_BOLD = re.compile(r"(?<!\*)\*\*(?!\s)((?:(?!\*\*)[^\n])+?)(?<!\s)\*\*(?!\*)")
_RE_STRIP_TAGS = re.compile(r"<[^>]+>")

_RE_CODE_LANG_PLUS = re.compile(
    r"(?<![A-Za-z0-9_])(?:dev-c|vc|clang|notepad|c|g)\+\+(?!\+)",
    re.IGNORECASE,
)
_RE_PLUS_PAIR = re.compile(r"(?<!\+)\+\+(?!\+)")
_RE_POSTFIX_IDENT = re.compile(r"(?<![A-Za-z0-9_+])([A-Za-z_][A-Za-z0-9_]*)$")
_RE_POSTFIX_AFTER = re.compile(r"^(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_PREFIX_AFTER = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_UPPER_ACRONYM = re.compile(r"[A-Z]{2,}")
_RE_INC_PAIR_SEP = re.compile(r"^\s*(?:与|和|及|跟|或|vs\.?|/|、|,|，|\s)\s*$", re.IGNORECASE)


def _is_plausible_inc_var(ident: str) -> bool:
    return bool(ident) and not _RE_UPPER_ACRONYM.search(ident)


def _protect_code_plus_tokens(s: str) -> Tuple[str, List[str]]:
    tokens: List[str] = []

    def _stash(val: str) -> str:
        idx = len(tokens)
        tokens.append(val)
        return f"\uE000P{idx}\uE001"

    def _sub_lang_plus(m: re.Match[str]) -> str:
        start, end = m.start(), m.end()
        if start >= 2 and s[start - 2 : start] == "++" and (start == 2 or s[start - 3] != "+"):
            nl = s.find("\n", end)
            rest_line = s[end : (nl if nl != -1 else len(s))]
            if re.match(r"^[，。、；：！？,.;:!?）)\]》」]\s*\+\+\S", rest_line):
                return m.group(0)
            if not re.match(r"^(?!\s*\+\+)(?:(?!\+\+)[^\n])*?(?<!\s)\+\+(?!\+)", rest_line):
                return m.group(0)
        return _stash(m.group(0))

    s = _RE_CODE_LANG_PLUS.sub(_sub_lang_plus, s)

    out_lines: List[str] = []
    for line in s.split("\n"):
        if "++" not in line:
            out_lines.append(line)
            continue
        matches = list(_RE_PLUS_PAIR.finditer(line))
        if not matches:
            out_lines.append(line)
            continue

        def _postfix_ident(pos: int, end: int) -> Optional[str]:
            if not _RE_POSTFIX_AFTER.match(line[end:]):
                return None
            m_id = _RE_POSTFIX_IDENT.search(line[:pos])
            if not m_id:
                return None
            ident = m_id.group(1)
            return ident if _is_plausible_inc_var(ident) else None

        def _has_unambiguous_close(after_idx: int, pre_end_in_line: int) -> bool:
            for k in range(after_idx + 1, len(matches)):
                mp, me = matches[k].start(), matches[k].end()
                if mp > 0 and not line[mp - 1].isspace():
                    post_id = _postfix_ident(mp, me)
                    if not post_id:
                        return True
                    mid = line[pre_end_in_line : mp - len(post_id)]
                    if not _RE_INC_PAIR_SEP.match(mid):
                        return True
            return False

        def _has_any_close(after_idx: int) -> bool:
            for k in range(after_idx + 1, len(matches)):
                mp = matches[k].start()
                if mp > 0 and not line[mp - 1].isspace():
                    return True
            return False

        buf: List[str] = []
        last = 0
        in_ul = False
        for idx_m, m in enumerate(matches):
            pos, end = m.start(), m.end()
            before = line[:pos]
            after = line[end:]
            if in_ul:
                if pos > 0 and not line[pos - 1].isspace():
                    in_ul = False
                continue
            if _postfix_ident(pos, end):
                buf.append(line[last:pos])
                buf.append(_stash("++"))
                last = end
                continue
            is_pre_ctx = (pos == 0) or not (before[-1].isalnum() or before[-1] in "_+")
            m_pre = _RE_PREFIX_AFTER.match(after) if is_pre_ctx else None
            if m_pre and _is_plausible_inc_var(m_pre.group(1)) and not _has_unambiguous_close(idx_m, end + len(m_pre.group(1))):
                buf.append(line[last:pos])
                buf.append(_stash("++"))
                last = end
                continue
            if after and not after[0].isspace() and _has_any_close(idx_m):
                in_ul = True
        buf.append(line[last:])
        out_lines.append("".join(buf))
    return "\n".join(out_lines), tokens


def _restore_code_plus_tokens(s: str, tokens: List[str]) -> str:
    for idx, tok in enumerate(tokens):
        s = s.replace(f"\uE000P{idx}\uE001", tok)
    return s


def strip_rich_markup(text: Any) -> str:
    s = str(text if text is not None else "")
    s = _RE_STRIP_TAGS.sub("", s)
    s, plus_tokens = _protect_code_plus_tokens(s)
    for _ in range(3):
        ns = _RE_STRIP_HL_RED.sub(r"\1", s)
        ns = _RE_STRIP_HL_UL.sub(r"\1", ns)
        ns = _RE_STRIP_BOLD.sub(r"\1", ns)
        if ns == s:
            break
        s = ns
    s = _restore_code_plus_tokens(s, plus_tokens)
    return s.strip()


_RE_CHAPTER_PREFIX = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\s*[:：\-—·.\s]*",
    re.IGNORECASE,
)


def _clean_chapter_title(chapter_title: str) -> str:
    orig_clean = strip_rich_markup(chapter_title)
    stripped = _RE_CHAPTER_PREFIX.sub("", orig_clean).strip()
    return stripped or orig_clean


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    """Format '第X章 标题' while stripping any redundant leading chapter prefix."""
    return f"第{chapter_num}章 {_clean_chapter_title(chapter_title)}"


def find_headless_browser() -> Optional[Path]:
    for p in BROWSER_CANDIDATES:
        if p.exists():
            return p
    for name in ("chrome", "google-chrome", "msedge", "chromium", "chromium-browser"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None

PAGE_W_PT = 595.0
PAGE_H_PT = 842.0

DIR_SLIDE_PAT = re.compile(
    r"(?:本章目录|章节目录|课程目录|内容目录|本节目录|PPT目录|课件目录|目录页|封面页|章封面|章节封面|标题页|课程封面|本章知识框架图?$)"
)
DIR_SLIDE_EXACT = {"目录", "封面", "提纲", "大纲", "本章提纲", "学习目录", "章节目录", "本章目录"}


def is_dir_or_cover_slide(oimg: Dict[str, Any]) -> bool:
    if bool(oimg.get("is_dir_slide")):
        return True
    cap = str(oimg.get("caption", "") or "").strip()
    if not cap:
        return False
    if cap in DIR_SLIDE_EXACT:
        return True
    return bool(DIR_SLIDE_PAT.search(cap))


def compact_orig_caption(oimg: Dict[str, Any]) -> str:
    cap = str(oimg.get("caption", "") or "").strip()
    src = str(oimg.get("source", "") or "").strip()
    if cap and src and src not in cap:
        return f"原图：{cap}（{src}）"
    return f"原图：{cap or src or '课件图示'}"


def _format_exam_suffix(exam_level: Any, named_exercises: Any) -> str:
    lvl = str(exam_level or "").strip().lower()
    parts: List[str] = []
    if lvl == "core":
        parts.append("[★ 大纲核心重点]")
    elif lvl == "exam":
        parts.append("[大纲考点]")
    for ex in (named_exercises or []):
        s = str(ex).strip()
        if s:
            parts.append(f"[{s}]")
    return (" " + " ".join(parts)) if parts else ""


def now_iso() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def natural_sort_key(text: str) -> List[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("_")
    return cleaned[:48] or "chapter"


def init_qt() -> Any:
    if _PYSIDE6_IMPORT_ERR is not None:
        raise RuntimeError(
            f"当前 Python 环境缺少 PySide6（{_PYSIDE6_IMPORT_ERR}），无法执行 PDF 渲染或 PDF 校验；"
            "可改用含 PySide6 的解释器（如 D:\\anaconda3\\python.exe），或使用 --no-pdf --web 仅生成网页版。"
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
    return app


def load_course_config(workspace: Path, meta_dir: Path, config_arg: str, course_name_arg: str, out_prefix_arg: str) -> Dict[str, Any]:
    cfg: Dict[str, Any] = {}
    candidates = []
    if config_arg:
        candidates.append(Path(config_arg))
    candidates.extend([workspace / "course_config.json", meta_dir / "course_config.json"])
    for cand in candidates:
        if cand.exists():
            try:
                cfg = json.loads(cand.read_text(encoding="utf-8"))
                break
            except Exception as exc:
                print(f"[WARN] 无法读取配置文件 {cand}: {exc}")

    course_name = course_name_arg or cfg.get("course_name") or (workspace.name if workspace.name not in (".", "") else "课程")
    cfg["course_name"] = course_name
    cfg["subtitle"] = cfg.get("subtitle") or "StarNote 精选配图 · 重点高亮 · 教练合一复习笔记"
    cfg["author"] = cfg.get("author") or "ppt-to-starnote-notes"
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


def load_and_merge_chapters(data_dir: Path, only_chapter: Optional[int] = None) -> List[Dict[str, Any]]:
    if not data_dir.exists():
        raise FileNotFoundError(f"章节 JSON 目录不存在: {data_dir}")
    files = sorted(data_dir.glob("*.json"), key=lambda p: natural_sort_key(p.name))
    if not files:
        raise FileNotFoundError(f"章节 JSON 目录为空: {data_dir}")

    grouped: Dict[int, List[Dict[str, Any]]] = {}
    for fp in files:
        data = json.loads(fp.read_text(encoding="utf-8"))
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

        # Merge sections cleanly; if two shards continue the same sec_id, merge their knowledge_points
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

    # Build 6-dimensional exam index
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
# Pure-Python OOXML (.docx) Writer
# ---------------------------------------------------------------------------

def _docx_styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:cs="Microsoft YaHei"/>
        <w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="1F2937"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="80" w:line="280" w:lineRule="auto"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="160"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="48"/><w:szCs w:val="48"/><w:color w:val="14532D"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="220" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="14532D"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:color w:val="1E293B"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="4338CA"/></w:rPr>
  </w:style>
</w:styles>"""


def _docx_footer_xml(title: str) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">{xml_escape(title)}  |  第 </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t> 页</w:t></w:r>
  </w:p>
</w:ftr>"""


def write_docx_notes(
    out_path: Path,
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    workspace: Path,
    title: str,
    subtitle: str,
    include_audit_tables: bool = False,
    appendix: Optional[Dict[str, Any]] = None,
) -> Path:
    media_files: List[Tuple[str, Path]] = []
    media_map: Dict[str, Tuple[str, int, int]] = {}
    rid_counter = 2  # rId1 styles, rId2 footer -> start media at rId3
    rid_counter = 3
    docpr_counter = 1

    def register_image(rel_path: str) -> Optional[Tuple[str, int, int]]:
        nonlocal rid_counter
        norm = str(rel_path).replace("\\", "/")
        if norm in media_map:
            return media_map[norm]
        fp = workspace / norm
        if not fp.exists():
            return None
        with Image.open(fp) as im:
            w_px, h_px = im.size
        ext = fp.suffix.lower().lstrip(".") or "png"
        if ext not in ("png", "jpg", "jpeg"):
            ext = "png"
        rid = f"rId{rid_counter}"
        rid_counter += 1
        media_name = f"media/img_{len(media_files) + 1:04d}.{ext}"
        media_files.append((media_name, fp))
        # Fit max width 15.2cm (5472000 EMU), max height 11.5cm (4140000 EMU)
        max_cx = 5472000
        max_cy = 4140000
        cx = w_px * 9525
        cy = h_px * 9525
        scale = min(1.0, max_cx / max(1, cx), max_cy / max(1, cy))
        cx = max(95250, int(cx * scale))
        cy = max(95250, int(cy * scale))
        info = (rid, cx, cy)
        media_map[norm] = info
        return info

    def run_xml(text: str, bold: bool = False, size_hp: int = 20, color: str = "1F2937", code: bool = False) -> str:
        font_face = "Consolas" if code else "Microsoft YaHei"
        b_tag = "<w:b/>" if bold else ""
        clean_t = str(text) if code else strip_rich_markup(text)
        return (
            f'<w:r><w:rPr><w:rFonts w:ascii="{font_face}" w:eastAsia="Microsoft YaHei" w:hAnsi="{font_face}"/>'
            f'{b_tag}<w:sz w:val="{size_hp}"/><w:szCs w:val="{size_hp}"/><w:color w:val="{color}"/></w:rPr>'
            f'<w:t xml:space="preserve">{xml_escape(clean_t)}</w:t></w:r>'
        )

    def para_xml(
        content: str | List[str],
        style: Optional[str] = None,
        space_before: int = 40,
        space_after: int = 70,
        align: Optional[str] = None,
        keep_next: bool = False,
        page_break: bool = False,
        bold: bool = False,
        size_hp: int = 20,
        color: str = "1F2937",
    ) -> str:
        ppr = []
        if style:
            ppr.append(f'<w:pStyle w:val="{style}"/>')
        if keep_next:
            ppr.append("<w:keepNext/>")
        if page_break:
            ppr.append("<w:pageBreakBefore/>")
        if align:
            ppr.append(f'<w:jc w:val="{align}"/>')
        ppr.append(f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="276" w:lineRule="auto"/>')
        ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>"
        if isinstance(content, list):
            runs = "".join(content)
        else:
            lines = str(content).split("\n")
            runs_parts = []
            for idx, ln in enumerate(lines):
                if idx > 0:
                    runs_parts.append("<w:r><w:br/></w:r>")
                runs_parts.append(run_xml(ln, bold=bold, size_hp=size_hp, color=color))
            runs = "".join(runs_parts)
        return f"<w:p>{ppr_xml}{runs}</w:p>"

    def _as_text_block(val: Any) -> str:
        if isinstance(val, list):
            return "\n".join(str(x).strip() for x in val if str(x if x is not None else "").strip())
        return str(val if val is not None else "")

    def labeled_para(label: str, text: Any) -> str:
        body_txt = _as_text_block(text)
        if not body_txt.strip():
            return ""
        lbl_xml = para_xml(
            [run_xml(label, bold=True, size_hp=20, color="14532D")],
            space_before=70,
            space_after=20,
            keep_next=True,
        )
        body_xml = para_xml(body_txt, space_before=0, space_after=65, size_hp=20, color="1F2937")
        return lbl_xml + body_xml

    def card_box(lines: List[Tuple[str, bool, str]], bg_hex: str = "ECFDF5", accent_hex: str = "14532D") -> str:
        inner = []
        for text, is_b, col in lines:
            inner.append(para_xml(text, space_before=20, space_after=40, bold=is_b, size_hp=19, color=col))
        return (
            '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>'
            '<w:tblBorders><w:left w:val="single" w:sz="24" w:space="0" w:color="' + accent_hex + '"/>'
            '<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tblBorders></w:tblPr>'
            '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc>'
            '<w:tcPr><w:tcW w:w="9026" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="' + bg_hex + '"/>'
            '<w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/>'
            '<w:left w:w="180" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar></w:tcPr>'
            + "".join(inner)
            + "</w:tc></w:tr></w:tbl>"
        )

    def word_table(headers: Sequence[str], rows: Sequence[Sequence[Any]], header_hex: str = "14532D") -> str:
        n_cols = max(1, len(headers))
        col_w = int(9026 / n_cols)
        grid = "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(n_cols))
        hdr_cells = []
        for h in headers:
            hdr_cells.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>'
                f'<w:shd w:val="clear" w:color="auto" w:fill="{header_hex}"/></w:tcPr>'
                + para_xml(str(h), space_before=20, space_after=20, bold=True, size_hp=18, color="FFFFFF")
                + "</w:tc>"
            )
        tr_hdr = f'<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{"".join(hdr_cells)}</w:tr>'
        trs = [tr_hdr]
        for r_idx, row in enumerate(rows):
            fill = "FFFFFF" if r_idx % 2 == 0 else "F8FAFC"
            cells = []
            for ci in range(n_cols):
                val = str(row[ci]) if ci < len(row) else ""
                cells.append(
                    f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>'
                    f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>'
                    + para_xml(val, space_before=20, space_after=20, size_hp=18, color="1F2937")
                    + "</w:tc>"
                )
            trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{"".join(cells)}</w:tr>')
        return (
            '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>'
            '<w:tblBorders>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            '</w:tblBorders></w:tblPr>'
            f'<w:tblGrid>{grid}</w:tblGrid>{"".join(trs)}</w:tbl>'
        )

    def img_para(rel_path: str, caption: str) -> str:
        nonlocal docpr_counter
        info = register_image(rel_path)
        if not info:
            return para_xml(f"[图片缺失: {rel_path}] {caption}", color="DC2626", size_hp=18)
        rid, cx, cy = info
        doc_id = docpr_counter
        docpr_counter += 1
        pic_xml = (
            f'<w:p><w:pPr><w:jc w:val="center"/><w:keepNext/><w:spacing w:before="60" w:after="20"/></w:pPr>'
            f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" '
            f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:docPr id="{doc_id}" name="Img{doc_id}"/>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:nvPicPr><pic:cNvPr id="{doc_id}" name="Img{doc_id}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
            f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
        )
        cap_xml = para_xml(caption, space_before=10, space_after=80, align="center", size_hp=17, color="475569")
        return pic_xml + cap_xml

    body: List[str] = []
    # Cover
    body.append(para_xml(title, style="Title", space_before=900, space_after=120, align="center"))
    body.append(para_xml(subtitle, space_before=40, space_after=240, align="center", size_hp=24, color="475569"))
    st = summaries["stats"]
    body.append(
        card_box(
            [
                (f"整理范围：共 {st['chapters']} 章，{st['kps']} 个知识点", True, "14532D"),
                (f"配图规模：原课件图 {st['original_images']} 张 + 自绘辅助图 {st['aux_figures']} 张（均明确标注“非原图”）", False, "1F2937"),
                ("适用场景：Word 深度精读 + StarNote / 平板分屏高亮批注", False, "475569"),
            ]
        )
    )
    body.append(para_xml("总目录概览", style="Heading1", page_break=True))
    toc_rows = [
        [f"第 {ch['chapter_num']} 章", _clean_chapter_title(ch["chapter_title"]), ch.get("ppt_range", ""), str(sum(len(s.get("knowledge_points", [])) for s in ch.get("sections", [])))]
        for ch in chapters
    ]
    body.append(word_table(["章节", "章节标题", "覆盖课件范围", "知识点数"], toc_rows))

    def _append_docx_exercise_card(
        ex: Dict[str, Any],
        default_num: str,
        default_type: str,
        accent_hex: str,
        title_hex: str,
    ) -> None:
        q_num = str(ex.get("number") or default_num)
        syl_tag = " [★ 大纲点名]" if ex.get("syllabus_named") else ""
        q_lines: List[Tuple[str, bool, str]] = [
            (f"{q_num}（{ex.get('type', default_type)}）{syl_tag}", True, title_hex),
            (str(ex.get("stem") or ex.get("question") or ""), False, "111827"),
        ]
        for opt in ex.get("options", []) or []:
            q_lines.append((f"  {opt}", False, "334155"))
        q_lines.append((f"【参考答案】{ex.get('answer', '')}", True, "14532D"))
        expl = str(ex.get("ppt_explanation") or ex.get("explanation") or "").strip()
        supp = str(ex.get("supplement_explanation") or "").strip()
        if expl:
            tag = "【AI补充解析】" if ex.get("ai_supplemented") and not ex.get("ppt_explanation") else "【解析】"
            q_lines.append((f"{tag}{expl}", False, "1F2937"))
        if supp:
            q_lines.append((f"【补充解析】{supp}", False, "1F2937"))
        body.append(card_box(q_lines, bg_hex="F8FAFC", accent_hex=accent_hex))
        for fig in ex.get("figures", []) or []:
            if isinstance(fig, dict) and fig.get("file"):
                body.append(img_para(fig["file"], str(fig.get("caption", "题干配图") or "题干配图")))

    def _append_docx_exercise_refs(refs: Any, heading: str) -> None:
        if not refs:
            return
        lines: List[Tuple[str, bool, str]] = [(f"📖 {heading}", True, "B45309")]
        for item in refs:
            if isinstance(item, str):
                t = item.strip()
                if t:
                    lines.append((f"• {t}", False, "1F2937"))
            elif isinstance(item, dict):
                t = str(item.get("title") or item.get("number") or "").strip()
                if not t:
                    continue
                src = str(item.get("source") or "").strip()
                note = str(item.get("syllabus_note") or item.get("note") or "").strip()
                line = f"• {t}" + (f" [{src}]" if src else "") + (f" — {note}" if note else "")
                lines.append((line, False, "1F2937"))
        if len(lines) > 1:
            body.append(card_box(lines, bg_hex="FFFBEB", accent_hex="D97706"))

    # Chapters
    for ch in chapters:
        body.append(para_xml(format_chapter_heading(ch["chapter_num"], ch["chapter_title"]), style="Heading1", page_break=True))
        if ch.get("ppt_range"):
            body.append(labeled_para("课件范围", ch["ppt_range"]))
        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named")):
            sc_title = str(sc.get("title") or f"第{ch['chapter_num']}章 复习大纲高频考点")
            sc_lines: List[Tuple[str, bool, str]] = [(f"★ {sc_title}", True, "92400E")]
            for item in (sc.get("core") or []):
                sc_lines.append((f"• {item}", False, "1F2937"))
            if sc.get("exam"):
                sc_lines.append((f"一般考点：{'；'.join(sc['exam'])}", False, "475569"))
            if sc.get("named"):
                sc_lines.append((f"点名习题 / 实验 / 图表：{' ｜ '.join(sc['named'])}", True, "B45309"))
            body.append(card_box(sc_lines, bg_hex="FFFBEB", accent_hex="D97706"))
        _append_docx_exercise_refs(ch.get("exercise_refs"), "本章大纲点名 · 书本自查题（原题见教材，自行翻书）")
        if include_audit_tables or not (isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named"))):
            if ch.get("knowledge_framework"):
                body.append(card_box([("知识框架总览", True, "14532D"), (ch["knowledge_framework"], False, "1F2937")]))
            if ch.get("learning_objectives"):
                objs = [("学习目标与能力要求", True, "4338CA")] + [(f"• {o}", False, "1F2937") for o in ch["learning_objectives"]]
                body.append(card_box(objs, bg_hex="EEF2FF", accent_hex="4338CA"))
            if ch.get("key_points_and_pitfalls"):
                kpp = [("本章重点与高频易错点", True, "B45309")] + [(f"• {p}", False, "1F2937") for p in ch["key_points_and_pitfalls"]]
                body.append(card_box(kpp, bg_hex="FFFBEB", accent_hex="B45309"))

        for sec in ch.get("sections", []) or []:
            sec_sfx = _format_exam_suffix(sec.get("exam_level"), sec.get("named_exercises"))
            body.append(para_xml(f"{sec['sec_id']} {sec['sec_title']}{sec_sfx}", style="Heading2"))
            if sec.get("summary"):
                sum_txt = _as_text_block(sec["summary"])
                if sum_txt.strip():
                    body.append(para_xml(sum_txt, size_hp=20, color="334155"))
            for kp in sec.get("knowledge_points", []) or []:
                kp_sfx = _format_exam_suffix(kp.get("exam_level"), kp.get("named_exercises"))
                src_p = f"（{kp.get('ppt_source', '')}）" if kp.get("ppt_source") else ""
                body.append(para_xml(f"{kp['kp_id']} {kp['kp_title']}{src_p}{kp_sfx}", style="Heading3"))

                # Group images by normalized `after` anchor so images stay beside their points
                d_img_buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
                for oimg in kp.get("original_images", []) or []:
                    if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
                        continue
                    ak = str(oimg.get("after") or oimg.get("anchor") or oimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    d_img_buckets.setdefault(ak, ([], []))[0].append(oimg)
                for aimg in kp.get("aux_figures", []) or []:
                    if not isinstance(aimg, dict):
                        continue
                    ak = str(aimg.get("after") or aimg.get("anchor") or aimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    d_img_buckets.setdefault(ak, ([], []))[1].append(aimg)

                def _emit_docx_imgs(anchor_key: str) -> None:
                    o_l, a_l = d_img_buckets.pop(anchor_key, ([], []))
                    for oimg in o_l:
                        body.append(img_para(oimg.get("file", ""), compact_orig_caption(oimg)))
                    for aimg in a_l:
                        cap = str(aimg.get("caption", "非原图") or "").strip()
                        if aimg.get("legend"):
                            cap += f"（{aimg['legend']}）"
                        body.append(img_para(aimg.get("file", ""), cap))

                has_def = bool(kp.get("definition"))
                if has_def:
                    def_txt = _as_text_block(kp["definition"])
                    if def_txt.strip():
                        body.append(para_xml(def_txt, size_hp=20, color="1F2937"))
                    _emit_docx_imgs("definition")
                mech_val = kp.get("mechanism")
                if mech_val:
                    mech_t = str(kp.get("mechanism_title") or "").strip()
                    if isinstance(mech_val, list) and any(k.startswith("mechanism:") for k in d_img_buckets):
                        if has_def or mech_t:
                            body.append(para_xml(mech_t or "原理与要点", bold=True, size_hp=20, color="14532D", keep_next=True))
                        for m_i, m_item in enumerate(mech_val):
                            mt = _as_text_block(m_item)
                            if mt.strip():
                                body.append(para_xml(mt, size_hp=20, color="1F2937"))
                            _emit_docx_imgs(f"mechanism:{m_i}")
                        _emit_docx_imgs("mechanism")
                    else:
                        if has_def or mech_t:
                            body.append(labeled_para(mech_t or "原理与要点", mech_val))
                        else:
                            mt = _as_text_block(mech_val)
                            if mt.strip():
                                body.append(para_xml(mt, size_hp=20, color="1F2937"))
                        _emit_docx_imgs("mechanism")
                if kp.get("steps"):
                    st_title = str(kp.get("steps_title") or "").strip() or "执行步骤"
                    st_lines: List[Tuple[str, bool, str]] = [(st_title, True, "14532D")]
                    for st_i, st_item in enumerate(kp["steps"], 1):
                        if isinstance(st_item, dict):
                            t_s = str(st_item.get("title", "") or "").strip()
                            d_s = str(st_item.get("desc", "") or "").strip()
                            st_lines.append((f"{st_i}. {t_s}" + (f"：{d_s}" if d_s else ""), False, "1F2937"))
                        else:
                            st_lines.append((f"{st_i}. {st_item}", False, "1F2937"))
                    body.append(card_box(st_lines, bg_hex="F8FAFC", accent_hex="14532D"))
                    _emit_docx_imgs("steps")
                _emit_docx_imgs("_default")
                if kp.get("formulas"):
                    f_lines = [("公式与定量关系", True, "14532D")] + [(str(f), False, "1F2937") for f in kp["formulas"]]
                    body.append(card_box(f_lines))
                    _emit_docx_imgs("formulas")
                if kp.get("code"):
                    c_blk = kp["code"]
                    if isinstance(c_blk, dict):
                        c_raw = str(c_blk.get("code", ""))
                        c_note = str(c_blk.get("notes", "") or "")
                        c_title = str(c_blk.get("title") or "代码与配置")
                    else:
                        c_raw, c_note, c_title = str(c_blk), "", "代码与配置"
                    if c_raw.strip():
                        c_lines: List[Tuple[str, bool, str]] = [(c_title, True, "334155"), (c_raw, False, "0F172A")]
                        if c_note.strip():
                            c_lines.append((f"说明：{c_note}", False, "475569"))
                        body.append(card_box(c_lines, bg_hex="F1F5F9", accent_hex="334155"))
                    _emit_docx_imgs("code")
                if kp.get("fields"):
                    f_rows = [[x.get("name", ""), x.get("size_or_type", x.get("size", "")), x.get("meaning", "")] for x in kp["fields"]]
                    body.append(word_table(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows))
                    _emit_docx_imgs("fields")
                for t_idx, tbl in enumerate(kp.get("tables", []) or []):
                    if tbl.get("title"):
                        body.append(para_xml(f"表：{tbl['title']}", bold=True, size_hp=19, color="14532D", keep_next=True))
                    if tbl.get("headers"):
                        body.append(word_table(tbl["headers"], tbl.get("rows", [])))
                    _emit_docx_imgs(f"tables:{t_idx}")
                if kp.get("tables"):
                    _emit_docx_imgs("tables")
                ex_valid = [ex for ex in (kp.get("examples", []) or []) if _as_text_block(ex).strip()]
                for ex_idx, ex in enumerate(ex_valid, 1):
                    ex_lbl = "实例说明" if len(ex_valid) == 1 else f"实例说明 {ex_idx}"
                    body.append(labeled_para(ex_lbl, ex))
                if ex_valid:
                    _emit_docx_imgs("examples")
                for rem_k in list(d_img_buckets.keys()):
                    _emit_docx_imgs(rem_k)
                if kp.get("pitfalls"):
                    pf_lines = [("易错点提醒", True, "DC2626")] + [(f"• {p}", False, "1F2937") for p in kp["pitfalls"]]
                    body.append(card_box(pf_lines, bg_hex="FEF2F2", accent_hex="DC2626"))
                for co in kp.get("callouts", []) or []:
                    if not isinstance(co, dict):
                        continue
                    raw_style = co.get("style")
                    co_style = "exam" if (raw_style is None or str(raw_style).strip() == "") else (
                        str(raw_style).strip().lower() if str(raw_style).strip().lower() in ("exam", "tip", "warn", "note") else "tip"
                    )
                    co_txt = _as_text_block(co.get("content"))
                    if not co_txt.strip():
                        continue
                    co_map = {
                        "exam": ("FFFBEB", "D97706", "B45309"),
                        "tip": ("ECFDF5", "14532D", "14532D"),
                        "warn": ("FEF2F2", "DC2626", "B91C1C"),
                        "note": ("EFF6FF", "1D4ED8", "1E40AF"),
                    }
                    bg_h, acc_h, hd_h = co_map[co_style]
                    co_lines: List[Tuple[str, bool, str]] = []
                    if str(co.get("heading") or "").strip():
                        co_lines.append((str(co["heading"]).strip(), True, hd_h))
                    for ln in co_txt.split("\n"):
                        if ln.strip():
                            co_lines.append((ln, False, "1F2937"))
                    if co_lines:
                        body.append(card_box(co_lines, bg_hex=bg_h, accent_hex=acc_h))
                for iex_idx, iex in enumerate(kp.get("exercises", []) or [], 1):
                    if isinstance(iex, dict):
                        _append_docx_exercise_card(iex, f"随堂练习 {iex_idx}", "随堂练习", "0284C7", "0369A1")
                _append_docx_exercise_refs(kp.get("exercise_refs"), "大纲点名 · 书本自查题（原题见教材，自行翻书）")

            for sex_idx, sex in enumerate(sec.get("exercises", []) or [], 1):
                if isinstance(sex, dict):
                    _append_docx_exercise_card(sex, f"随堂练习 {sex_idx}", "随堂练习", "0284C7", "0369A1")
            _append_docx_exercise_refs(sec.get("exercise_refs"), "本节大纲点名 · 书本自查题（原题见教材，自行翻书）")

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        if ch_mock_exs:
            ex_title = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            body.append(para_xml(ex_title, style="Heading2"))
            for ex_idx, ex in enumerate(ch_mock_exs, 1):
                if isinstance(ex, dict):
                    _append_docx_exercise_card(ex, f"模拟练习 {ex_idx}", "模拟练习", "14532D", "1D4ED8")

        # Chapter tables (opt-in only)
        if include_audit_tables and ch.get("coverage_table"):
            body.append(para_xml(f"第{ch['chapter_num']}章 课件逐页覆盖对照表", style="Heading2"))
            rows = [[x.get("source", ""), x.get("topic", ""), x.get("target_sec", ""), x.get("status", "已覆盖")] for x in ch["coverage_table"]]
            body.append(word_table(["课件来源", "覆盖主题", "对应章节", "状态"], rows))

    # Global Summaries
    if len(chapters) > 1 or summaries["terms"] or summaries["formulas"] or summaries["protocols"] or summaries["comparisons"]:
        body.append(para_xml("全书核心汇总", style="Heading1", page_break=True))
        if summaries["terms"]:
            body.append(para_xml("核心术语表", style="Heading2"))
            t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
            body.append(word_table(["所属章节", "术语", "缩写", "精确释义"], t_rows))
        if summaries["formulas"]:
            body.append(para_xml("核心公式与计算汇总", style="Heading2"))
            f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
            body.append(word_table(["所属章节", "公式名称", "表达式", "参数与适用条件"], f_rows))
        if summaries["protocols"]:
            body.append(para_xml("核心机制与方案总览", style="Heading2"))
            p_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")] for x in summaries["protocols"]]
            body.append(word_table(["所属章节", "名称", "层次/范围", "核心要点"], p_rows))
        if summaries["comparisons"]:
            body.append(para_xml("重点对比辨析汇总", style="Heading2"))
            for comp in summaries["comparisons"]:
                if comp.get("title"):
                    body.append(para_xml(f"[{comp.get('chapter', '')}] {comp['title']}", bold=True, size_hp=19, color="4338CA", keep_next=True))
                if comp.get("headers"):
                    body.append(word_table(comp["headers"], comp.get("rows", [])))
        if include_audit_tables and summaries["six_dim"]:
            body.append(para_xml("考前六维复习索引", style="Heading2"))
            s_rows = [[d["label"], str(d["count"]), "；".join(d["items"][:12]) + (" 等" if len(d["items"]) > 12 else "")] for d in summaries["six_dim"]]
            body.append(word_table(["复习维度", "命中数", "关联知识点示例"], s_rows))

    # Optional Appendix
    if isinstance(appendix, dict) and any(appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms")):
        app_title = str(appendix.get("title") or "复习大纲考前速查专题")
        body.append(para_xml(f"★ {app_title}", style="Heading1", page_break=True))
        if appendix.get("intro"):
            body.append(para_xml(str(appendix["intro"]), size_hp=19, color="334155"))
        if appendix.get("syllabus_outline"):
            body.append(para_xml("复习大纲正文与索引", style="Heading2"))
            for ch_idx_s, ch_grp in enumerate(appendix["syllabus_outline"], 1):
                if not isinstance(ch_grp, dict):
                    continue
                items = ch_grp.get("items") or []
                if not items:
                    continue
                ch_head = str(ch_grp.get("chapter") or f"第 {ch_idx_s} 章").strip()
                if ch_head:
                    body.append(para_xml(ch_head, style="Heading3"))
                s_rows = []
                for it in items:
                    if not isinstance(it, dict):
                        continue
                    tgts = " / ".join(
                        str(t.get("label") or t.get("ref") or "").strip()
                        for t in (it.get("targets") or [])
                        if isinstance(t, dict) and (t.get("label") or t.get("ref"))
                    ) or "—"
                    s_rows.append([str(it.get("num", "") or ""), str(it.get("text", "") or ""), tgts])
                if s_rows:
                    body.append(word_table(["序号", "大纲考点内容", "关联章节 / 知识点"], s_rows))
        if appendix.get("checklist"):
            body.append(para_xml("考前点名习题与实验打卡表", style="Heading2"))
            c_rows = [
                [x.get("chapter", ""), x.get("item", x.get("label", "")), x.get("points", x.get("desc", "")), x.get("target_sec", "")]
                for x in appendix["checklist"]
                if isinstance(x, dict)
            ]
            body.append(word_table(["所属章节", "点名习题 / 实验 / 图表", "核心考点与答题关键", "对应小节"], c_rows))
        if appendix.get("comparisons"):
            body.append(para_xml("横向归纳比较详解", style="Heading2"))
            for comp in appendix["comparisons"]:
                if not isinstance(comp, dict):
                    continue
                if comp.get("title"):
                    body.append(para_xml(str(comp["title"]), style="Heading3"))
                if comp.get("headers"):
                    body.append(word_table(comp["headers"], comp.get("rows", [])))
        if appendix.get("commands"):
            body.append(para_xml("核心命令 / 工具速查", style="Heading2"))
            cmds = appendix["commands"]
            if isinstance(cmds, dict) and cmds.get("headers"):
                body.append(word_table(cmds["headers"], cmds.get("rows", [])))
            else:
                cmd_rows = [
                    [c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))]
                    for c in cmds
                    if isinstance(c, dict)
                ]
                body.append(word_table(["类别", "命令 / 工具", "常用法与考点说明"], cmd_rows))
        if appendix.get("terms"):
            body.append(para_xml("必知核心术语速记", style="Heading2"))
            t_rows = [
                [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))]
                for t in appendix["terms"]
                if isinstance(t, dict)
            ]
            body.append(word_table(["术语", "全称 / 缩写", "核心释义与考点"], t_rows))

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<w:body>"
        + "".join(body)
        + '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/>'
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:footer="680"/></w:sectPr>'
        "</w:body></w:document>"
    )

    rels_extra = "".join(
        f'<Relationship Id="rId{idx + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{name}"/>'
        for idx, (name, _) in enumerate(media_files)
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        + rels_extra
        + "</Relationships>"
    )
    pkg_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", pkg_rels_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", _docx_styles_xml())
        zf.writestr("word/footer1.xml", _docx_footer_xml(title))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        for media_name, src_fp in media_files:
            zf.write(src_fp, f"word/{media_name}")
    return out_path


def write_uncertainties_docx(out_path: Path, uncertainties: Sequence[Dict[str, Any]], title: str) -> Path:
    rows_xml = []
    headers = ["所属章节", "位置 / 课件出处", "待确认问题", "核查说明"]
    col_w = [1800, 2200, 2600, 2426]
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_w)
    hdr_cells = "".join(
        f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="14532D"/></w:tcPr>'
        f'<w:p><w:r><w:rPr><w:b/><w:sz w:val="19"/><w:color w:val="FFFFFF"/></w:rPr><w:t>{xml_escape(h)}</w:t></w:r></w:p></w:tc>'
        for h, w in zip(headers, col_w)
    )
    rows_xml.append(f'<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{hdr_cells}</w:tr>')
    data_list = list(uncertainties) or [{"chapter": "全书", "location": "全部章节", "issue": "无未决遗漏项", "note": "全部分片校验通过"}]
    for idx, u in enumerate(data_list):
        fill = "FFFFFF" if idx % 2 == 0 else "F8FAFC"
        vals = [u.get("chapter", ""), u.get("location", ""), u.get("issue", ""), u.get("note", "")]
        cells = "".join(
            f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>'
            f'<w:p><w:r><w:rPr><w:sz w:val="18"/><w:color w:val="1F2937"/></w:rPr><w:t xml:space="preserve">{xml_escape(str(v))}</w:t></w:r></w:p></w:tc>'
            for v, w in zip(vals, col_w)
        )
        rows_xml.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells}</w:tr>')

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>'
        f'<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>{xml_escape(title)} — 待确认与遗漏清单</w:t></w:r></w:p>'
        f'<w:p><w:r><w:t>共记录 {len(uncertainties)} 条待确认项。</w:t></w:r></w:p>'
        f'<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders>'
        '<w:top w:val="single" w:sz="6" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/>'
        '<w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>'
        f'</w:tblBorders></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{"".join(rows_xml)}</w:tbl>'
        '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/>'
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>'
        '</w:body></w:document>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        '</Relationships>'
    )
    pkg_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    cts = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '</Types>'
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", cts)
        zf.writestr("_rels/.rels", pkg_rels)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", _docx_styles_xml())
        zf.writestr("word/footer1.xml", _docx_footer_xml(f"{title} 待确认清单"))
        zf.writestr("word/_rels/document.xml.rels", rels)
    return out_path


# ---------------------------------------------------------------------------
# PDF Outline (/Outlines) & Clickable TOC (/Link) Pure-Python Injector
# ---------------------------------------------------------------------------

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
    (UTF-16BE BOM titles) and clickable TOC /Link annotations.
    """
    if not outline_roots and not toc_links:
        return

    raw = pdf_path.read_bytes()
    sx_matches = list(re.finditer(rb"startxref\s+(\d+)\s+%%EOF", raw))
    if not sx_matches:
        raise RuntimeError(f"{pdf_path.name}: 未找到 startxref，无法注入 PDF 目录大纲")
    old_startxref = int(sx_matches[-1].group(1))

    # Extract /Size, /Root, /Info, /ID from last trailer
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

    # Parse all existing non-stream object headers to locate Catalog, Pages Kids, and per-page Annots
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

    # 1. Allocate Outline tree objects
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
        # Open level 1 chapters (show their sections), collapse level 2 sections by default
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

        # Update Catalog cleanly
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

    # 2. Allocate clickable TOC /Link annotations grouped by source page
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

    # 3. Emit incremental update bytes with contiguous xref subsections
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
            # Classic PDF xref entry is strictly 20 bytes: 10-digit offset, sp, 5-digit gen, sp, 'n', ' ', '\n'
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


# ---------------------------------------------------------------------------
# 3-Pass Portrait A4 PDF Renderer (QPdfWriter + QPainter)
# ---------------------------------------------------------------------------

def render_blocks_to_pdf(
    out_pdf: Path,
    blocks: List[Dict[str, Any]],
    workspace: Path,
    footer_title: str,
    build_toc_links: bool = True,
) -> Tuple[int, List[OutlineNode]]:
    """
    Execute 3-pass layout + rendering and inject multi-level PDF /Outlines + TOC /Links.
    Returns (total_pages, outline_roots).
    """
    init_qt()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    # Create temporary/target QPdfWriter at 150 DPI
    dpi = 150
    w_px = int(round(PAGE_W_PT / 72.0 * dpi))  # ~1240 px
    h_px = int(round(PAGE_H_PT / 72.0 * dpi))  # ~1754 px
    ml, mr, mt, mb = 72, 72, 76, 78
    cw = w_px - ml - mr

    # Fonts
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
            fp = workspace / norm
            if fp.exists():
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

        for b_idx, blk in enumerate(active_blocks):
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
                    # Top accent band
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
                y = h_px - mb  # Force page break after cover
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
                    # Multi-page card: paginate cleanly by line chunks without dropping any text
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
                    fp = workspace / str(blk["file"]).replace("\\", "/")
                    if fp.exists():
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
                    cap_hs = [
                        measure_text_rect(f_small, it.get("caption", ""), col_w - 8)
                        for it in pair_items
                    ]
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
                            # Subtle card border for visual alignment
                            painter.setPen(QPen(QColor("#E2E8F0"), 1))
                            painter.drawRect(QRectF(col_x, y, col_w, row_img_h + row_cap_h + 12))
                            fp = workspace / str(it["file"]).replace("\\", "/")
                            if fp.exists():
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

    # Pass 1: measure anchor page numbers & y coordinates
    _, anchors1, _, _ = run_pass(blocks, dry_run=True, toc_page_map={})
    # Pass 2: stabilize TOC pagination + total page count
    total_pgs, anchors2, _, _ = run_pass(blocks, dry_run=True, toc_page_map=anchors1)
    # Pass 3: real PDF render
    total_pgs, _, final_outlines, final_toc_links = run_pass(
        blocks,
        dry_run=False,
        toc_page_map=anchors2,
        total_pages_hint=total_pgs,
        writer_path=out_pdf,
    )
    inject_pdf_outlines_and_links(out_pdf, final_outlines, final_toc_links, float(w_px), float(h_px))
    return total_pgs, final_outlines


def _add_running_headers_and_footers_fitz(doc: Any, header_title: str, skip_first_page: bool = False) -> None:
    font_path = Path(r"C:\Windows\Fonts\msyh.ttc")
    total = len(doc)
    for idx in range(total):
        if skip_first_page and idx == 0 and total > 1:
            continue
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
            color=(0.45, 0.50, 0.57),
        )
        page.insert_text(
            fitz.Point(pw - 105.0, ph - 19.0),
            f"第 {idx + 1} / {total} 页",
            fontname=fname,
            fontsize=8.0,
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
        toc_entries.append([lvl, str(item["title"]), pg, float(y_pt)])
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
        doc.set_toc(toc_entries)
    doc.set_metadata({
        "title": header_title,
        "author": author,
        "subject": "StarNote 精选复习笔记（重点高亮 · 教练合一 · 原生书签大纲）",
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

    for tmp_f in (tmp_raw, tmp_html):
        try:
            if tmp_f.exists():
                tmp_f.unlink()
        except Exception:
            pass
    return total_pages, max_depth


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

    full_html = (
        web_mod.TEMPLATE_HTML
        .replace("<!--__BODY_CLASS__-->", ' class="pdf-export"')
        .replace("<!--__PAGE_TITLE__-->", esc(title))
        .replace("<!--__BRAND_TEXT__-->", esc(course_name))
        .replace("<!--__QUIZ_BTNS__-->", "")
        .replace("<!--__CORE_BANNER_TEXT__-->", "")
        .replace("<!--__TOC_NAV__-->", "")
        .replace("<!--__MAIN_CONTENT__-->", "\n".join(sections_html))
        .replace("__STORE_KEY_JS__", '"cs"')
        .replace("__CHK_KEY_JS__", '"cs_chk"')
    )
    return full_html, outline_spec


def _probe_image_ratio(workspace: Optional[Path], rel_file: str) -> float:
    if workspace is None or not rel_file:
        return 1.5
    fp = workspace / str(rel_file).replace("\\", "/")
    if not fp.exists():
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
            blocks.append({
                "type": "toc_row",
                "label": "全书核心汇总",
                "target_anchor": "global_summary",
                "indent": 0,
            })
        if has_appendix:
            app_title = str((appendix or {}).get("title") or "复习大纲考前速查专题")
            blocks.append({
                "type": "toc_row",
                "label": f"★ {app_title}",
                "target_anchor": "syllabus_appendix",
                "indent": 0,
            })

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
            blocks.append({
                "type": "card",
                "bg": "#FFFBEB",
                "accent": "#D97706",
                "lines": sc_lines,
            })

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
                # Group images by normalized `after` anchor for Qt fallback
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
                        rel_f = str(aimg.get("file", "") or "").replace("\\", "/").strip()
                        if not rel_f:
                            continue
                        cap = strip_rich_markup(aimg.get("caption", "非原图") or "").strip()
                        if aimg.get("legend") and len(str(aimg["legend"])) <= 45:
                            cap = f"{cap}（{strip_rich_markup(aimg['legend'])}）"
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
        blocks.append({
            "type": "h1",
            "text": "全书核心汇总",
            "anchor": "global_summary",
            "outline_title": "全书核心汇总",
            "page_break": True,
        })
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
        blocks.append({
            "type": "h1",
            "text": f"★ {app_title}",
            "anchor": "syllabus_appendix",
            "outline_title": f"★ {app_title}",
            "page_break": True,
        })
        if app.get("intro"):
            blocks.append({"type": "para", "text": str(app["intro"]), "color": "#334155"})
        if app.get("syllabus_outline"):
            blocks.append({
                "type": "h2",
                "text": "复习大纲正文与索引",
                "anchor": "app_syllabus",
                "outline_title": "★ 复习大纲正文与索引",
                "is_core": True,
            })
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
                    s_rows.append([
                        str(it.get("num", "") or ""),
                        strip_rich_markup(it.get("text", "") or ""),
                        tgts,
                    ])
                if s_rows:
                    blocks.append({"type": "table", "headers": ["序号", "大纲考点内容", "关联章节 / 知识点"], "rows": s_rows})
        if app.get("checklist"):
            blocks.append({
                "type": "h2",
                "text": "考前点名习题与实验打卡表",
                "anchor": "app_checklist",
                "outline_title": "★ 考前点名习题打卡表",
                "is_core": True,
            })
            c_rows = [
                [
                    "□",
                    x.get("chapter", ""),
                    x.get("item", x.get("label", "")),
                    x.get("points", x.get("desc", "")),
                    x.get("target_sec", ""),
                ]
                for x in app["checklist"]
                if isinstance(x, dict)
            ]
            blocks.append({"type": "table", "headers": ["打卡", "章节", "点名习题 / 实验 / 图表", "核心考点与答题关键", "小节"], "rows": c_rows})
        if app.get("comparisons"):
            blocks.append({
                "type": "h2",
                "text": "横向归纳比较详解",
                "anchor": "app_comparisons",
                "outline_title": "★ 横向归纳比较",
                "is_core": True,
            })
            for c_idx, comp in enumerate(app["comparisons"], 1):
                if not isinstance(comp, dict):
                    continue
                ctitle = str(comp.get("title") or f"横向对比 {c_idx}")
                blocks.append({
                    "type": "h3",
                    "text": ctitle,
                    "anchor": f"app_cmp_{c_idx}",
                    "outline_title": ctitle,
                    "is_core": True,
                })
                if comp.get("headers"):
                    blocks.append({"type": "table", "headers": comp["headers"], "rows": comp.get("rows", [])})
        if app.get("commands"):
            blocks.append({
                "type": "h2",
                "text": "核心命令 / 工具速查",
                "anchor": "app_commands",
                "outline_title": "★ 核心命令速查",
                "is_core": True,
            })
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
            blocks.append({
                "type": "h2",
                "text": "必知核心术语速记",
                "anchor": "app_terms",
                "outline_title": "★ 必知术语速记",
                "is_core": True,
            })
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


def verify_docx_file(docx_path: Path) -> List[str]:
    errs: List[str] = []
    if not docx_path.exists():
        return [f"{docx_path.name}: 文件不存在"]
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    ET.fromstring(zf.read(name))
                except Exception as exc:
                    errs.append(f"{docx_path.name} -> {name} XML解析错误: {exc}")

        if "word/_rels/document.xml.rels" in names and "word/document.xml" in names:
            rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            rel_targets = {
                el.attrib.get("Id"): el.attrib.get("Target")
                for el in rels_root
            }
            doc_bytes = zf.read("word/document.xml")
            doc_root = ET.fromstring(doc_bytes)
            r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
            wp_ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
            docpr_ids = set()
            for el in doc_root.iter():
                if el.tag == wp_ns:
                    did = el.attrib.get("id")
                    if did in docpr_ids:
                        errs.append(f"{docx_path.name}: 存在重复 wp:docPr id={did}")
                    docpr_ids.add(did)
                emb = el.attrib.get(r_ns)
                if emb:
                    tgt = rel_targets.get(emb)
                    if not tgt or f"word/{tgt}" not in names:
                        errs.append(f"{docx_path.name}: r:embed={emb} 指向缺失媒体 {tgt}")

            # Forbidden token check on extracted XML text
            plain_text = "".join(doc_root.itertext())
            for label, pat in FORBIDDEN_TEXT_PATTERNS:
                m = pat.search(plain_text)
                if m:
                    errs.append(f"{docx_path.name}: 正文命中禁用模式 [{label}]")
    return errs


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
                label_font: Any = None
                for fp_font in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
                    if os.path.exists(fp_font):
                        try:
                            label_font = ImageFont.truetype(fp_font, 14)
                            break
                        except Exception:
                            pass
                if label_font is None:
                    label_font = ImageFont.load_default()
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
        total_bm, max_depth, bm_list = _count_bookmarks_recursive(bm_model)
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
    sf = meta_dir / "build_state.json"
    state: Dict[str, Any] = {"updated_at": now_iso(), "prep": {}, "validation": {}, "compiled": {}}
    if sf.exists():
        try:
            state = json.loads(sf.read_text(encoding="utf-8"))
        except Exception:
            pass
    state.setdefault("compiled", {}).update(compiled_info)
    state["updated_at"] = now_iso()
    meta_dir.mkdir(parents=True, exist_ok=True)
    sf.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def _load_web_exporter():
    script_dir = str(Path(__file__).resolve().parent)
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    import web_exporter  # type: ignore
    return web_exporter


def _resolve_pdf_engine(requested: str, want_print_toc: bool) -> str:
    if want_print_toc and requested == "auto":
        # Legacy printed TOC with clickable /Link annotations is handled by Qt engine when available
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
        description="Compile validated chapter JSONs into PDF-first StarNote .pdf (2/3-level outlines), optional interactive Web HTML (--web), and on-demand .docx (--with-docx)."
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
            compiled_records[f"preview_{ch_tag}_docx"] = dp.relative_to(workspace).as_posix() if dp.is_relative_to(workspace) else str(dp)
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
                cs_pgs, cs_d = render_html_to_pdf_via_browser(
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
                split_paths.append(sp_pdf.relative_to(workspace).as_posix())
                print(f"[SPLIT] 已生成：{sp_pdf.relative_to(workspace).as_posix()}（{sp_pgs} 页）")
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
