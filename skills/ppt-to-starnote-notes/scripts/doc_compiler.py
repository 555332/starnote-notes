#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF-first course ppt v6.5 StarNote Portrait A4 .pdf (Chrome/Edge + PyMuPDF 2/3-level /Outlines),
offline interactive WebP HTML (--web), and optional Word .docx (--with-docx) compiler.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from PIL import Image, ImageDraw

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _core.docx_export import (  # noqa: E402,F401
    _format_exam_suffix,
    verify_docx_file,
    write_docx_notes,
    write_uncertainties_docx,
)
from _core.imaging import load_pil_font  # noqa: E402
from _core.notebooklm_export import (  # noqa: E402,F401
    export_notebooklm_markdown,
    verify_notebooklm_output,
)
from _core.pdf_outline import (  # noqa: E402,F401
    PAGE_H_PT,
    PAGE_W_PT,
    find_headless_browser,
    render_html_to_pdf_via_browser,
)
from _core.rich_text import (  # noqa: E402,F401
    _clean_chapter_title,
    format_chapter_heading,
    strip_rich_markup,
)
from _core.schema_spec import (  # noqa: E402,F401
    DEFAULT_SIX_DIM_INDEX,
    NON_CHAPTER_JSON_NAMES,
    compact_orig_caption,
    is_dir_or_cover_slide,
)
from _core.state_io import (  # noqa: E402,F401
    natural_sort_key,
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

setup_win32_utf8_stdio()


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
                print(f"[WARN] 无法读取配置文件 {cand}: {exc}", file=sys.stderr)

    course_name = course_name_arg or cfg.get("course_name") or (workspace.name if workspace.name not in (".", "") else "课程")
    cfg["course_name"] = course_name
    cfg["subtitle"] = cfg.get("subtitle") or "StarNote 精选配图 · 重点高亮 · 教练合一复习笔记"
    cfg["author"] = cfg.get("author") or "course ppt v6.5"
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
    return isinstance(ch_num, int) and not isinstance(ch_num, bool) and isinstance(data.get("sections"), list)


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
        if only_chapter is None or ch_num == only_chapter:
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
        base["knowledge_framework"] = "\n".join(dedup_list([str(s.get("knowledge_framework") or "").strip() for s in shards if str(s.get("knowledge_framework") or "").strip()]))
        base["ppt_range"] = "；".join(dedup_list([str(s.get("ppt_range") or "").strip() for s in shards if str(s.get("ppt_range") or "").strip()]))
        for k in (
            "learning_objectives", "key_points_and_pitfalls", "coverage_table", "image_table",
            "aux_table", "terms", "formulas", "comparisons", "uncertainties",
            "exercises", "mock_exercises", "exercise_refs",
        ):
            base[k] = dedup_list([item for s in shards for item in (s.get(k, []) or [])])

        merged_sections: List[Dict[str, Any]] = []
        sec_index: Dict[str, Dict[str, Any]] = {}
        seen_kp_ids: set[str] = set()
        for s in shards:
            for sec in s.get("sections", []) or []:
                for kp in sec.get("knowledge_points", []) or []:
                    kid = str(kp.get("kp_id", "") or "").strip()
                    if kid and kid in seen_kp_ids:
                        print(f"[WARN] 第 {ch_num} 章多分片合并时检测到重复 kp_id={kid!r}（已保留两者，请检查分片边界）", file=sys.stderr)
                    elif kid:
                        seen_kp_ids.add(kid)
                sid_key = str(sec.get("sec_id", "") or "").strip()
                if sid_key and sid_key in sec_index:
                    ex = sec_index[sid_key]
                    ex["knowledge_points"] = list(ex.get("knowledge_points") or []) + list(sec.get("knowledge_points") or [])
                    if str(sec.get("exam_level") or "").strip().lower() == "core":
                        ex["exam_level"] = "core"
                    elif not ex.get("exam_level") and sec.get("exam_level"):
                        ex["exam_level"] = sec["exam_level"]
                    if sec.get("named_exercises"):
                        ex["named_exercises"] = dedup_list(list(ex.get("named_exercises") or []) + list(sec["named_exercises"]))
                    if sec.get("exercises"):
                        ex["exercises"] = list(ex.get("exercises") or []) + list(sec["exercises"])
                    if sec.get("exercise_refs"):
                        ex["exercise_refs"] = dedup_list(list(ex.get("exercise_refs") or []) + list(sec["exercise_refs"]))
                    if sec.get("summary"):
                        cur_sum, new_sum = ex.get("summary"), sec["summary"]
                        if isinstance(cur_sum, list) or isinstance(new_sum, list):
                            cur_l = list(cur_sum) if isinstance(cur_sum, list) else ([cur_sum] if str(cur_sum or "").strip() else [])
                            new_l = list(new_sum) if isinstance(new_sum, list) else ([new_sum] if str(new_sum or "").strip() else [])
                            ex["summary"] = dedup_list([x for x in cur_l + new_l if str(x if x is not None else "").strip()])
                        else:
                            cs, ns = str(cur_sum or "").strip(), str(new_sum or "").strip()
                            if ns and ns not in cs:
                                ex["summary"] = f"{cs}\n{ns}".strip() if cs else ns
                else:
                    sec_copy = dict(sec)
                    sec_copy["knowledge_points"] = list(sec.get("knowledge_points") or [])
                    merged_sections.append(sec_copy)
                    if sid_key:
                        sec_index[sid_key] = sec_copy
        base["sections"] = merged_sections
        base["protocols"] = dedup_list([p for s in shards for p in (s.get("protocols") or s.get("mechanisms") or [])])

        merged_sc: Dict[str, Any] = {"core": [], "exam": [], "named": []}
        sc_title, has_sc = "", False
        for s in shards:
            sc = s.get("syllabus_card")
            if isinstance(sc, dict):
                has_sc = True
                sc_title = sc_title or str(sc.get("title") or "")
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
    terms, formulas, protocols, comparisons, uncertainties, pitfalls = [], [], [], [], [], []
    total_kps = total_orig = total_aux = total_exercises = 0
    kp_blobs: List[Tuple[str, str]] = []

    for ch in chapters:
        ch_label = format_chapter_heading(ch["chapter_num"], ch["chapter_title"])
        total_exercises += len(ch.get("mock_exercises", []) or []) + len(ch.get("exercises", []) or [])
        terms.extend({"chapter": ch_label, **t} for t in (ch.get("terms") or []))
        formulas.extend({"chapter": ch_label, **f} for f in (ch.get("formulas") or []))
        protocols.extend({"chapter": ch_label, **p} for p in (ch.get("protocols") or ch.get("mechanisms") or []))
        comparisons.extend({"chapter": ch_label, **c} for c in (ch.get("comparisons") or []))
        uncertainties.extend({"chapter": ch_label, **u} for u in (ch.get("uncertainties") or []))
        pitfalls.extend({"chapter": ch_label, "kp": "全章重点", "detail": str(pf)} for pf in (ch.get("key_points_and_pitfalls") or []))

        for sec in ch.get("sections", []) or []:
            total_exercises += len(sec.get("exercises", []) or [])
            for kp in sec.get("knowledge_points", []) or []:
                total_kps += 1
                total_orig += len(kp.get("original_images", []) or [])
                total_aux += len(kp.get("aux_figures", []) or [])
                total_exercises += len(kp.get("exercises", []) or [])
                for p in kp.get("pitfalls", []) or []:
                    pitfalls.append({"chapter": ch_label, "kp": f"{kp['kp_id']} {kp['kp_title']}", "detail": str(p)})
                blob = f"{kp.get('kp_title', '')} {kp.get('definition', '')} {kp.get('mechanism', '')} {' '.join(kp.get('formulas', []) or [])} {' '.join(kp.get('pitfalls', []) or [])}".lower()
                kp_blobs.append((f"第{ch['chapter_num']}章 {kp['kp_id']} {kp['kp_title']}", blob))

    six_dim = []
    for dim in cfg["six_dim_index"]:
        kws = [str(k).lower() for k in dim.get("keywords", [])]
        matched = [lbl for lbl, blob in kp_blobs if any(kw in blob for kw in kws)]
        six_dim.append({"label": dim["label"], "count": len(matched), "items": matched[:40]})

    return {
        "terms": terms, "formulas": formulas, "protocols": protocols,
        "comparisons": comparisons, "uncertainties": uncertainties, "pitfalls": pitfalls,
        "six_dim": six_dim,
        "stats": {"chapters": len(chapters), "kps": total_kps, "original_images": total_orig, "aux_figures": total_aux, "exercises": total_exercises},
    }


def build_cheatsheet_pdf_html(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    course_name: str,
    include_cover: bool = False,
) -> Tuple[str, List[Dict[str, Any]]]:
    web_mod = _load_web_exporter()
    esc, r_inline, r_tbl, anc = web_mod.esc, web_mod.render_rich_inline, web_mod.render_table_html, web_mod.anchor_div
    title = f"{course_name}考前速查小册子"
    outline_spec: List[Dict[str, Any]] = []
    sections_html: List[str] = []

    def _cls() -> str:
        return "chapter-block is-first-block" if not sections_html else "chapter-block"

    if include_cover:
        outline_spec.append({"level": 1, "title": "封面", "token": "cs-cover", "match": title})
        sections_html.append(
            f'<section class="cover-hero chapter-block">{anc("cs-cover")}<h1 class="cover-title">{esc(title)}</h1>'
            f'<div class="cover-sub">高频公式 · 易错陷阱 · 核心对比 · 术语速览（第 {chapters[0]["chapter_num"]}–{chapters[-1]["chapter_num"]} 章）</div></section>'
        )
    if summaries["formulas"]:
        outline_spec.append({"level": 1, "title": "一、核心公式与计算速查", "token": "cs-formulas", "match": "核心公式与计算速查"})
        f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
        sections_html.append(f'<section class="{_cls()}">{anc("cs-formulas")}<h1 class="ch-title">一、核心公式与计算速查</h1>{r_tbl(["章节", "公式名", "表达式", "参数与条件"], f_rows)}</section>')
    if summaries["pitfalls"]:
        outline_spec.append({"level": 1, "title": "二、高频易错点与陷阱清单", "token": "cs-pitfalls", "match": "高频易错点与陷阱清单"})
        sections_html.append(f'<section class="{_cls()}">{anc("cs-pitfalls")}<h1 class="ch-title">二、高频易错点与陷阱清单</h1>{r_tbl(["章节", "知识点", "避坑要点"], [[x["chapter"], x["kp"], x["detail"]] for x in summaries["pitfalls"]])}</section>')
    if summaries["comparisons"] or summaries["protocols"]:
        outline_spec.append({"level": 1, "title": "三、核心对比与机制辨析", "token": "cs-comparisons", "match": "核心对比与机制辨析"})
        c_parts = [f'<section class="{_cls()}">{anc("cs-comparisons")}<h1 class="ch-title">三、核心对比与机制辨析</h1>']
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
        sections_html.append(f'<section class="{_cls()}">{anc("cs-terms")}<h1 class="ch-title">四、核心术语速记表</h1>{r_tbl(["章节", "术语", "缩写", "精确释义"], t_rows)}</section>')

    full_html = substitute_template(
        web_mod.TEMPLATE_HTML,
        {
            "<!--__BODY_CLASS__-->": ' class="pdf-export"',
            "<!--__PAGE_TITLE__-->": esc(title),
            "<!--__BRAND_TEXT__-->": esc(course_name),
            "<!--__QUIZ_BTNS__-->": "",
            "<!--__CORE_BANNER_TEXT__-->": "",
            "<!--__TOC_NAV__-->": "",
            "<!--__CHAPTER_OPTS__-->": "",
            "<!--__MAIN_CONTENT__-->": "\n".join(sections_html),
            "__STORE_KEY_JS__": '"cs"',
            "__CHK_KEY_JS__": '"cs_chk"',
        },
    )
    return full_html, outline_spec


def verify_pdf_file(
    pdf_path: Path,
    expect_toc_links: bool = False,
    min_outline_depth: int = 1,
    render_sheet_to: Optional[Path] = None,
) -> List[str]:
    errs: List[str] = []
    if not pdf_path.exists():
        return [f"{pdf_path.name}: 文件不存在"]

    if fitz is not None:
        try:
            doc = fitz.open(str(pdf_path))
            pg_count = len(doc)
            if pg_count <= 0:
                doc.close()
                return [f"{pdf_path.name}: 页数为 0"]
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
                cell_w, cell_h, cols = 540, 760, 2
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
                canvas.save(render_sheet_to, format="PNG", compress_level=1)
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

    if expect_toc_links and b"/Subtype /Link" not in pdf_path.read_bytes():
        errs.append(f"{pdf_path.name}: 未检测到目录页可点击内部跳转 (/Subtype /Link)")
    return errs


def update_compiled_state(meta_dir: Path, compiled_info: Dict[str, Any]) -> None:
    update_build_state_section(meta_dir, "compiled", compiled_info)


def _load_web_exporter():
    if _SCRIPT_DIR not in sys.path:
        sys.path.insert(0, _SCRIPT_DIR)
    import web_exporter  # type: ignore

    return web_exporter


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile validated chapter JSONs into StarNote Portrait A4 PDF, interactive offline quiz HTML (--web), and optional Word (--with-docx).")
    parser.add_argument("--workspace", default=".")
    parser.add_argument("--meta-dir", default="")
    parser.add_argument("--data-dir", default="")
    parser.add_argument("--course-name", default="")
    parser.add_argument("--out-prefix", default="")
    parser.add_argument("--config", default="")
    parser.add_argument("--engine", choices=("auto", "html", "qt"), default="auto")
    parser.add_argument("--outline-depth", choices=("auto", "2", "3"), default="auto")
    parser.add_argument("--only-chapter", type=int, default=None)
    parser.add_argument("--cheatsheet", action="store_true")
    parser.add_argument("--split-chapters", action="store_true")
    parser.add_argument("--notebooklm", action="store_true")
    parser.add_argument("--notebooklm-dir", default="")
    parser.add_argument("--web", action="store_true")
    parser.add_argument("--single-file", action="store_true")
    parser.add_argument("--external-assets", action="store_true")
    parser.add_argument("--with-docx", action="store_true")
    parser.add_argument("--no-docx", action="store_true")
    parser.add_argument("--with-cover", action="store_true")
    parser.add_argument("--with-print-toc", action="store_true")
    parser.add_argument("--with-audit-tables", action="store_true")
    parser.add_argument("--with-global-summary", action="store_true")
    parser.add_argument("--pdf-img-max-w", type=int, default=0)
    parser.add_argument("--pdf-img-quality", type=int, default=0)
    parser.add_argument("--no-pdf", action="store_true")
    parser.add_argument("--verify", action="store_true")
    args = parser.parse_args()

    if not args.no_pdf:
        if args.engine == "qt":
            raise RuntimeError("course ppt v6.5 已全面采用 Chrome/Edge + PyMuPDF HTML PDF 引擎（原生 MathML + 内联 SVG + 0ms @page 页眉页脚），请使用 --engine auto 或 --engine html。")
        if fitz is None or find_headless_browser() is None:
            raise RuntimeError("缺少 PDF 渲染依赖：请确保已安装 PyMuPDF 与本机 Chrome/Edge，或传 --no-pdf --web 仅生成网页版。")

    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta_dir / "chapters")
    cfg = load_course_config(workspace, meta_dir, args.config, args.course_name, args.out_prefix)

    want_docx = bool(args.with_docx) and not bool(args.no_docx)
    want_cover, want_audit = bool(args.with_cover), bool(args.with_audit_tables)
    want_global_summary, want_single_file = bool(args.with_global_summary), not bool(args.external_assets)

    chapters = load_and_merge_chapters(data_dir, only_chapter=args.only_chapter)
    summaries = collect_global_summaries(chapters, cfg)
    appendix_cfg = cfg.get("appendix") or {}
    compiled_records: Dict[str, Any] = {}
    verify_docx: List[Path] = []
    verify_pdf: List[Tuple[Path, bool, int, Optional[Path]]] = []
    verify_web: List[Tuple[Path, List[str]]] = []
    verify_nb: List[Path] = []
    web_mod = _load_web_exporter()

    def _compile_pdf(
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
        sub_cfg = dict(cfg, subtitle=doc_subtitle)
        built = web_mod.build_html_document(
            chapters=sub_chapters, summaries=sub_summaries, cfg=sub_cfg, workspace=workspace,
            out_prefix=doc_title, res_dir=meta_dir / "pdf_imgs", res_folder_name="pdf_imgs",
            for_pdf=True, single_file=False, outline_depth=args.outline_depth,
            include_cover=want_cover, include_globals=include_globals, include_appendix=include_appendix,
            pdf_img_max_w=(args.pdf_img_max_w or None), pdf_img_quality=(args.pdf_img_quality or None),
        )
        pgs, max_d = render_html_to_pdf_via_browser(
            out_pdf=target_pdf, html_str=built["html"], outline_spec=built["outline_spec"],
            header_title=doc_title, meta_dir=meta_dir, author=cfg["author"],
            has_cover=want_cover, out_token_pages=out_token_pages,
        )
        verify_pdf.append((target_pdf, False, 2 if args.outline_depth == "2" else min(3, max(2, max_d)), sheet_out))
        return pgs, max_d

    if args.only_chapter is not None:
        ch = chapters[0]
        ch_tag = f"ch{ch['chapter_num']:02d}"
        preview_title = f"{cfg['course_name']} {format_chapter_heading(ch['chapter_num'], ch['chapter_title'])}（单章预览）"
        if want_docx:
            dp = meta_dir / f"preview_{ch_tag}.docx"
            write_docx_notes(dp, chapters, summaries, workspace, preview_title, ch.get("ppt_range", ""), include_audit_tables=want_audit)
            verify_docx.append(dp)
            compiled_records[f"preview_{ch_tag}_docx"] = rel_to_workspace(dp, workspace)
        if not args.no_pdf:
            pp = meta_dir / f"preview_{ch_tag}.pdf"
            pgs, max_d = _compile_pdf(pp, chapters, summaries, preview_title, ch.get("ppt_range", ""), False, False, meta_dir / f"verify_{ch_tag}_sheet.png")
            compiled_records[f"preview_{ch_tag}_pdf"] = str(pp)
            print(f"[PREVIEW] 第 {ch['chapter_num']} 章预览完成：{pgs} 页, {pp.stat().st_size / 1048576:.2f} MB, 原生 {max_d} 级大纲 -> {pp}")
        if args.web:
            wr = web_mod.export_web_reader(chapters=chapters, summaries=summaries, cfg=cfg, workspace=workspace, out_prefix=f"preview_{ch_tag}", out_dir=meta_dir, single_file=want_single_file, outline_depth=args.outline_depth)
            verify_web.append((wr["html_path"], wr.get("missing_images", [])))
            compiled_records[f"preview_{ch_tag}_web"] = str(wr["html_path"])
        if args.notebooklm:
            nb_dir = Path(args.notebooklm_dir).resolve() if args.notebooklm_dir else (meta_dir / f"preview_{ch_tag}_notebooklm")
            nbr = export_notebooklm_markdown(chapters=chapters, cfg=cfg, out_dir=nb_dir, include_index=False, include_appendix=False)
            verify_nb.extend(nbr["files"])
            compiled_records[f"preview_{ch_tag}_notebooklm"] = str(nb_dir)
            print(f"[NOTEBOOKLM] 单章预览导出完成：{len(nbr['files'])} 份 .md -> {nb_dir}")
    else:
        if want_docx:
            main_docx, unc_docx = workspace / f"{cfg['out_prefix']}.docx", workspace / "待确认与遗漏清单.docx"
            write_docx_notes(main_docx, chapters, summaries, workspace, cfg["out_prefix"], cfg["subtitle"], include_audit_tables=want_audit, appendix=appendix_cfg)
            write_uncertainties_docx(unc_docx, summaries["uncertainties"], cfg["course_name"])
            verify_docx.extend([main_docx, unc_docx])
            compiled_records.update({"docx": main_docx.name, "uncertainties": unc_docx.name})
        main_pdf_page_map: Dict[str, int] = {}
        if not args.no_pdf:
            main_pdf = workspace / f"{cfg['out_prefix']}.pdf"
            pgs, max_d = _compile_pdf(main_pdf, chapters, summaries, cfg["out_prefix"], cfg["subtitle"], want_global_summary, True, meta_dir / "verify_pdf_sheet.png", main_pdf_page_map)
            compiled_records["pdf"] = main_pdf.name
            print(f"[PDF] 已生成：{main_pdf.name}（{pgs} 页，{main_pdf.stat().st_size / 1048576:.2f} MB，原生 {max_d} 级大纲书签）")
        if args.cheatsheet and not args.no_pdf:
            cs_pdf = workspace / f"{cfg['course_name']}考前速查小册子.pdf"
            cs_html, cs_spec = build_cheatsheet_pdf_html(chapters, summaries, cfg["course_name"], include_cover=want_cover)
            cs_pgs, _ = render_html_to_pdf_via_browser(cs_pdf, cs_html, cs_spec, f"{cfg['course_name']}考前速查小册子", meta_dir, author=cfg["author"], has_cover=want_cover)
            verify_pdf.append((cs_pdf, False, 1, None))
            compiled_records["cheatsheet"] = cs_pdf.name
            print(f"[CHEATSHEET] 已生成：{cs_pdf.name}（{cs_pgs} 页）")
        if args.split_chapters and not args.no_pdf:
            split_dir, split_paths = workspace / "chapters", []
            for ch in chapters:
                ch_sum = collect_global_summaries([ch], cfg)
                sp_pdf = split_dir / f"第{ch['chapter_num']:02d}章_{safe_filename(_clean_chapter_title(ch['chapter_title']))}.pdf"
                sp_pgs, _ = _compile_pdf(sp_pdf, [ch], ch_sum, f"{cfg['course_name']} {format_chapter_heading(ch['chapter_num'], ch['chapter_title'])}", ch.get("ppt_range", ""), False, False, None)
                split_paths.append(rel_to_workspace(sp_pdf, workspace))
                print(f"[SPLIT] 已生成：{split_paths[-1]}（{sp_pgs} 页）")
            compiled_records["split_chapters"] = split_paths
        if args.web:
            wr = web_mod.export_web_reader(chapters=chapters, summaries=summaries, cfg=cfg, workspace=workspace, out_prefix=cfg["out_prefix"], single_file=want_single_file, outline_depth=args.outline_depth, include_globals=want_global_summary, page_map=main_pdf_page_map or None)
            verify_web.append((wr["html_path"], wr.get("missing_images", [])))
            compiled_records["web_html"] = wr["html_path"].name
            if not want_single_file:
                compiled_records["web_res_dir"] = wr["res_dir"].name
        if args.notebooklm:
            nb_dir = Path(args.notebooklm_dir).resolve() if args.notebooklm_dir else (workspace / f"{cfg['out_prefix']}_NotebookLM")
            nbr = export_notebooklm_markdown(chapters=chapters, cfg=cfg, out_dir=nb_dir, include_index=True, include_appendix=True)
            verify_nb.extend(nbr["files"])
            compiled_records["notebooklm_dir"] = rel_to_workspace(nb_dir, workspace)
            print(f"[NOTEBOOKLM] 已生成：{rel_to_workspace(nb_dir, workspace)}（{len(nbr['files'])} 份 .md，{nbr['kps']} 知识点，{nbr['orig_exercises']} 原题 / {nbr['mock_exercises']} 模拟）")

    update_compiled_state(meta_dir, compiled_records)

    if args.verify:
        all_errs: List[str] = []
        for dp in verify_docx:
            all_errs.extend(verify_docx_file(dp))
        for pp, has_toc, min_depth, sheet_p in verify_pdf:
            all_errs.extend(verify_pdf_file(pp, expect_toc_links=has_toc, min_outline_depth=min_depth, render_sheet_to=sheet_p))
        for wp, miss_imgs in verify_web:
            if miss_imgs:
                all_errs.append(f"{wp.name}: 存在 {len(miss_imgs)} 张源文件缺失的图片 -> {miss_imgs[:5]}")
            all_errs.extend(web_mod.verify_web_output(wp))
        if verify_nb:
            all_errs.extend(verify_notebooklm_output(verify_nb))
        if all_errs:
            print(f"[VERIFY FAIL] 发现 {len(all_errs)} 项问题：")
            for idx, err in enumerate(all_errs, 1):
                print(f"  {idx:02d}. {err}")
            return 1
        nb_part = f"，NotebookLM={len(verify_nb)} 份" if verify_nb else ""
        print(f"[VERIFY PASS] 全部校验通过！PDF={len(verify_pdf)} 份，DOCX={len(verify_docx)} 份，WEB={len(verify_web)} 份{nb_part}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
