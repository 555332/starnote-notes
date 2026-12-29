#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Schema, image integrity, slide traceability, interleaved code-layout lint,
exercise quality, and controlled-inline-emphasis validator for course ppt v6.5.
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from PIL import Image

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _core.rich_text import _RE_CHAPTER_PREFIX_WARN, collect_emphasis_stats  # noqa: E402,F401
from _core.schema_spec import (  # noqa: E402,F401
    BOILERPLATE_WARNING_PATTERNS,
    CODE_FORBIDDEN_PATTERNS,
    EXERCISE_ORIGIN_TAG_RE,
    FORBIDDEN_PATTERNS,
    KP_BODY_FIELDS,
    MARKDOWN_FORBIDDEN_PATTERNS,
    NON_CHAPTER_JSON_NAMES,
    OPTIONAL_LIST_TOP_KEYS,
    REQUIRED_TOP_KEYS,
    VALID_CALLOUT_STYLES,
    VALID_EXAM_LEVELS,
)
from _core.state_io import (  # noqa: E402,F401
    natural_sort_key,
    now_iso,
    safe_workspace_relpath,
    setup_win32_utf8_stdio,
    update_build_state_section,
)
from _core.svg_diagrams import lint_diagram_spec, render_svg_diagram, validate_diagram_spec  # noqa: E402,F401

setup_win32_utf8_stdio()
_RE_MONO_CODE_SPLIT = re.compile(r"(?m)^[ \t]*(?:<!--\s*={3,}|(?://|#)\s*={3,})")


def scan_strings(
    obj: Any,
    path: str,
    errors: List[str],
    warnings: List[str],
    in_code: bool = False,
    in_ref_or_note: bool = False,
) -> None:
    if isinstance(obj, str):
        pats = CODE_FORBIDDEN_PATTERNS if in_code else (MARKDOWN_FORBIDDEN_PATTERNS if in_ref_or_note else FORBIDDEN_PATTERNS)
        for label, pat in pats:
            if m := pat.search(obj):
                snip = obj[max(0, m.start() - 12) : min(len(obj), m.end() + 18)].replace("\n", " ")
                errors.append(f"{path}: 命中禁用模式 [{label}] -> ...{snip}...")
        if not in_code:
            for label, pat in BOILERPLATE_WARNING_PATTERNS:
                if m := pat.search(obj):
                    snip = obj[max(0, m.start() - 8) : min(len(obj), m.end() + 18)].replace("\n", " ")
                    warnings.append(f"{path}: 建议去除套话 [{label}] -> ...{snip}...")
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            scan_strings(item, f"{path}[{idx}]", errors, warnings, in_code=in_code, in_ref_or_note=in_ref_or_note)
    elif isinstance(obj, dict):
        is_ref = obj.get("ref_only") is True
        for k, v in obj.items():
            scan_strings(
                v, f"{path}.{k}", errors, warnings,
                in_code=in_code or (k == "code" and isinstance(v, str)),
                in_ref_or_note=in_ref_or_note or is_ref or k in ("uncertainties", "exercise_refs"),
            )


def verify_image_file(workspace: Path, rel_path: str, ctx: str, errors: List[str]) -> None:
    if not rel_path or not isinstance(rel_path, str):
        errors.append(f"{ctx}: 图片路径为空")
        return
    p, path_err = safe_workspace_relpath(workspace, rel_path)
    if path_err or p is None:
        errors.append(f"{ctx}: 非法图片路径 ({path_err})")
    elif not p.is_file():
        errors.append(f"{ctx}: 图片文件不存在 -> {rel_path}")
    elif p.stat().st_size <= 500:
        errors.append(f"{ctx}: 图片文件过小 (<=500B) -> {rel_path}")
    else:
        try:
            with Image.open(p) as im:
                im.verify()
        except Exception as exc:
            errors.append(f"{ctx}: 图片损坏 ({exc}) -> {rel_path}")


def _validate_exam_meta(node: Dict[str, Any], ctx: str, errors: List[str]) -> None:
    if (lvl := node.get("exam_level")) is not None and (not isinstance(lvl, str) or lvl not in VALID_EXAM_LEVELS):
        errors.append(f"{ctx}.exam_level 必须为 '' / 'core' / 'exam'，当前值: {lvl!r}")
    if (nex := node.get("named_exercises")) is not None and (not isinstance(nex, list) or any(not isinstance(x, str) for x in nex)):
        errors.append(f"{ctx}.named_exercises 必须为 list[str]")


def _collect_slides(val: Any, ctx: str, errors: List[str], out_slides: Set[int]) -> None:
    if val is None:
        return
    if not isinstance(val, list):
        errors.append(f"{ctx}.source_slides 必须为 list[int]")
        return
    for x in val:
        if isinstance(x, int) and not isinstance(x, bool) and x > 0:
            out_slides.add(x)
        else:
            errors.append(f"{ctx}.source_slides 包含非法页码: {x!r}")


def _validate_exercise_refs(refs: Any, ctx: str, errors: List[str]) -> None:
    if refs is None:
        return
    if not isinstance(refs, list):
        errors.append(f"{ctx}: 必须为 list")
        return
    for idx, item in enumerate(refs):
        rctx = f"{ctx}[{idx}]"
        if isinstance(item, str):
            if not item.strip():
                errors.append(f"{rctx}: 字符串不能为空")
        elif isinstance(item, dict):
            if not isinstance(item.get("title"), str) or not item["title"].strip():
                errors.append(f"{rctx}: 缺少非空字段 'title'")
            for k in ("source", "syllabus_note", "note"):
                if item.get(k) is not None and not isinstance(item[k], str):
                    errors.append(f"{rctx}.{k} 必须为 str")
        else:
            errors.append(f"{rctx}: 必须为非空 str 或包含 'title' 的 dict")


def _validate_svg_or_img(fig: Dict[str, Any], ctx: str, workspace: Path, errors: List[str], warnings: List[str], used_orig: Set[str], used_aux: Set[str], require_non_orig_tag: bool) -> None:
    has_svg = fig.get("svg_spec") is not None
    raw_f = fig.get("file")
    rel = raw_f.replace("\\", "/").strip() if isinstance(raw_f, str) else ""
    if has_svg:
        svg_errs = validate_diagram_spec(fig["svg_spec"])
        errors.extend(f"{ctx}: {se}" for se in svg_errs)
        if not svg_errs:
            try:
                render_svg_diagram(fig["svg_spec"])
            except Exception as exc:
                errors.append(f"{ctx}: svg_spec 渲染失败 ({exc})")
        warnings.extend(f"{ctx}: {sw}" for sw in lint_diagram_spec(fig["svg_spec"]))
        if "非原图" not in str(fig.get("caption", "")):
            errors.append(f"{ctx}: 使用 svg_spec 时 caption 必须包含 '非原图'")
        if rel:
            verify_image_file(workspace, rel, ctx, errors)
        used_aux.add(rel or f"inline_svg:{ctx}")
    else:
        verify_image_file(workspace, rel, ctx, errors)
        if rel:
            (used_aux if (require_non_orig_tag or bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", ""))) else used_orig).add(rel)
        if require_non_orig_tag and "非原图" not in str(fig.get("caption", "")):
            errors.append(f"{ctx}: caption 必须包含 '非原图' -> {fig.get('caption', '')}")


def _validate_code_field(val: Any, ctx: str, errors: List[str]) -> None:
    if val is None:
        return
    if isinstance(val, str):
        return
    if isinstance(val, dict):
        if "code" in val and val["code"] is not None and not isinstance(val["code"], str):
            errors.append(f"{ctx}.code 必须为 str")
        return
    if isinstance(val, list):
        for idx, item in enumerate(val):
            if not isinstance(item, (str, dict)):
                errors.append(f"{ctx}[{idx}] 必须为 str 或 dict")
            elif isinstance(item, dict) and item.get("code") is not None and not isinstance(item["code"], str):
                errors.append(f"{ctx}[{idx}].code 必须为 str")
        return
    errors.append(f"{ctx} 必须为 str、dict 或 list[str|dict]")


def _validate_exercise_list(
    ex_list: Any, ctx: str, workspace: Path, errors: List[str], warnings: List[str],
    used_originals: Set[str], used_aux: Set[str], covered_slides: Set[int], related_kp_refs: List[Tuple[str, str]],
) -> int:
    if ex_list is None:
        return 0
    if not isinstance(ex_list, list):
        errors.append(f"{ctx}: 必须为 list")
        return 0
    count = 0
    for idx, ex in enumerate(ex_list):
        ectx = f"{ctx}[{idx}]"
        if not isinstance(ex, dict):
            errors.append(f"{ectx}: 必须为 dict")
            continue
        count += 1
        _validate_exam_meta(ex, ectx, errors)
        if ex.get("ref_only") is True:
            if not str(ex.get("title", "") or ex.get("number", "")).strip():
                errors.append(f"{ectx}: ref_only=true 时缺少非空 'title' 或 'number'")
        else:
            if not str(ex.get("stem", "") or ex.get("question", "")).strip():
                errors.append(f"{ectx}: 缺少非空题干字段 'stem'")
            if not str(ex.get("answer", "")).strip():
                errors.append(f"{ectx}: 缺少非空答案字段 'answer'")
            if not any(str(ex.get(k, "") or "").strip() for k in ("explanation", "ppt_explanation", "supplement_explanation")):
                errors.append(f"{ectx}: 缺少详细解析")
            if not EXERCISE_ORIGIN_TAG_RE.search(f"{ex.get('type') or ''} {ex.get('number') or ''}"):
                warnings.append(f"{ectx}: 建议标注题目身份标签（如 【原题·PPT】/【模拟题·加强理解】）")
        if (opts := ex.get("options")) is not None and (not isinstance(opts, list) or any(not isinstance(o, str) for o in opts)):
            errors.append(f"{ectx}.options 必须为 list[str]")
        for bk in ("ai_supplemented", "syllabus_named"):
            if ex.get(bk) is not None and not isinstance(ex[bk], bool):
                errors.append(f"{ectx}.{bk} 必须为 bool")
        if "source_slides" in ex:
            _collect_slides(ex.get("source_slides"), ectx, errors, covered_slides)
        if (rkp := ex.get("related_kp")) is not None:
            if isinstance(rkp, str):
                if rkp.strip():
                    related_kp_refs.append((ectx, rkp.strip()))
            elif isinstance(rkp, list) and all(isinstance(x, str) for x in rkp):
                related_kp_refs.extend((ectx, x.strip()) for x in rkp if x.strip())
            else:
                errors.append(f"{ectx}.related_kp 必须为 str 或 list[str]")
        if ex.get("teacher_hint") is not None and not isinstance(ex["teacher_hint"], str):
            errors.append(f"{ectx}.teacher_hint 必须为 str")
        for f_idx, fig in enumerate(ex.get("figures", []) or []):
            if not isinstance(fig, dict):
                errors.append(f"{ectx}.figures[{f_idx}]: 必须为 dict")
            else:
                _validate_svg_or_img(fig, f"{ectx}.figures[{f_idx}]", workspace, errors, warnings, used_originals, used_aux, False)
    return count


def validate_shard(
    data: Any, filename: str, workspace: Path, out_sec_ids: Optional[Set[str]] = None,
) -> Tuple[List[str], List[str], Set[str], Set[str], Set[str], Set[int], List[Tuple[str, str]], int]:
    errors: List[str] = []
    warnings: List[str] = []
    used_originals: Set[str] = set()
    used_aux: Set[str] = set()
    known_kp_ids: Set[str] = set()
    covered_slides: Set[int] = set()
    related_kp_refs: List[Tuple[str, str]] = []
    exercise_count = 0

    if not isinstance(data, dict):
        return [f"{filename}: 顶层 JSON 必须为 dict，当前类型: {type(data).__name__}"], warnings, used_originals, used_aux, known_kp_ids, covered_slides, related_kp_refs, 0

    for key in REQUIRED_TOP_KEYS:
        if key not in data:
            errors.append(f"{filename}: 缺少必填顶层字段 '{key}'")
    if "chapter_num" in data and (not isinstance(data["chapter_num"], int) or isinstance(data["chapter_num"], bool)):
        errors.append(f"{filename}: chapter_num 必须为 int")
    if isinstance(data.get("chapter_title"), str) and _RE_CHAPTER_PREFIX_WARN.match(data["chapter_title"]):
        warnings.append(f"{filename}: chapter_title 不应包含章节编号前缀: {data['chapter_title']!r}")
    if (ts := data.get("total_slides")) is not None and (not isinstance(ts, int) or isinstance(ts, bool) or ts < 0):
        errors.append(f"{filename}.total_slides 必须为非负整数")
    if (es := data.get("excluded_slides")) is not None:
        if isinstance(es, dict):
            for k in es:
                try:
                    covered_slides.add(int(k))
                except Exception:
                    errors.append(f"{filename}.excluded_slides 键必须为页码数字: {k!r}")
        elif isinstance(es, list):
            for x in es:
                if isinstance(x, int) and not isinstance(x, bool) and x > 0:
                    covered_slides.add(x)
                else:
                    errors.append(f"{filename}.excluded_slides 包含非法页码: {x!r}")
        else:
            errors.append(f"{filename}.excluded_slides 必须为 dict 或 list[int]")

    sections = data.get("sections", [])
    if not isinstance(sections, list) or not sections:
        errors.append(f"{filename}: sections 必须为非空列表")
    else:
        for s_idx, sec in enumerate(sections):
            s_ctx = f"{filename}.sections[{s_idx}]"
            if not isinstance(sec, dict):
                errors.append(f"{s_ctx}: 必须为 dict")
                continue
            for sk in ("sec_id", "sec_title"):
                if not isinstance(sec.get(sk), str) or not sec[sk].strip():
                    errors.append(f"{s_ctx}: 缺少非空字段 '{sk}'")
            if out_sec_ids is not None and isinstance(sec.get("sec_id"), str) and sec["sec_id"].strip():
                out_sec_ids.add(sec["sec_id"].strip())
            _collect_slides(sec.get("source_slides"), s_ctx, errors, covered_slides)
            _validate_exam_meta(sec, s_ctx, errors)
            kps = sec.get("knowledge_points")
            if not isinstance(kps, list) or not kps:
                errors.append(f"{s_ctx}: 缺少非空字段 'knowledge_points'")
                continue
            for k_idx, kp in enumerate(kps):
                k_ctx = f"{s_ctx}.knowledge_points[{k_idx}]"
                if not isinstance(kp, dict):
                    errors.append(f"{k_ctx}: 必须为 dict")
                    continue
                for kk in ("kp_id", "kp_title", "ppt_source"):
                    if not str(kp.get(kk, "")).strip():
                        errors.append(f"{k_ctx}: 缺少非空字段 '{kk}'")
                if kid := str(kp.get("kp_id", "")).strip():
                    if kid in known_kp_ids:
                        warnings.append(f"{k_ctx}: 重复的 kp_id={kid!r}")
                    known_kp_ids.add(kid)
                if not any(bool(kp.get(f)) for f in KP_BODY_FIELDS):
                    errors.append(f"{k_ctx}: 内容体不能为空")
                _validate_exam_meta(kp, k_ctx, errors)
                _collect_slides(kp.get("source_slides"), k_ctx, errors, covered_slides)

                if (dv := kp.get("definition")) is not None and not (isinstance(dv, str) or (isinstance(dv, list) and all(isinstance(x, str) for x in dv))):
                    errors.append(f"{k_ctx}.definition 必须为 str 或 list[str]")
                if (mv := kp.get("mechanism")) is not None:
                    if isinstance(mv, list):
                        for mi, mitem in enumerate(mv):
                            if not isinstance(mitem, (str, dict)):
                                errors.append(f"{k_ctx}.mechanism[{mi}] 必须为 str 或 dict")
                            elif isinstance(mitem, dict) and "code" in mitem:
                                _validate_code_field(mitem.get("code"), f"{k_ctx}.mechanism[{mi}].code", errors)
                    elif not isinstance(mv, str):
                        errors.append(f"{k_ctx}.mechanism 必须为 str 或 list[str|dict]")
                if (sv := kp.get("steps")) is not None:
                    if not isinstance(sv, list):
                        errors.append(f"{k_ctx}.steps 必须为 list")
                    else:
                        for si, st in enumerate(sv):
                            if not isinstance(st, (str, dict)):
                                errors.append(f"{k_ctx}.steps[{si}] 必须为 str 或 dict")
                            elif isinstance(st, dict) and "code" in st:
                                _validate_code_field(st.get("code"), f"{k_ctx}.steps[{si}].code", errors)
                _validate_code_field(kp.get("code"), f"{k_ctx}.code", errors)

                # Anti-code-dumping lint: warn when multi-file monolithic code sits detached at end of KP
                raw_code = kp.get("code")
                if isinstance(raw_code, dict) and not raw_code.get("after") and isinstance(raw_code.get("code"), str):
                    c_txt = raw_code["code"]
                    if len(_RE_MONO_CODE_SPLIT.findall(c_txt)) >= 2:
                        warnings.append(f"{k_ctx}.code 包含多段 ==== 拼接代码；建议改为 code 列表并配合 after='mechanism:0' 或直接写入 mechanism[i].code / steps[i].code 实现知识点与代码紧邻衔接")

                if (blks := kp.get("blocks")) is not None and (not isinstance(blks, list) or any(not isinstance(b, dict) for b in blks)):
                    errors.append(f"{k_ctx}.blocks 必须为 list[dict]")
                if (cos := kp.get("callouts")) is not None:
                    if not isinstance(cos, list):
                        errors.append(f"{k_ctx}.callouts 必须为 list")
                    else:
                        for ci, co in enumerate(cos):
                            if not isinstance(co, dict):
                                errors.append(f"{k_ctx}.callouts[{ci}]: 必须为 dict")
                                continue
                            if co.get("style") not in (None, "") and co.get("style") not in VALID_CALLOUT_STYLES:
                                errors.append(f"{k_ctx}.callouts[{ci}].style 必须为 {VALID_CALLOUT_STYLES} 之一")
                            cc = co.get("content")
                            if not ((isinstance(cc, str) and cc.strip()) or (isinstance(cc, list) and all(isinstance(x, str) for x in cc) and any(x.strip() for x in cc))):
                                errors.append(f"{k_ctx}.callouts[{ci}].content 必须为非空 str 或 list[str]")

                for ii, img in enumerate(kp.get("original_images", []) or []):
                    if not isinstance(img, dict):
                        errors.append(f"{k_ctx}.original_images[{ii}]: 必须为 dict")
                    else:
                        raw_f = img.get("file")
                        rel = raw_f.replace("\\", "/").strip() if isinstance(raw_f, str) else ""
                        verify_image_file(workspace, rel, f"{k_ctx}.original_images[{ii}]", errors)
                        if rel:
                            used_originals.add(rel)
                for ai, aux in enumerate(kp.get("aux_figures", []) or []):
                    if not isinstance(aux, dict):
                        errors.append(f"{k_ctx}.aux_figures[{ai}]: 必须为 dict")
                    else:
                        _validate_svg_or_img(aux, f"{k_ctx}.aux_figures[{ai}]", workspace, errors, warnings, used_originals, used_aux, True)

                exercise_count += _validate_exercise_list(kp.get("exercises"), f"{k_ctx}.exercises", workspace, errors, warnings, used_originals, used_aux, covered_slides, related_kp_refs)
                _validate_exercise_refs(kp.get("exercise_refs"), f"{k_ctx}.exercise_refs", errors)

            exercise_count += _validate_exercise_list(sec.get("exercises"), f"{s_ctx}.exercises", workspace, errors, warnings, used_originals, used_aux, covered_slides, related_kp_refs)
            _validate_exercise_refs(sec.get("exercise_refs"), f"{s_ctx}.exercise_refs", errors)

    _validate_exercise_refs(data.get("exercise_refs"), f"{filename}.exercise_refs", errors)
    exercise_count += _validate_exercise_list(data.get("mock_exercises"), f"{filename}.mock_exercises", workspace, errors, warnings, used_originals, used_aux, covered_slides, related_kp_refs)
    exercise_count += _validate_exercise_list(data.get("exercises"), f"{filename}.exercises", workspace, errors, warnings, used_originals, used_aux, covered_slides, related_kp_refs)

    for tbl_key in ("terms", "formulas", "comparisons", "uncertainties") + OPTIONAL_LIST_TOP_KEYS:
        if data.get(tbl_key) is not None and not isinstance(data[tbl_key], list):
            errors.append(f"{filename}.{tbl_key}: 必须为 list")

    scan_strings(data, filename, errors, warnings)
    return errors, warnings, used_originals, used_aux, known_kp_ids, covered_slides, related_kp_refs, exercise_count


def validate_course_config(cfg_path: Path, all_kp_ids: Set[str], all_sec_ids: Set[str], errors: List[str], warnings: List[str]) -> None:
    if not cfg_path.exists():
        errors.append(f"course_config: 配置文件不存在 -> {cfg_path}")
        return
    try:
        cfg_data = json.loads(cfg_path.read_text(encoding="utf-8"))
    except Exception as exc:
        errors.append(f"{cfg_path.name}: JSON 解析失败 -> {exc}")
        return
    if not isinstance(cfg_data, dict):
        errors.append(f"{cfg_path.name}: 顶层必须为 dict")
        return
    app = cfg_data.get("appendix")
    if isinstance(app, dict):
        valid_refs = all_kp_ids | all_sec_ids
        for g_idx, grp in enumerate(app.get("syllabus_outline") or []):
            if not isinstance(grp, dict):
                errors.append(f"{cfg_path.name}.appendix.syllabus_outline[{g_idx}]: 必须为 dict")
                continue
            for i_idx, it in enumerate(grp.get("items") or []):
                if not isinstance(it, dict):
                    continue
                for t_idx, tgt in enumerate(it.get("targets") or []):
                    if not isinstance(tgt, dict):
                        continue
                    ref = str(tgt.get("ref") or "").strip()
                    if not ref:
                        errors.append(f"{cfg_path.name}.appendix.syllabus_outline[{g_idx}].items[{i_idx}].targets[{t_idx}]: 缺少 'ref'")
                    elif valid_refs and ref not in valid_refs:
                        errors.append(f"{cfg_path.name}.appendix.syllabus_outline: 目标 ref='{ref}' 未匹配任何章节 sec_id 或 kp_id")
    scan_strings(cfg_data, cfg_path.name, errors, warnings)


def update_build_state(meta_dir: Path, per_ch_status: Dict[int, Dict[str, Any]]) -> None:
    update_build_state_section(meta_dir, "validation", {str(k): v for k, v in per_ch_status.items()})


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate chapter JSON shards against course ppt v6.5 schema.")
    parser.add_argument("files", nargs="*")
    parser.add_argument("--workspace", default=".")
    parser.add_argument("--meta-dir", default="")
    parser.add_argument("--data-dir", default="")
    parser.add_argument("--config", default="")
    parser.add_argument("--all", action="store_true")
    parser.add_argument("--image-mode", choices=("curated", "all"), default="curated")
    parser.add_argument("--skip-manifest", action="store_true")
    parser.add_argument("--no-state", action="store_true")
    args = parser.parse_args()

    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta_dir / "chapters")

    targets: List[Path] = []
    if args.all or not args.files:
        if data_dir.exists():
            targets = sorted((p for p in data_dir.glob("*.json") if p.name.lower() not in NON_CHAPTER_JSON_NAMES), key=lambda p: natural_sort_key(p.name))
    else:
        for f in args.files:
            p = Path(f)
            targets.append((p if p.is_absolute() else (workspace / f if (workspace / f).exists() else data_dir / f)).resolve())

    cfg_to_validate: Optional[Path] = None
    if args.config:
        cp = Path(args.config)
        cfg_to_validate = (cp if cp.is_absolute() else workspace / cp).resolve()
    elif args.all:
        cfg_to_validate = next((c for c in (workspace / "course_config.json", meta_dir / "course_config.json") if c.exists()), None)

    if not targets and cfg_to_validate is None:
        print(f"[ERROR] 未找到任何待校验的章节 JSON 文件（搜索目录：{data_dir}）。")
        return 1

    all_errors, all_warnings = [], []
    per_ch_errors: Dict[int, List[str]] = {}
    per_ch_orig: Dict[int, Set[str]] = {}
    per_ch_aux: Dict[int, Set[str]] = {}
    per_ch_kps: Dict[int, Set[str]] = {}
    all_sec_ids: Set[str] = set()
    per_ch_refs: Dict[int, List[Tuple[str, str]]] = {}
    per_ch_cov: Dict[int, Set[int]] = {}
    per_ch_tot: Dict[int, int] = {}
    per_ch_ex: Dict[int, int] = {}
    per_ch_b: Dict[int, Counter[str]] = {}
    per_ch_u: Dict[int, Counter[str]] = {}
    per_ch_r: Dict[int, Counter[str]] = {}
    per_ch_chars: Dict[int, int] = {}

    for fp in targets:
        if not fp.exists():
            all_errors.append(f"{fp}: 文件不存在")
            continue
        try:
            data = json.loads(fp.read_text(encoding="utf-8"))
        except Exception as exc:
            all_errors.append(f"{fp.name}: JSON 解析失败 -> {exc}")
            continue
        errs, warns, uo, ua, kps, cov, refs, excnt = validate_shard(data, fp.name, workspace, out_sec_ids=all_sec_ids)
        if isinstance(data, dict) and isinstance(data.get("chapter_num"), int) and not isinstance(data.get("chapter_num"), bool):
            cn = data["chapter_num"]
            per_ch_errors.setdefault(cn, []).extend(errs)
            per_ch_orig.setdefault(cn, set()).update(uo)
            per_ch_aux.setdefault(cn, set()).update(ua)
            per_ch_kps.setdefault(cn, set()).update(kps)
            per_ch_refs.setdefault(cn, []).extend(refs)
            per_ch_cov.setdefault(cn, set()).update(cov)
            per_ch_ex[cn] = per_ch_ex.get(cn, 0) + excnt
            if isinstance(data.get("total_slides"), int) and not isinstance(data.get("total_slides"), bool) and data["total_slides"] > 0:
                per_ch_tot[cn] = max(per_ch_tot.get(cn, 0), data["total_slides"])
            per_ch_chars[cn] = per_ch_chars.get(cn, 0) + collect_emphasis_stats(data, per_ch_b.setdefault(cn, Counter()), per_ch_u.setdefault(cn, Counter()), per_ch_r.setdefault(cn, Counter()))
        all_errors.extend(errs)
        all_warnings.extend(warns)

    for cn in sorted(per_ch_chars):
        rc, uc, pc = sum(per_ch_r[cn].values()), sum(per_ch_u[cn].values()), per_ch_chars[cn]
        for ph, cnt in per_ch_b[cn].most_common():
            if cnt > 10:
                all_warnings.append(f"第 {cn:02d} 章加粗短语 **'{ph}'** 重复 {cnt} 次（>10次）")
        if rc >= 5 and rc > uc:
            all_warnings.append(f"第 {cn:02d} 章标红（{rc}处）多于下划线（{uc}处）")
        if rc >= 6 and pc >= 500 and (rc * 1000.0 / pc) > 1.2:
            all_warnings.append(f"第 {cn:02d} 章标红密度偏高（{rc * 1000.0 / pc:.2f} 处/千字 > 1.2）")

    global_kps = set().union(*per_ch_kps.values()) if per_ch_kps else set()
    for cn, refs in sorted(per_ch_refs.items()):
        for ectx, tkp in refs:
            if global_kps and tkp not in global_kps:
                all_warnings.append(f"第 {cn:02d} 章 {ectx}.related_kp='{tkp}' 未匹配到任何章节的 kp_id")
    for cn, tot in sorted(per_ch_tot.items()):
        miss = sorted(set(range(1, tot + 1)) - per_ch_cov.get(cn, set()))
        if miss:
            msg = f"第 {cn:02d} 章页码文字溯源未满 100%（共 {tot} 页，缺 {len(miss)} 页：{miss[:10]}）"
            all_errors.append(msg)
            per_ch_errors.setdefault(cn, []).append(msg)

    if cfg_to_validate is not None:
        validate_course_config(cfg_to_validate, global_kps, all_sec_ids, all_errors, all_warnings)

    if targets and not args.no_state:
        status = {
            cn: {"passed": len(per_ch_errors.get(cn, [])) == 0, "errors": len(per_ch_errors.get(cn, [])), "embedded_originals": len(per_ch_orig.get(cn, set())), "embedded_aux": len(per_ch_aux.get(cn, set())), "exercises": per_ch_ex.get(cn, 0), "updated_at": now_iso()}
            for cn in sorted(set(per_ch_errors) | set(per_ch_orig))
        }
        update_build_state(meta_dir, status)

    if all_warnings:
        print(f"[WARN] 检测到 {len(all_warnings)} 处提醒：")
        for idx, w in enumerate(all_warnings[:20], 1):
            print(f"  W{idx:02d}. {w}")
    if all_errors:
        print(f"[FAIL] 校验未通过：共发现 {len(all_errors)} 处问题：")
        for idx, e in enumerate(all_errors[:40], 1):
            print(f"  {idx:02d}. {e}")
        return 1
    print(f"[PASS] 全部 {len(targets)} 份分片校验通过！")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
