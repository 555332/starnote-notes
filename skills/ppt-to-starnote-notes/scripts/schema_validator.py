#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generalized schema, image integrity, slide traceability, exercise quality, and
controlled-inline-emphasis validator for ppt-to-starnote-notes (v4.5).

Key v4.5 improvements:
- Shares rich-text protection/statistics/schema constants via `scripts/_core/`.
- Protects `++obj.val`, `ptr->cnt++`, `++i++`, `a==b`, `2**3` and uses whitelist-only
  HTML tag stripping so `x < 10 且 y > 5` and `vector<int>` survive intact.
- Refines forbidden patterns: no false positives on `# include`, `战略。/方略。/缩略。`,
  or `uncertainties`/`exercise_refs` notes; catches lazy `// 略。` / `// 见PPT` inside `code`.
- Counts `fields`/`examples`/`pitfalls` as valid KP body content; guards non-dict top-level
  JSON and bool `total_slides`; enforces traceability even when `source_slides` is omitted.
- Rejects absolute and `..` traversal image paths; validates `course_config.json` and
  `syllabus_outline` target refs in `--all`; resolves `related_kp` globally across chapters.
- Checks `exercise.exam_level` & origin tags; writes `build_state.json` atomically.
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

from _core.rich_text import (  # noqa: E402,F401
    _RE_CHAPTER_PREFIX_WARN,
    _RE_EMPH_BOLD,
    _RE_EMPH_RED,
    _RE_EMPH_UL,
    _RE_WHITELIST_HTML_TAG,
    _protect_code_plus_tokens,
    _restore_code_plus_tokens,
    analyze_emphasis,
    collect_emphasis_stats,
)
from _core.svg_diagrams import (  # noqa: E402,F401
    lint_diagram_spec,
    render_svg_diagram,
    validate_diagram_spec,
)
from _core.schema_spec import (  # noqa: E402,F401
    BOILERPLATE_WARNING_PATTERNS,
    CODE_FORBIDDEN_PATTERNS,
    EXERCISE_ORIGIN_TAG_RE,
    FORBIDDEN_PATTERNS,
    KP_BODY_FIELDS,
    LAZY_FORBIDDEN_PATTERNS,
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

setup_win32_utf8_stdio()


def scan_strings(
    obj: Any,
    path: str,
    errors: List[str],
    warnings: List[str],
    in_code: bool = False,
    in_ref_or_note: bool = False,
) -> None:
    if isinstance(obj, str):
        if in_code:
            for label, pat in CODE_FORBIDDEN_PATTERNS:
                m = pat.search(obj)
                if m:
                    snippet = obj[max(0, m.start() - 12) : min(len(obj), m.end() + 18)].replace("\n", " ")
                    errors.append(f"{path}: 命中禁用模式 [{label}] -> ...{snippet}...")
            return
        patterns_to_check = MARKDOWN_FORBIDDEN_PATTERNS if in_ref_or_note else FORBIDDEN_PATTERNS
        for label, pat in patterns_to_check:
            m = pat.search(obj)
            if m:
                snippet = obj[max(0, m.start() - 12) : min(len(obj), m.end() + 18)].replace("\n", " ")
                errors.append(f"{path}: 命中禁用模式 [{label}] -> ...{snippet}...")
        for label, pat in BOILERPLATE_WARNING_PATTERNS:
            m = pat.search(obj)
            if m:
                snippet = obj[max(0, m.start() - 8) : min(len(obj), m.end() + 18)].replace("\n", " ")
                warnings.append(f"{path}: 建议去除套话 [{label}] -> ...{snippet}...")
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            scan_strings(item, f"{path}[{idx}]", errors, warnings, in_code=in_code, in_ref_or_note=in_ref_or_note)
    elif isinstance(obj, dict):
        is_ref_only_ex = obj.get("ref_only") is True
        for k, v in obj.items():
            child_in_code = in_code or (k == "code" and isinstance(v, str))
            child_ref_note = in_ref_or_note or is_ref_only_ex or k in ("uncertainties", "exercise_refs")
            scan_strings(v, f"{path}.{k}", errors, warnings, in_code=child_in_code, in_ref_or_note=child_ref_note)


def verify_image_file(workspace: Path, rel_path: str, ctx: str, errors: List[str]) -> None:
    if not rel_path or not isinstance(rel_path, str):
        errors.append(f"{ctx}: 图片路径为空")
        return
    p, path_err = safe_workspace_relpath(workspace, rel_path)
    if path_err or p is None:
        errors.append(f"{ctx}: 非法图片路径 ({path_err})")
        return
    if not p.exists() or not p.is_file():
        errors.append(f"{ctx}: 图片文件不存在 -> {rel_path}")
        return
    if p.stat().st_size <= 500:
        errors.append(f"{ctx}: 图片文件过小 (<=500B) -> {rel_path}")
        return
    try:
        with Image.open(p) as im:
            im.verify()
    except Exception as exc:
        errors.append(f"{ctx}: 图片损坏 ({exc}) -> {rel_path}")


def _validate_exam_meta(node: Dict[str, Any], ctx: str, errors: List[str]) -> None:
    if "exam_level" in node and node["exam_level"] is not None:
        lvl = node["exam_level"]
        if not isinstance(lvl, str) or lvl not in VALID_EXAM_LEVELS:
            errors.append(f"{ctx}.exam_level 必须为 '' / 'core' / 'exam'，当前值: {lvl!r}")
    if "named_exercises" in node and node["named_exercises"] is not None:
        nex = node["named_exercises"]
        if not isinstance(nex, list) or any(not isinstance(x, str) for x in nex):
            errors.append(f"{ctx}.named_exercises 必须为 list[str]")


def _collect_slides(val: Any, ctx: str, errors: List[str], out_slides: Set[int]) -> None:
    if val is None:
        return
    if not isinstance(val, list):
        errors.append(f"{ctx}.source_slides 必须为 list[int]")
        return
    for x in val:
        if not isinstance(x, int) or isinstance(x, bool) or x <= 0:
            errors.append(f"{ctx}.source_slides 包含非法页码: {x!r}")
        else:
            out_slides.add(x)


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
            title = item.get("title")
            if not isinstance(title, str) or not title.strip():
                errors.append(f"{rctx}: 缺少非空字段 'title'")
            for opt_k in ("source", "syllabus_note", "note"):
                if opt_k in item and item[opt_k] is not None and not isinstance(item[opt_k], str):
                    errors.append(f"{rctx}.{opt_k} 必须为 str")
        else:
            errors.append(f"{rctx}: 必须为非空 str 或包含 'title' 的 dict")


def _validate_exercise_list(
    ex_list: Any,
    ctx: str,
    workspace: Path,
    errors: List[str],
    warnings: List[str],
    used_originals: Set[str],
    used_aux: Set[str],
    covered_slides: Set[int],
    related_kp_refs: List[Tuple[str, str]],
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
            ref_lbl = str(ex.get("title", "") or ex.get("number", "")).strip()
            if not ref_lbl:
                errors.append(f"{ectx}: ref_only=true 时缺少非空 'title' 或 'number'")
        else:
            stem = str(ex.get("stem", "") or ex.get("question", "")).strip()
            if not stem:
                errors.append(f"{ectx}: 缺少非空题干字段 'stem'")
            ans = str(ex.get("answer", "")).strip()
            if not ans:
                errors.append(f"{ectx}: 缺少非空答案字段 'answer'")
            has_expl = any(
                str(ex.get(k, "") or "").strip()
                for k in ("explanation", "ppt_explanation", "supplement_explanation")
            )
            if not has_expl:
                errors.append(f"{ectx}: 缺少详细解析（需填写 explanation / ppt_explanation / supplement_explanation）")
            ex_type = str(ex.get("type") or "").strip()
            ex_num = str(ex.get("number") or "").strip()
            if not EXERCISE_ORIGIN_TAG_RE.search(f"{ex_type} {ex_num}"):
                warnings.append(
                    f"{ectx}: 建议在 type 或 number 中明确标注题目身份标签（如 【原题·PPT】/【模拟题·加强理解】/【模拟题·章末巩固】）"
                )
        if "options" in ex and ex["options"] is not None:
            if not isinstance(ex["options"], list) or any(not isinstance(o, str) for o in ex["options"]):
                errors.append(f"{ectx}.options 必须为 list[str]")
        if "ai_supplemented" in ex and ex["ai_supplemented"] is not None:
            if not isinstance(ex["ai_supplemented"], bool):
                errors.append(f"{ectx}.ai_supplemented 必须为 bool")
        if "syllabus_named" in ex and ex["syllabus_named"] is not None:
            if not isinstance(ex["syllabus_named"], bool):
                errors.append(f"{ectx}.syllabus_named 必须为 bool")
        if "source_slides" in ex:
            _collect_slides(ex.get("source_slides"), ectx, errors, covered_slides)
        if "related_kp" in ex and ex["related_kp"] is not None:
            rkp = ex["related_kp"]
            if isinstance(rkp, str):
                if rkp.strip():
                    related_kp_refs.append((ectx, rkp.strip()))
            elif isinstance(rkp, list) and all(isinstance(x, str) for x in rkp):
                for x in rkp:
                    if x.strip():
                        related_kp_refs.append((ectx, x.strip()))
            else:
                errors.append(f"{ectx}.related_kp 必须为 str 或 list[str]")
        if "teacher_hint" in ex and ex["teacher_hint"] is not None and not isinstance(ex["teacher_hint"], str):
            errors.append(f"{ectx}.teacher_hint 必须为 str")
        for f_idx, fig in enumerate(ex.get("figures", []) or []):
            fctx = f"{ectx}.figures[{f_idx}]"
            if not isinstance(fig, dict):
                errors.append(f"{fctx}: 必须为 dict")
                continue
            has_svg = "svg_spec" in fig and fig["svg_spec"] is not None
            raw_f = fig.get("file")
            rel = raw_f.replace("\\", "/").strip() if isinstance(raw_f, str) else ""
            if has_svg:
                svg_errs = validate_diagram_spec(fig["svg_spec"])
                for se in svg_errs:
                    errors.append(f"{fctx}: {se}")
                if not svg_errs:
                    try:
                        render_svg_diagram(fig["svg_spec"])
                    except Exception as exc:
                        errors.append(f"{fctx}: svg_spec 渲染失败 ({exc})")
                for sw in lint_diagram_spec(fig["svg_spec"]):
                    warnings.append(f"{fctx}: {sw}")
                if "非原图" not in str(fig.get("caption", "")):
                    errors.append(f"{fctx}: 使用 svg_spec 时 caption 必须包含 '非原图'")
                if rel:
                    verify_image_file(workspace, rel, fctx, errors)
                used_aux.add(rel or f"inline_svg:{fctx}")
            else:
                verify_image_file(workspace, rel, fctx, errors)
                if rel:
                    if bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", "")):
                        used_aux.add(rel)
                    else:
                        used_originals.add(rel)
    return count


def validate_shard(
    data: Any,
    filename: str,
    workspace: Path,
    out_sec_ids: Optional[Set[str]] = None,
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
        errors.append(f"{filename}: 顶层 JSON 必须为 dict（对象），当前类型: {type(data).__name__}")
        return errors, warnings, used_originals, used_aux, known_kp_ids, covered_slides, related_kp_refs, exercise_count

    for key in REQUIRED_TOP_KEYS:
        if key not in data:
            errors.append(f"{filename}: 缺少必填顶层字段 '{key}'")

    if "chapter_num" in data and (not isinstance(data["chapter_num"], int) or isinstance(data["chapter_num"], bool)):
        errors.append(f"{filename}: chapter_num 必须为 int")

    if isinstance(data.get("chapter_title"), str) and _RE_CHAPTER_PREFIX_WARN.match(data["chapter_title"]):
        warnings.append(
            f"{filename}: chapter_title 不应包含章节编号前缀（如 '第X章'），编译器会自动拼接: {data['chapter_title']!r}"
        )

    if "total_slides" in data and data["total_slides"] is not None:
        if not isinstance(data["total_slides"], int) or isinstance(data["total_slides"], bool) or data["total_slides"] < 0:
            errors.append(f"{filename}.total_slides 必须为非负整数")

    if "excluded_slides" in data and data["excluded_slides"] is not None:
        es = data["excluded_slides"]
        if isinstance(es, dict):
            for k in es.keys():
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

    if "knowledge_framework" in data and data["knowledge_framework"] is not None:
        if not isinstance(data["knowledge_framework"], str):
            errors.append(f"{filename}.knowledge_framework: 必须为 str")

    if "syllabus_card" in data and data["syllabus_card"] is not None:
        sc = data["syllabus_card"]
        if not isinstance(sc, dict):
            errors.append(f"{filename}.syllabus_card: 必须为 dict")
        else:
            if "title" in sc and sc["title"] is not None and not isinstance(sc["title"], str):
                errors.append(f"{filename}.syllabus_card.title: 必须为 str")
            for sc_key in ("core", "exam", "named"):
                if sc_key in sc and sc[sc_key] is not None:
                    if not isinstance(sc[sc_key], list) or any(not isinstance(x, str) for x in sc[sc_key]):
                        errors.append(f"{filename}.syllabus_card.{sc_key}: 必须为 list[str]")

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
                val = sec.get(sk)
                if not isinstance(val, str) or not val.strip():
                    errors.append(f"{s_ctx}: 缺少非空字段 '{sk}'")
            if out_sec_ids is not None and isinstance(sec.get("sec_id"), str) and sec["sec_id"].strip():
                out_sec_ids.add(sec["sec_id"].strip())
            if "source_slides" in sec:
                _collect_slides(sec.get("source_slides"), s_ctx, errors, covered_slides)
            if "knowledge_points" not in sec or not sec["knowledge_points"]:
                errors.append(f"{s_ctx}: 缺少非空字段 'knowledge_points'")
            _validate_exam_meta(sec, s_ctx, errors)
            kps = sec.get("knowledge_points", [])
            if not isinstance(kps, list):
                errors.append(f"{s_ctx}.knowledge_points 必须为 list")
                continue
            for k_idx, kp in enumerate(kps):
                k_ctx = f"{s_ctx}.knowledge_points[{k_idx}]"
                if not isinstance(kp, dict):
                    errors.append(f"{k_ctx}: 必须为 dict")
                    continue
                for kk in ("kp_id", "kp_title", "ppt_source"):
                    if not str(kp.get(kk, "")).strip():
                        errors.append(f"{k_ctx}: 缺少非空字段 '{kk}'")
                kid = str(kp.get("kp_id", "")).strip()
                if kid:
                    known_kp_ids.add(kid)
                has_body = any(bool(kp.get(f)) for f in KP_BODY_FIELDS)
                if not has_body:
                    errors.append(
                        f"{k_ctx}: 内容体不能为空（definition / mechanism / steps / fields / examples / pitfalls 等至少填写一项）"
                    )
                _validate_exam_meta(kp, k_ctx, errors)
                if "source_slides" in kp:
                    _collect_slides(kp.get("source_slides"), k_ctx, errors, covered_slides)

                for txt_field in ("definition", "mechanism"):
                    if txt_field in kp and kp[txt_field] is not None:
                        val = kp[txt_field]
                        if isinstance(val, str):
                            pass
                        elif isinstance(val, list):
                            if any(not isinstance(x, str) for x in val):
                                errors.append(f"{k_ctx}.{txt_field} 为 list 时所有元素必须为 str")
                        else:
                            errors.append(f"{k_ctx}.{txt_field} 必须为 str 或 list[str]")

                for title_field in ("steps_title", "mechanism_title"):
                    if title_field in kp and kp[title_field] is not None:
                        if not isinstance(kp[title_field], str):
                            errors.append(f"{k_ctx}.{title_field} 必须为 str")

                if "steps" in kp and kp["steps"] is not None:
                    if not isinstance(kp["steps"], list):
                        errors.append(f"{k_ctx}.steps 必须为 list")
                    else:
                        for st_i, st in enumerate(kp["steps"]):
                            if not isinstance(st, (str, dict)):
                                errors.append(f"{k_ctx}.steps[{st_i}] 必须为 str 或 dict")

                if "code" in kp and kp["code"] is not None:
                    if not isinstance(kp["code"], (str, dict)):
                        errors.append(f"{k_ctx}.code 必须为 str 或 dict")

                if "callouts" in kp and kp["callouts"] is not None:
                    if not isinstance(kp["callouts"], list):
                        errors.append(f"{k_ctx}.callouts 必须为 list")
                    else:
                        for co_i, co in enumerate(kp["callouts"]):
                            co_ctx = f"{k_ctx}.callouts[{co_i}]"
                            if not isinstance(co, dict):
                                errors.append(f"{co_ctx}: 必须为 dict")
                                continue
                            if "style" in co and co["style"] is not None and co["style"] != "":
                                if not isinstance(co["style"], str) or co["style"] not in VALID_CALLOUT_STYLES:
                                    errors.append(
                                        f"{co_ctx}.style 必须为 {VALID_CALLOUT_STYLES} 之一，当前值: {co['style']!r}"
                                    )
                            if "heading" in co and co["heading"] is not None:
                                if not isinstance(co["heading"], str):
                                    errors.append(f"{co_ctx}.heading 必须为 str")
                            co_content = co.get("content")
                            if isinstance(co_content, str):
                                if not co_content.strip():
                                    errors.append(f"{co_ctx}.content 不能为空")
                            elif isinstance(co_content, list):
                                if any(not isinstance(x, str) for x in co_content) or not any(
                                    x.strip() for x in co_content
                                ):
                                    errors.append(f"{co_ctx}.content 为 list[str] 时必须包含至少一条非空字符串")
                            else:
                                errors.append(f"{co_ctx}.content 必须为非空 str 或 list[str]")

                for i_idx, img in enumerate(kp.get("original_images", []) or []):
                    if not isinstance(img, dict):
                        errors.append(f"{k_ctx}.original_images[{i_idx}]: 必须为 dict")
                        continue
                    if "is_dir_slide" in img and not isinstance(img["is_dir_slide"], bool):
                        errors.append(f"{k_ctx}.original_images[{i_idx}].is_dir_slide: 必须为 bool")
                    for img_opt in ("after", "anchor", "position", "layout"):
                        if img_opt in img and img[img_opt] is not None and not isinstance(img[img_opt], str):
                            errors.append(f"{k_ctx}.original_images[{i_idx}].{img_opt}: 必须为 str")
                    raw_file = img.get("file")
                    rel = raw_file.replace("\\", "/").strip() if isinstance(raw_file, str) else ""
                    verify_image_file(workspace, rel, f"{k_ctx}.original_images[{i_idx}]", errors)
                    if rel:
                        used_originals.add(rel)

                if "teacher_notes" in kp and kp["teacher_notes"] is not None:
                    tn = kp["teacher_notes"]
                    if isinstance(tn, str):
                        pass
                    elif isinstance(tn, list):
                        if any(not isinstance(x, str) for x in tn):
                            errors.append(f"{k_ctx}.teacher_notes 为 list 时所有元素必须为 str")
                    else:
                        errors.append(f"{k_ctx}.teacher_notes 必须为 str 或 list[str]")

                for a_idx, aux in enumerate(kp.get("aux_figures", []) or []):
                    actx = f"{k_ctx}.aux_figures[{a_idx}]"
                    if not isinstance(aux, dict):
                        errors.append(f"{actx}: 必须为 dict")
                        continue
                    for img_opt in ("after", "anchor", "position", "layout"):
                        if img_opt in aux and aux[img_opt] is not None and not isinstance(aux[img_opt], str):
                            errors.append(f"{actx}.{img_opt}: 必须为 str")
                    has_svg = "svg_spec" in aux and aux["svg_spec"] is not None
                    raw_aux = aux.get("file")
                    rel = raw_aux.replace("\\", "/").strip() if isinstance(raw_aux, str) else ""
                    if has_svg:
                        svg_errs = validate_diagram_spec(aux["svg_spec"])
                        for se in svg_errs:
                            errors.append(f"{actx}: {se}")
                        if not svg_errs:
                            try:
                                render_svg_diagram(aux["svg_spec"])
                            except Exception as exc:
                                errors.append(f"{actx}: svg_spec 渲染失败 ({exc})")
                        for sw in lint_diagram_spec(aux["svg_spec"]):
                            warnings.append(f"{actx}: {sw}")
                        if rel:
                            verify_image_file(workspace, rel, actx, errors)
                        used_aux.add(rel or f"inline_svg:{actx}")
                    else:
                        verify_image_file(workspace, rel, actx, errors)
                        if rel:
                            used_aux.add(rel)
                    cap = str(aux.get("caption", ""))
                    if "非原图" not in cap:
                        errors.append(f"{actx}: caption 必须包含 '非原图' -> {cap}")

                if "exercises" in kp:
                    exercise_count += _validate_exercise_list(
                        kp.get("exercises"),
                        f"{k_ctx}.exercises",
                        workspace,
                        errors,
                        warnings,
                        used_originals,
                        used_aux,
                        covered_slides,
                        related_kp_refs,
                    )
                if "exercise_refs" in kp:
                    _validate_exercise_refs(kp.get("exercise_refs"), f"{k_ctx}.exercise_refs", errors)

            if "exercises" in sec:
                exercise_count += _validate_exercise_list(
                    sec.get("exercises"),
                    f"{s_ctx}.exercises",
                    workspace,
                    errors,
                    warnings,
                    used_originals,
                    used_aux,
                    covered_slides,
                    related_kp_refs,
                )
            if "exercise_refs" in sec:
                _validate_exercise_refs(sec.get("exercise_refs"), f"{s_ctx}.exercise_refs", errors)

    if "exercise_refs" in data:
        _validate_exercise_refs(data.get("exercise_refs"), f"{filename}.exercise_refs", errors)

    if "mock_exercises" in data:
        exercise_count += _validate_exercise_list(
            data.get("mock_exercises"),
            f"{filename}.mock_exercises",
            workspace,
            errors,
            warnings,
            used_originals,
            used_aux,
            covered_slides,
            related_kp_refs,
        )

    if "exercises" in data:
        exercise_count += _validate_exercise_list(
            data.get("exercises"),
            f"{filename}.exercises",
            workspace,
            errors,
            warnings,
            used_originals,
            used_aux,
            covered_slides,
            related_kp_refs,
        )

    for tbl_key in ("terms", "formulas", "comparisons", "uncertainties") + OPTIONAL_LIST_TOP_KEYS:
        if tbl_key in data and data[tbl_key] is not None and not isinstance(data[tbl_key], list):
            errors.append(f"{filename}.{tbl_key}: 必须为 list")

    scan_strings(data, filename, errors, warnings)
    return errors, warnings, used_originals, used_aux, known_kp_ids, covered_slides, related_kp_refs, exercise_count


def validate_course_config(
    cfg_path: Path,
    all_kp_ids: Set[str],
    all_sec_ids: Set[str],
    errors: List[str],
    warnings: List[str],
) -> None:
    """Validate course_config.json schema, appendix fields, and syllabus_outline target refs."""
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
    if app is not None and not isinstance(app, dict):
        errors.append(f"{cfg_path.name}.appendix: 必须为 dict")
    elif isinstance(app, dict):
        for ak in ("syllabus_outline", "checklist", "comparisons", "terms"):
            if ak in app and app[ak] is not None and not isinstance(app[ak], list):
                errors.append(f"{cfg_path.name}.appendix.{ak}: 必须为 list")
        if "commands" in app and app["commands"] is not None and not isinstance(app["commands"], (list, dict)):
            errors.append(f"{cfg_path.name}.appendix.commands: 必须为 list 或 dict")

        valid_refs = all_kp_ids | all_sec_ids
        syl_list = app.get("syllabus_outline")
        if isinstance(syl_list, list):
            for g_idx, grp in enumerate(syl_list):
                g_ctx = f"{cfg_path.name}.appendix.syllabus_outline[{g_idx}]"
                if not isinstance(grp, dict):
                    errors.append(f"{g_ctx}: 必须为 dict")
                    continue
                items = grp.get("items")
                if items is not None and not isinstance(items, list):
                    errors.append(f"{g_ctx}.items: 必须为 list")
                    continue
                for i_idx, it in enumerate(items or []):
                    i_ctx = f"{g_ctx}.items[{i_idx}]"
                    if not isinstance(it, dict):
                        errors.append(f"{i_ctx}: 必须为 dict")
                        continue
                    targets = it.get("targets")
                    if targets is not None and not isinstance(targets, list):
                        errors.append(f"{i_ctx}.targets: 必须为 list")
                        continue
                    for t_idx, tgt in enumerate(targets or []):
                        t_ctx = f"{i_ctx}.targets[{t_idx}]"
                        if not isinstance(tgt, dict):
                            errors.append(f"{t_ctx}: 必须为 dict")
                            continue
                        ref = str(tgt.get("ref") or "").strip()
                        if not ref:
                            errors.append(f"{t_ctx}: 缺少非空字段 'ref'")
                        elif valid_refs and ref not in valid_refs:
                            errors.append(
                                f"{t_ctx}: syllabus_outline 目标 ref='{ref}' 未匹配任何章节 sec_id 或 kp_id"
                            )

            if not (app.get("comparisons") or app.get("commands") or app.get("terms")):
                app_kw_re = re.compile(r"附录|归纳比较|横向比较|主要命令|核心命令|网络术语|必知术语")
                hit_kw = False
                for grp in syl_list:
                    if not isinstance(grp, dict):
                        continue
                    if app_kw_re.search(str(grp.get("chapter") or "")):
                        hit_kw = True
                        break
                    for it in (grp.get("items") or []):
                        if isinstance(it, dict) and app_kw_re.search(str(it.get("text") or "")):
                            hit_kw = True
                            break
                    if hit_kw:
                        break
                if hit_kw:
                    warnings.append(
                        f"{cfg_path.name}.appendix.syllabus_outline 包含“附录/归纳比较/主要命令/网络术语”等字样，"
                        "但 comparisons、commands、terms 全部为空；请将大纲附录专题完整展开写入独立速查模块，"
                        "严禁仅压缩为 syllabus_outline 末尾几行索引。"
                    )

        chk_list = app.get("checklist")
        if isinstance(chk_list, list) and valid_refs:
            for c_idx, it in enumerate(chk_list):
                if isinstance(it, dict):
                    tsec = str(it.get("target_sec") or "").strip()
                    if tsec and tsec not in valid_refs:
                        warnings.append(
                            f"{cfg_path.name}.appendix.checklist[{c_idx}].target_sec='{tsec}' 未匹配任何 sec_id 或 kp_id"
                        )

    scan_strings(cfg_data, cfg_path.name, errors, warnings)


def update_build_state(meta_dir: Path, per_ch_status: Dict[int, Dict[str, Any]]) -> None:
    update_build_state_section(
        meta_dir,
        "validation",
        {str(ch_num): info for ch_num, info in per_ch_status.items()},
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate chapter JSON shards against course ppt v5 schema (100% v4.5 compatible).")
    parser.add_argument("files", nargs="*", help="Specific JSON files to validate.")
    parser.add_argument("--workspace", default=".", help="Workspace root directory.")
    parser.add_argument("--meta-dir", default="", help="Metadata dir (default: <workspace>/.tmp/notes_build).")
    parser.add_argument("--data-dir", default="", help="Chapter JSON directory (default: <meta-dir>/chapters).")
    parser.add_argument("--config", default="", help="Optional course_config.json path.")
    parser.add_argument("--all", action="store_true", help="Validate all JSON files under --data-dir (plus course_config.json if present).")
    parser.add_argument(
        "--image-mode",
        choices=("curated", "all"),
        default="curated",
        help="curated (default): verify referenced images exist without enforcing 100%% slide screenshot dump; all: enforce legacy 100%% manifest coverage.",
    )
    parser.add_argument("--skip-manifest", action="store_true", help="Skip manifest check even in --image-mode all.")
    parser.add_argument(
        "--no-state",
        action="store_true",
        help="Skip writing build_state.json (safe for concurrent single-shard worker validation).",
    )
    args = parser.parse_args()

    workspace = Path(args.workspace).resolve()
    meta_dir = Path(args.meta_dir).resolve() if args.meta_dir else (workspace / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta_dir / "chapters")

    targets: List[Path] = []
    if args.all or not args.files:
        if data_dir.exists():
            targets = sorted(
                (p for p in data_dir.glob("*.json") if p.name.lower() not in NON_CHAPTER_JSON_NAMES),
                key=lambda p: natural_sort_key(p.name),
            )
    else:
        for f in args.files:
            p = Path(f)
            if not p.is_absolute():
                cand = data_dir / f if not (workspace / f).exists() else (workspace / f)
                p = cand
            targets.append(p.resolve())

    # Resolve course_config.json: explicit --config, or auto-discover in --all mode
    cfg_to_validate: Optional[Path] = None
    if args.config:
        cfg_p = Path(args.config)
        cfg_to_validate = cfg_p if cfg_p.is_absolute() else (workspace / cfg_p).resolve()
    elif args.all:
        for cand in (workspace / "course_config.json", meta_dir / "course_config.json"):
            if cand.exists():
                cfg_to_validate = cand
                break

    if not targets and cfg_to_validate is None:
        print(f"[ERROR] 未找到任何待校验的章节 JSON 文件（搜索目录：{data_dir}）。")
        return 1

    manifest_chapters: Dict[str, Any] = {}
    manifest_path = meta_dir / "extracted_assets_manifest.json"
    if args.image_mode == "all" and not args.skip_manifest and manifest_path.exists():
        try:
            manifest_chapters = json.loads(manifest_path.read_text(encoding="utf-8")).get("chapters", {})
        except Exception as exc:
            print(f"[WARN] 读取 manifest 失败（将跳过全图覆盖率检查）: {exc}")

    all_errors: List[str] = []
    all_warnings: List[str] = []
    per_ch_errors: Dict[int, List[str]] = {}
    per_ch_originals: Dict[int, Set[str]] = {}
    per_ch_aux: Dict[int, Set[str]] = {}
    per_ch_kp_ids: Dict[int, Set[str]] = {}
    all_sec_ids: Set[str] = set()
    per_ch_related_refs: Dict[int, List[Tuple[str, str]]] = {}
    per_ch_covered_slides: Dict[int, Set[int]] = {}
    per_ch_total_slides: Dict[int, int] = {}
    per_ch_exercises: Dict[int, int] = {}
    per_ch_bold: Dict[int, Counter[str]] = {}
    per_ch_ul: Dict[int, Counter[str]] = {}
    per_ch_red: Dict[int, Counter[str]] = {}
    per_ch_plain_chars: Dict[int, int] = {}

    for fp in targets:
        if not fp.exists():
            all_errors.append(f"{fp}: 文件不存在")
            continue
        try:
            data = json.loads(fp.read_text(encoding="utf-8"))
        except Exception as exc:
            all_errors.append(f"{fp.name}: JSON 解析失败 -> {exc}")
            continue

        errs, warns, used_orig, used_aux, kp_ids, cov_slides, rel_refs, ex_cnt = validate_shard(
            data, fp.name, workspace, out_sec_ids=all_sec_ids
        )
        if isinstance(data, dict):
            ch_num = data.get("chapter_num")
            if isinstance(ch_num, int) and not isinstance(ch_num, bool):
                per_ch_errors.setdefault(ch_num, []).extend(errs)
                per_ch_originals.setdefault(ch_num, set()).update(used_orig)
                per_ch_aux.setdefault(ch_num, set()).update(used_aux)
                per_ch_kp_ids.setdefault(ch_num, set()).update(kp_ids)
                per_ch_related_refs.setdefault(ch_num, []).extend(rel_refs)
                per_ch_covered_slides.setdefault(ch_num, set()).update(cov_slides)
                per_ch_exercises[ch_num] = per_ch_exercises.get(ch_num, 0) + ex_cnt
                raw_tot = data.get("total_slides")
                if isinstance(raw_tot, int) and not isinstance(raw_tot, bool) and raw_tot > 0:
                    per_ch_total_slides[ch_num] = max(per_ch_total_slides.get(ch_num, 0), raw_tot)
                b_cnt = per_ch_bold.setdefault(ch_num, Counter())
                u_cnt = per_ch_ul.setdefault(ch_num, Counter())
                r_cnt = per_ch_red.setdefault(ch_num, Counter())
                per_ch_plain_chars[ch_num] = per_ch_plain_chars.get(ch_num, 0) + collect_emphasis_stats(
                    data, b_cnt, u_cnt, r_cnt
                )
        all_errors.extend(errs)
        all_warnings.extend(warns)

    # Non-blocking per-merged-chapter emphasis quality [WARN] checks
    for ch_num in sorted(per_ch_plain_chars.keys()):
        b_cnt = per_ch_bold[ch_num]
        u_cnt = per_ch_ul[ch_num]
        r_cnt = per_ch_red[ch_num]
        plain_chars = per_ch_plain_chars[ch_num]
        red_count = sum(r_cnt.values())
        ul_count = sum(u_cnt.values())

        for phrase, cnt in b_cnt.most_common():
            if cnt > 10:
                all_warnings.append(
                    f"第 {ch_num:02d} 章加粗短语 **'{phrase}'** 重复 {cnt} 次（>10次），建议克制使用避免满屏黑体"
                )
        if red_count >= 5 and red_count > ul_count:
            all_warnings.append(
                f"第 {ch_num:02d} 章标红高亮（{red_count} 处）多于下划线（{ul_count} 处），建议以下划线为主力高亮、标红仅留给核心结论或数字陷阱"
            )
        if red_count >= 6 and plain_chars >= 500 and (red_count * 1000.0 / plain_chars) > 1.2:
            density = red_count * 1000.0 / plain_chars
            all_warnings.append(
                f"第 {ch_num:02d} 章标红密度偏高（{red_count} 处 / {plain_chars} 字 = {density:.2f} 处/千字 > 1.2），建议收敛标红数量"
            )
        for phrase, cnt in r_cnt.most_common():
            if cnt > 3:
                all_warnings.append(
                    f"第 {ch_num:02d} 章标红短语 =='{phrase}'== 重复 {cnt} 次（>3次），建议仅在首次出现或核心结论处标红"
                )
        for phrase, cnt in u_cnt.most_common():
            if cnt > 3:
                all_warnings.append(
                    f"第 {ch_num:02d} 章下划线短语 ++'{phrase}'++ 重复 {cnt} 次（>3次），建议精简重复划线"
                )

    # Resolve related_kp globally across ALL validated chapters (supports cross-chapter mock exam chapters)
    global_kp_ids: Set[str] = set()
    for ks in per_ch_kp_ids.values():
        global_kp_ids.update(ks)

    for ch_num, refs in sorted(per_ch_related_refs.items()):
        for ectx, target_kp in refs:
            if global_kp_ids and target_kp not in global_kp_ids:
                all_warnings.append(f"第 {ch_num:02d} 章 {ectx}.related_kp='{target_kp}' 未匹配到任何章节的 kp_id")

    # Enforce 100% slide-number traceability whenever total_slides > 0 (even if source_slides was omitted)
    for ch_num, tot in sorted(per_ch_total_slides.items()):
        cov = per_ch_covered_slides.get(ch_num, set())
        missing_pgs = sorted(set(range(1, tot + 1)) - cov)
        if missing_pgs:
            msg = f"第 {ch_num:02d} 章页码文字溯源未满 100%（共 {tot} 页，缺 {len(missing_pgs)} 页：{missing_pgs[:10]}）"
            all_errors.append(msg)
            per_ch_errors.setdefault(ch_num, []).append(msg)

    # Validate course_config.json (explicit --config or auto-discovered in --all)
    if cfg_to_validate is not None:
        validate_course_config(cfg_to_validate, global_kp_ids, all_sec_ids, all_errors, all_warnings)

    # Legacy 100% image coverage check only when --image-mode all
    if args.image_mode == "all" and not args.skip_manifest and manifest_chapters:
        for ch_num, used_set in sorted(per_ch_originals.items()):
            ch_entry = manifest_chapters.get(str(ch_num)) or manifest_chapters.get(f"{ch_num:02d}")
            if not ch_entry:
                continue
            expected = {
                str(p).replace("\\", "/")
                for p in (ch_entry.get("slides", []) + ch_entry.get("strips", []))
            }
            missing = sorted(expected - used_set)
            if missing:
                msg = f"第 {ch_num:02d} 章未实现 100% 原图/动画条嵌入，缺少 {len(missing)} 张：{missing[:5]}"
                all_errors.append(msg)
                per_ch_errors.setdefault(ch_num, []).append(msg)

    per_ch_status: Dict[int, Dict[str, Any]] = {}
    for ch_num in sorted(set(per_ch_errors.keys()) | set(per_ch_originals.keys())):
        cerrs = per_ch_errors.get(ch_num, [])
        per_ch_status[ch_num] = {
            "passed": len(cerrs) == 0,
            "errors": len(cerrs),
            "embedded_originals": len(per_ch_originals.get(ch_num, set())),
            "embedded_aux": len(per_ch_aux.get(ch_num, set())),
            "exercises": per_ch_exercises.get(ch_num, 0),
            "updated_at": now_iso(),
        }
    if targets and not args.no_state:
        update_build_state(meta_dir, per_ch_status)

    if all_warnings:
        print(f"[WARN] 检测到 {len(all_warnings)} 处提醒（不阻断编译）：")
        for idx, warn in enumerate(all_warnings[:20], 1):
            print(f"  W{idx:02d}. {warn}")
        if len(all_warnings) > 20:
            print(f"  ... 其余 {len(all_warnings) - 20} 处告警已省略。")

    if all_errors:
        print(f"[FAIL] 校验未通过：共发现 {len(all_errors)} 处问题：")
        for idx, err in enumerate(all_errors[:40], 1):
            print(f"  {idx:02d}. {err}")
        if len(all_errors) > 40:
            print(f"  ... 其余 {len(all_errors) - 40} 处已省略。")
        return 1

    if not targets:
        assert cfg_to_validate is not None
        print(f"[PASS] 配置文件 {cfg_to_validate.name} 校验通过！")
        return 0

    print(
        f"[PASS] 全部 {len(targets)} 份分片（{len(per_ch_originals)} 个章节）校验通过！"
        f"（配图模式={args.image_mode}｜精选原图 {sum(len(v) for v in per_ch_originals.values())} 张，"
        f"自绘辅助图 {sum(len(v) for v in per_ch_aux.values())} 张，"
        f"结构化练习 {sum(per_ch_exercises.values())} 道）"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
