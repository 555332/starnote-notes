"""Strict v5 schema, asset integrity, math/emphasis balance, and cross-chapter validator."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from PIL import Image

from ..render.richtext_math import analyze_emphasis, tokenize_inline
from ..render.svg_diagrams import validate_diagram_spec
from .migrate import migrate_v4_chapter_to_v5
from .model import (
    SCHEMA_VERSION,
    BlockType,
    VALID_BLOCK_TYPES,
    VALID_CALLOUT_STYLES,
    VALID_EXAM_LEVELS,
    VALID_EXERCISE_ORIGINS,
    VALID_FIGURE_KINDS,
)

_LAZY_PLACEHOLDER_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("偷懒占位词 (见PPT/详见PPT/见原课件)", re.compile(r"(?:详见|见)\s*(?:原)?(?:PPT|课件|幻灯片)")),
    ("偷懒占位词 (同上)", re.compile(r"(?:^|[，。；：\s])同上(?:$|[，。；：\s])")),
    ("偷懒省略号 (……略 / ...略)", re.compile(r"(?:…{2,}|\.{3,})\s*略")),
    ("独立偷懒词 (略。)", re.compile(r"(?<![策省忽简粗大概战方缩侵谋领要经雄才胆智政兵攻史传约])略[。．.]")),
    ("尾部独立偷懒词 (略)", re.compile(r"(?:^|[，、；：\s/])(?<![策省忽简粗大概战方缩侵谋领要经雄才胆智政兵攻史传约])略\s*$")),
]

FORBIDDEN_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("Markdown标题前缀 (###/##/#)", re.compile(r"(?:^|\n)\s*#{1,6}\s+")),
    ("Markdown代码围栏 (```)", re.compile(r"```")),
    ("Markdown表格分隔线 (|---|)", re.compile(r"\|\s*:?-{2,}:?\s*\|")),
    ("Markdown行内反引号 (`...`)", re.compile(r"`[^`\n]+`")),
] + _LAZY_PLACEHOLDER_PATTERNS

BOILERPLATE_WARNING_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("套话标记 (【图表 / 图示文字化】)", re.compile(r"【\s*(?:图表\s*/\s*图示|图表|图示)文字化\s*】")),
    ("套话标记 (【与前后知识联系】)", re.compile(r"【\s*与前后知识联系\s*】")),
]

_RE_CHAPTER_PREFIX_WARN = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\b",
    re.IGNORECASE,
)


@dataclass
class ValidationResult:
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    known_kp_ids: Set[str] = field(default_factory=set)
    known_sec_ids: Set[str] = field(default_factory=set)
    related_kp_refs: List[Tuple[str, str]] = field(default_factory=list)
    covered_slides: Set[int] = field(default_factory=set)
    used_figures: Set[str] = field(default_factory=set)
    exercise_count: int = 0
    svg_diagram_count: int = 0
    plain_chars: int = 0
    bold_counts: Counter = field(default_factory=Counter)
    ul_counts: Counter = field(default_factory=Counter)
    red_counts: Counter = field(default_factory=Counter)

    @property
    def ok(self) -> bool:
        return len(self.errors) == 0


def _is_int_strict(val: Any) -> bool:
    return isinstance(val, int) and not isinstance(val, bool)


def _is_safe_rel_path(workspace: Path, rel_path: str) -> Tuple[bool, Optional[Path], str]:
    raw = str(rel_path or "").strip()
    if not raw:
        return False, None, "图片路径为空"
    norm = raw.replace("\\", "/")
    p_rel = Path(norm)
    if p_rel.is_absolute() or norm.startswith("/") or ".." in p_rel.parts:
        return False, None, f"非法路径（禁止绝对路径或目录穿越 '..'）-> {rel_path}"
    try:
        resolved_ws = workspace.resolve()
        target = (resolved_ws / p_rel).resolve()
        target.relative_to(resolved_ws)
    except Exception:
        return False, None, f"路径越界（超出工作区根目录）-> {rel_path}"
    return True, target, ""


def verify_image_file(workspace: Path, rel_path: str, ctx: str, errors: List[str]) -> None:
    ok, target, err_msg = _is_safe_rel_path(workspace, rel_path)
    if not ok or target is None:
        errors.append(f"{ctx}: {err_msg}")
        return
    if not target.exists() or not target.is_file():
        errors.append(f"{ctx}: 图片文件不存在 -> {rel_path}")
        return
    if target.suffix.lower() == ".svg":
        if target.stat().st_size <= 30:
            errors.append(f"{ctx}: SVG 文件过小 -> {rel_path}")
        return
    if target.stat().st_size <= 200:
        errors.append(f"{ctx}: 图片文件过小 (<=200B) -> {rel_path}")
        return
    try:
        with Image.open(target) as im:
            im.verify()
    except Exception as exc:
        errors.append(f"{ctx}: 图片损坏 ({exc}) -> {rel_path}")


def _scan_prose_text(text: str, path: str, errors: List[str], warnings: List[str], res: ValidationResult) -> None:
    # Only scan non-math, non-code prose tokens so LaTeX & inline <code> never false-trigger
    for tok in tokenize_inline(text):
        if tok.kind in ("math_display", "math_inline", "code_html", "safe_tag", "literal"):
            continue
        prose = tok.value
        for label, pat in FORBIDDEN_PATTERNS:
            m = pat.search(prose)
            if m:
                snippet = prose[max(0, m.start() - 12) : min(len(prose), m.end() + 18)].replace("\n", " ")
                errors.append(f"{path}: 命中禁用模式 [{label}] -> ...{snippet}...")
        for label, pat in BOILERPLATE_WARNING_PATTERNS:
            m = pat.search(prose)
            if m:
                snippet = prose[max(0, m.start() - 8) : min(len(prose), m.end() + 18)].replace("\n", " ")
                warnings.append(f"{path}: 建议去除套话 [{label}] -> ...{snippet}...")

    stats = analyze_emphasis(text)
    res.plain_chars += stats["plain_chars"]
    for p in stats["bold"]:
        res.bold_counts[p] += 1
    for p in stats["underline"]:
        res.ul_counts[p] += 1
    for p in stats["red"]:
        res.red_counts[p] += 1


def _scan_code_text(text: str, path: str, errors: List[str]) -> None:
    """In code blocks, skip Markdown checks (#include, etc.) but still catch lazy placeholders (// 略。, // 见PPT)."""
    for label, pat in _LAZY_PLACEHOLDER_PATTERNS:
        m = pat.search(text)
        if m:
            snippet = text[max(0, m.start() - 12) : min(len(text), m.end() + 18)].replace("\n", " ")
            errors.append(f"{path}: 代码块命中禁用模式 [{label}] -> ...{snippet}...")


def _scan_obj_strings(obj: Any, path: str, errors: List[str], warnings: List[str], res: ValidationResult, in_code: bool = False) -> None:
    if isinstance(obj, str):
        if in_code:
            _scan_code_text(obj, path, errors)
        else:
            _scan_prose_text(obj, path, errors, warnings, res)
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            _scan_obj_strings(item, f"{path}[{idx}]", errors, warnings, res, in_code=in_code)
    elif isinstance(obj, dict):
        # Human review notes & textbook reference blocks may legitimately mention "见PPT" / "见教材"
        if obj.get("type") == BlockType.EXERCISE_REF.value:
            return
        is_code_block = obj.get("type") == BlockType.CODE.value
        for k, v in obj.items():
            if k in (
                "file", "svg", "kind", "origin", "type", "id", "kp_id", "sec_id", "exam_level",
                "uncertainties", "exercise_refs",
            ):
                continue
            child_code = in_code or (k == "code" and isinstance(v, str)) or (is_code_block and k == "code")
            _scan_obj_strings(v, f"{path}.{k}", errors, warnings, res, in_code=child_code)


def _collect_slides(val: Any, ctx: str, errors: List[str], out_slides: Set[int]) -> None:
    if val is None:
        return
    if not isinstance(val, list):
        errors.append(f"{ctx}.source_slides 必须为 list[int]")
        return
    for x in val:
        if not _is_int_strict(x) or x <= 0:
            errors.append(f"{ctx}.source_slides 包含非法页码: {x!r}")
        else:
            out_slides.add(x)


def _validate_exercise(ex: Any, ctx: str, workspace: Path, res: ValidationResult) -> None:
    if not isinstance(ex, dict):
        res.errors.append(f"{ctx}: 必须为 dict")
        return
    res.exercise_count += 1
    origin = ex.get("origin")
    if origin is None or str(origin).strip() not in VALID_EXERCISE_ORIGINS:
        res.errors.append(f"{ctx}.origin 必须为 {VALID_EXERCISE_ORIGINS} 之一，当前: {origin!r}")

    if ex.get("ref_only") is True:
        lbl = str(ex.get("title") or ex.get("number") or "").strip()
        if not lbl:
            res.errors.append(f"{ctx}: ref_only=true 时缺少非空 'title' 或 'number'")
    else:
        stem = str(ex.get("stem") or "").strip()
        if not stem:
            res.errors.append(f"{ctx}: 缺少非空题干字段 'stem'")
        ans = str(ex.get("answer") or "").strip()
        if not ans:
            res.errors.append(f"{ctx}: 缺少非空答案字段 'answer'")
        has_expl = any(
            str(ex.get(k) or "").strip()
            for k in ("explanation", "ppt_explanation", "supplement_explanation")
        )
        if not has_expl:
            res.errors.append(f"{ctx}: 缺少详细解析（explanation / ppt_explanation / supplement_explanation）")

    if "options" in ex and ex["options"] is not None:
        if not isinstance(ex["options"], list) or any(not isinstance(o, str) for o in ex["options"]):
            res.errors.append(f"{ctx}.options 必须为 list[str]")
    for b_key in ("ai_supplemented", "syllabus_named", "ref_only"):
        if b_key in ex and ex[b_key] is not None and not isinstance(ex[b_key], bool):
            res.errors.append(f"{ctx}.{b_key} 必须为 bool")
    if "source_slides" in ex:
        _collect_slides(ex.get("source_slides"), ctx, res.errors, res.covered_slides)

    rkp = ex.get("related_kp")
    if rkp is not None and rkp != "":
        if isinstance(rkp, str):
            if rkp.strip():
                res.related_kp_refs.append((ctx, rkp.strip()))
        elif isinstance(rkp, list) and all(isinstance(x, str) for x in rkp):
            for x in rkp:
                if x.strip():
                    res.related_kp_refs.append((ctx, x.strip()))
        else:
            res.errors.append(f"{ctx}.related_kp 必须为 str 或 list[str]")

    for f_idx, fig in enumerate(ex.get("figures") or []):
        if not isinstance(fig, dict):
            res.errors.append(f"{ctx}.figures[{f_idx}]: 必须为 dict")
            continue
        rel = str(fig.get("file") or "").replace("\\", "/").strip()
        verify_image_file(workspace, rel, f"{ctx}.figures[{f_idx}]", res.errors)
        if rel:
            res.used_figures.add(rel)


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
        else:
            errors.append(f"{rctx}: 必须为非空 str 或包含 'title' 的 dict")


def _validate_block(blk: Any, ctx: str, workspace: Path, res: ValidationResult) -> None:
    if not isinstance(blk, dict):
        res.errors.append(f"{ctx}: block 必须为 dict")
        return
    btype = str(blk.get("type") or "").strip().lower()
    if btype not in VALID_BLOCK_TYPES:
        res.errors.append(f"{ctx}.type 必须为 {VALID_BLOCK_TYPES} 之一，当前: {btype!r}")
        return

    if btype in (BlockType.DEFINITION.value, BlockType.MECHANISM.value, BlockType.EXAMPLE.value):
        content = blk.get("content")
        if isinstance(content, str):
            if not content.strip():
                res.errors.append(f"{ctx}.content 不能为空")
        elif isinstance(content, list):
            if not content or any(not isinstance(x, str) for x in content):
                res.errors.append(f"{ctx}.content 为 list 时须为非空 list[str]")
        else:
            res.errors.append(f"{ctx}.content 必须为 str 或 list[str]")

    elif btype == BlockType.STEPS.value:
        items = blk.get("items")
        if not isinstance(items, list) or not items:
            res.errors.append(f"{ctx}.items 必须为非空 list")
        else:
            for i, st in enumerate(items):
                if not isinstance(st, (str, dict)):
                    res.errors.append(f"{ctx}.items[{i}] 必须为 str 或 dict")

    elif btype in (BlockType.FORMULA.value, BlockType.PITFALL.value):
        items = blk.get("items")
        if not isinstance(items, list) or not items or any(not isinstance(x, str) or not x.strip() for x in items):
            res.errors.append(f"{ctx}.items 必须为非空 list[str]")

    elif btype == BlockType.CODE.value:
        if not isinstance(blk.get("code"), str) or not blk["code"].strip():
            res.errors.append(f"{ctx}.code 必须为非空 str")

    elif btype == BlockType.FIELDS.value:
        items = blk.get("items")
        if not isinstance(items, list) or not items or any(not isinstance(x, dict) for x in items):
            res.errors.append(f"{ctx}.items 必须为非空 list[dict]")

    elif btype == BlockType.TABLE.value:
        headers = blk.get("headers")
        rows = blk.get("rows")
        if not isinstance(headers, list) or not headers:
            res.errors.append(f"{ctx}.headers 必须为非空 list")
        if not isinstance(rows, list):
            res.errors.append(f"{ctx}.rows 必须为 list")

    elif btype == BlockType.CALLOUT.value:
        style = str(blk.get("style") or "exam").strip().lower()
        if style not in VALID_CALLOUT_STYLES:
            res.errors.append(f"{ctx}.style 必须为 {VALID_CALLOUT_STYLES} 之一，当前: {style!r}")
        content = blk.get("content")
        if isinstance(content, str):
            if not content.strip():
                res.errors.append(f"{ctx}.content 不能为空")
        elif isinstance(content, list):
            if not content or any(not isinstance(x, str) for x in content):
                res.errors.append(f"{ctx}.content 必须为非空 list[str]")
        else:
            res.errors.append(f"{ctx}.content 必须为 str 或 list[str]")

    elif btype == BlockType.FIGURE.value:
        kind = str(blk.get("kind") or "").strip().lower()
        if kind not in VALID_FIGURE_KINDS:
            res.errors.append(f"{ctx}.kind 必须为 {VALID_FIGURE_KINDS} 之一，当前: {kind!r}")
        rel = str(blk.get("file") or "").replace("\\", "/").strip()
        verify_image_file(workspace, rel, ctx, res.errors)
        if kind == "aux_image" and "非原图" not in str(blk.get("caption") or ""):
            res.errors.append(f"{ctx}: aux_image 的 caption 必须包含 '非原图'")
        if rel:
            res.used_figures.add(rel)

    elif btype == BlockType.SVG_DIAGRAM.value:
        res.svg_diagram_count += 1
        if blk.get("spec") is not None:
            for derr in validate_diagram_spec(blk["spec"]):
                res.errors.append(f"{ctx}.spec: {derr}")
        elif not (isinstance(blk.get("svg"), str) and "<svg" in blk["svg"]):
            res.errors.append(f"{ctx}: 必须提供有效 'spec' 或内联 '<svg>'")

    elif btype == BlockType.EXERCISE.value:
        _validate_exercise(blk.get("exercise"), f"{ctx}.exercise", workspace, res)

    elif btype == BlockType.EXERCISE_REF.value:
        _validate_exercise_refs(blk.get("refs"), f"{ctx}.refs", res.errors)


def validate_chapter_v5(
    data: Any,
    filename: str,
    workspace: Path,
    auto_migrate: bool = False,
) -> ValidationResult:
    """Validate a single v5 chapter JSON dict."""
    res = ValidationResult()
    if not isinstance(data, dict):
        res.errors.append(f"{filename}: 顶层 JSON 必须为 object/dict")
        return res

    if auto_migrate and data.get("schema_version") != SCHEMA_VERSION:
        data = migrate_v4_chapter_to_v5(data)

    if data.get("schema_version") != SCHEMA_VERSION:
        res.errors.append(
            f"{filename}: schema_version 必须为 {SCHEMA_VERSION}（当前: {data.get('schema_version')!r}）；旧版 v4 JSON 请先运行 migrate 或传 --auto-migrate"
        )

    for key in ("chapter_num", "chapter_title", "ppt_range", "sections"):
        if key not in data:
            res.errors.append(f"{filename}: 缺少必填顶层字段 '{key}'")

    if "chapter_num" in data and not _is_int_strict(data["chapter_num"]):
        res.errors.append(f"{filename}: chapter_num 必须为 int")

    if "total_slides" in data and data["total_slides"] is not None:
        if not _is_int_strict(data["total_slides"]) or data["total_slides"] <= 0:
            res.errors.append(f"{filename}.total_slides 必须为正整数，当前: {data['total_slides']!r}")

    if "excluded_slides" in data and data["excluded_slides"] is not None:
        es = data["excluded_slides"]
        if isinstance(es, dict):
            for k in es.keys():
                try:
                    if int(k) <= 0:
                        res.errors.append(f"{filename}.excluded_slides 页码须为正整数: {k!r}")
                except Exception:
                    res.errors.append(f"{filename}.excluded_slides 键必须为页码数字: {k!r}")
        elif isinstance(es, list):
            for x in es:
                if not _is_int_strict(x) or x <= 0:
                    res.errors.append(f"{filename}.excluded_slides 包含非法页码: {x!r}")
        else:
            res.errors.append(f"{filename}.excluded_slides 必须为 dict 或 list[int]")

    if isinstance(data.get("chapter_title"), str) and _RE_CHAPTER_PREFIX_WARN.match(data["chapter_title"]):
        res.warnings.append(f"{filename}: chapter_title 不应含 '第X章' 前缀: {data['chapter_title']!r}")

    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        res.errors.append(f"{filename}: sections 必须为非空列表")
    else:
        for s_idx, sec in enumerate(sections):
            s_ctx = f"{filename}.sections[{s_idx}]"
            if not isinstance(sec, dict):
                res.errors.append(f"{s_ctx}: 必须为 dict")
                continue
            for sk in ("sec_id", "sec_title"):
                val = sec.get(sk)
                if not isinstance(val, str) or not val.strip():
                    res.errors.append(f"{s_ctx}: 缺少非空字段 '{sk}'")
            sid = str(sec.get("sec_id") or "").strip()
            if sid:
                res.known_sec_ids.add(sid)
            lvl = sec.get("exam_level", "")
            if lvl is not None and (not isinstance(lvl, str) or lvl not in VALID_EXAM_LEVELS):
                res.errors.append(f"{s_ctx}.exam_level 非法: {lvl!r}")
            if "teacher_notes" in sec and sec["teacher_notes"] is not None:
                if not isinstance(sec["teacher_notes"], list) or any(not isinstance(x, str) for x in sec["teacher_notes"]):
                    res.errors.append(f"{s_ctx}.teacher_notes 必须为 list[str]")

            kps = sec.get("knowledge_points")
            if not isinstance(kps, list) or not kps:
                res.errors.append(f"{s_ctx}: knowledge_points 必须为非空列表")
                continue
            for k_idx, kp in enumerate(kps):
                k_ctx = f"{s_ctx}.knowledge_points[{k_idx}]"
                if not isinstance(kp, dict):
                    res.errors.append(f"{k_ctx}: 必须为 dict")
                    continue
                for kk in ("kp_id", "kp_title", "ppt_source"):
                    if not str(kp.get(kk) or "").strip():
                        res.errors.append(f"{k_ctx}: 缺少非空字段 '{kk}'")
                kid = str(kp.get("kp_id") or "").strip()
                if kid:
                    res.known_kp_ids.add(kid)
                klvl = kp.get("exam_level", "")
                if klvl is not None and (not isinstance(klvl, str) or klvl not in VALID_EXAM_LEVELS):
                    res.errors.append(f"{k_ctx}.exam_level 非法: {klvl!r}")
                if "source_slides" in kp:
                    _collect_slides(kp.get("source_slides"), k_ctx, res.errors, res.covered_slides)
                if "teacher_notes" in kp and kp["teacher_notes"] is not None:
                    if not isinstance(kp["teacher_notes"], list) or any(not isinstance(x, str) for x in kp["teacher_notes"]):
                        res.errors.append(f"{k_ctx}.teacher_notes 必须为 list[str]")

                blocks = kp.get("blocks")
                if not isinstance(blocks, list) or not blocks:
                    res.errors.append(f"{k_ctx}: blocks 必须为非空列表")
                else:
                    for b_idx, blk in enumerate(blocks):
                        _validate_block(blk, f"{k_ctx}.blocks[{b_idx}]", workspace, res)

            for ex_idx, sex in enumerate(sec.get("exercises") or []):
                _validate_exercise(sex, f"{s_ctx}.exercises[{ex_idx}]", workspace, res)
            _validate_exercise_refs(sec.get("exercise_refs"), f"{s_ctx}.exercise_refs", res.errors)

    for ex_idx, mex in enumerate(data.get("mock_exercises") or []):
        _validate_exercise(mex, f"{filename}.mock_exercises[{ex_idx}]", workspace, res)
    _validate_exercise_refs(data.get("exercise_refs"), f"{filename}.exercise_refs", res.errors)

    _scan_obj_strings(data, filename, res.errors, res.warnings, res)

    # Non-blocking emphasis density warnings
    if res.plain_chars >= 600:
        red_total = sum(res.red_counts.values())
        ul_total = sum(res.ul_counts.values())
        red_per_k = red_total * 1000.0 / max(1, res.plain_chars)
        if red_per_k > 1.5:
            res.warnings.append(f"{filename}: ==标红== 密度偏高 ({red_per_k:.2f}/千字, 共 {red_total} 处)")
        if red_total > 0 and ul_total > 0 and red_total > ul_total:
            res.warnings.append(f"{filename}: 标红({red_total})多于下划线({ul_total})，建议以下划线为主")
        for term, cnt in res.bold_counts.items():
            if cnt > 10:
                res.warnings.append(f"{filename}: **加粗** 重复过多: '{term}' ({cnt}次)")

    return res


def validate_course_config_v5(cfg: Any, known_refs: Optional[Set[str]] = None) -> Tuple[List[str], List[str]]:
    errors: List[str] = []
    warnings: List[str] = []
    if not isinstance(cfg, dict):
        return ["course_config.json 顶层必须为 dict"], []
    app = cfg.get("appendix")
    if app is not None:
        if not isinstance(app, dict):
            errors.append("course_config.appendix 必须为 dict")
            return errors, warnings
        syl = app.get("syllabus_outline") or []
        if not isinstance(syl, list):
            errors.append("course_config.appendix.syllabus_outline 必须为 list")
        else:
            for g_idx, grp in enumerate(syl):
                if not isinstance(grp, dict):
                    errors.append(f"syllabus_outline[{g_idx}] 必须为 dict")
                    continue
                for i_idx, item in enumerate(grp.get("items") or []):
                    if not isinstance(item, dict):
                        continue
                    for t_idx, tgt in enumerate(item.get("targets") or []):
                        if not isinstance(tgt, dict):
                            continue
                        ref = str(tgt.get("ref") or "").strip()
                        if ref and known_refs is not None and ref not in known_refs:
                            errors.append(
                                f"syllabus_outline[{g_idx}].items[{i_idx}].targets[{t_idx}]: 未找到对应章节/知识点 ref='{ref}'"
                            )
    return errors, warnings


def validate_chapters_batch(
    files: Sequence[Path],
    workspace: Path,
    auto_migrate: bool = False,
    config_path: Optional[Path] = None,
) -> Tuple[List[str], List[str], Dict[str, Any]]:
    """Validate multiple v5 chapter files together, resolving cross-chapter related_kp & syllabus targets."""
    all_errors: List[str] = []
    all_warnings: List[str] = []
    global_kp_ids: Set[str] = set()
    global_sec_ids: Set[str] = set()
    all_related_refs: List[Tuple[str, str]] = []
    total_exercises = 0
    total_svgs = 0

    for fp in files:
        if not fp.exists():
            all_errors.append(f"{fp}: 文件不存在")
            continue
        try:
            raw = json.loads(fp.read_text(encoding="utf-8"))
        except Exception as exc:
            all_errors.append(f"{fp.name}: JSON 解析失败 -> {exc}")
            continue
        res = validate_chapter_v5(raw, fp.name, workspace, auto_migrate=auto_migrate)
        all_errors.extend(res.errors)
        all_warnings.extend(res.warnings)
        global_kp_ids.update(res.known_kp_ids)
        global_sec_ids.update(res.known_sec_ids)
        all_related_refs.extend(res.related_kp_refs)
        total_exercises += res.exercise_count
        total_svgs += res.svg_diagram_count

    # Cross-chapter related_kp check (only when validating multiple files or when known KPs exist)
    if global_kp_ids:
        for ctx, ref_kp in all_related_refs:
            if ref_kp not in global_kp_ids:
                all_errors.append(f"{ctx}.related_kp='{ref_kp}': 未在当前已校验章节中找到对应 kp_id")

    if config_path and config_path.exists():
        try:
            cfg = json.loads(config_path.read_text(encoding="utf-8"))
            c_errs, c_warns = validate_course_config_v5(cfg, known_refs=global_kp_ids | global_sec_ids)
            all_errors.extend(c_errs)
            all_warnings.extend(c_warns)
        except Exception as exc:
            all_errors.append(f"{config_path.name}: JSON 解析失败 -> {exc}")

    summary = {
        "files_checked": len(files),
        "kp_count": len(global_kp_ids),
        "sec_count": len(global_sec_ids),
        "exercise_count": total_exercises,
        "svg_diagram_count": total_svgs,
        "error_count": len(all_errors),
        "warning_count": len(all_warnings),
    }
    return all_errors, all_warnings, summary


def atomic_write_json(path: Path, data: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + f".tmp.{os.getpid()}")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)
