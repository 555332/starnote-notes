#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Shared schema constants, validation patterns, and slide-caption helpers for
ppt-to-starnote-notes v4.5.
"""

from __future__ import annotations

import re
from typing import Any, Dict, List, Tuple

from .rich_text import strip_rich_markup

REQUIRED_TOP_KEYS: Tuple[str, ...] = (
    "chapter_num",
    "chapter_title",
    "ppt_range",
    "sections",
    "terms",
    "formulas",
    "comparisons",
    "uncertainties",
)

OPTIONAL_LIST_TOP_KEYS: Tuple[str, ...] = (
    "learning_objectives",
    "key_points_and_pitfalls",
    "coverage_table",
    "image_table",
    "aux_table",
    "protocols",
    "mechanisms",
    "exercises",
    "mock_exercises",
    "exercise_refs",
)

KP_BODY_FIELDS: Tuple[str, ...] = (
    "definition",
    "mechanism",
    "steps",
    "blocks",
    "tables",
    "formulas",
    "code",
    "fields",
    "examples",
    "pitfalls",
    "callouts",
    "exercises",
    "exercise_refs",
)

VALID_EXAM_LEVELS: Tuple[str, ...] = ("", "core", "exam")
VALID_CALLOUT_STYLES: Tuple[str, ...] = ("exam", "tip", "warn", "note")

NON_CHAPTER_JSON_NAMES = frozenset({
    "course_config.json",
    "build_state.json",
    "manifest.json",
    "inventory_summary.json",
    "extracted_assets_manifest.json",
})

DEFAULT_SIX_DIM_INDEX: List[Dict[str, Any]] = [
    {"label": "一、核心概念与定义", "keywords": ["概念", "定义", "特征", "模型", "体系", "基本"]},
    {"label": "二、关键原理与机制", "keywords": ["原理", "机制", "过程", "流程", "算法", "控制", "调度", "协议"]},
    {"label": "三、公式与定量计算", "keywords": ["公式", "计算", "效率", "速率", "概率", "时延", "吞吐", "开销"]},
    {"label": "四、重要对比与辨析", "keywords": ["对比", "区别", "比较", "异同", "优缺点", "适用"]},
    {"label": "五、典型例题与案例", "keywords": ["例题", "案例", "实例", "推导", "演示"]},
    {"label": "六、易错点与高频考点", "keywords": ["易错", "陷阱", "注意", "混淆", "考点", "高频"]},
]

# Valid Chinese characters that naturally precede `略` in real words (战略/方略/缩略/策略/省略/忽略/简略/粗略/大略/概略...)
_SAFE_LUE_PREFIX = "策省忽简粗大概战方缩谋侵领胆才经要史节约韬宏雄奇政军详"

MARKDOWN_FORBIDDEN_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    (
        "Markdown标题前缀 (###/##/#)",
        re.compile(r"(?:^|\n)\s*(?:#{2,6}\s+|#\s+(?!(?:include|define|ifdef|ifndef|endif|pragma|undef|elif|else|if|error|line)\b))"),
    ),
    ("Markdown代码围栏 (```)", re.compile(r"```")),
    ("Markdown表格分隔线 (|---|)", re.compile(r"\|\s*:?-{2,}:?\s*\|")),
    ("Markdown行内反引号 (`...`)", re.compile(r"`[^`\n]+`")),
]

LAZY_FORBIDDEN_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("偷懒占位词 (见PPT/详见PPT/见原课件)", re.compile(r"(?:详见|见)\s*(?:原)?(?:PPT|课件|幻灯片)")),
    ("偷懒占位词 (同上)", re.compile(r"(?:^|[，。；：\s])同上(?:$|[，。；：\s])")),
    ("偷懒省略号 (……略 / ...略)", re.compile(r"(?:…{2,}|\.{3,})\s*略")),
    ("独立偷懒词 (略。)", re.compile(rf"(?<![{_SAFE_LUE_PREFIX}])略[。．.]")),
    ("尾部独立偷懒词 (略)", re.compile(rf"(?:^|[，、；：\s])(?<![{_SAFE_LUE_PREFIX}])略\s*$")),
]

FORBIDDEN_PATTERNS: List[Tuple[str, re.Pattern[str]]] = MARKDOWN_FORBIDDEN_PATTERNS + LAZY_FORBIDDEN_PATTERNS

# Lazy placeholder patterns checked inside `code` blocks (without false-positiving `# include` or `// 策略。`)
CODE_FORBIDDEN_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("代码中偷懒占位词 (见PPT/见课件)", re.compile(r"(?:详见|见)\s*(?:原)?(?:PPT|课件|幻灯片)")),
    ("代码中偷懒省略号 (……略 / ...略)", re.compile(r"(?:…{2,}|\.{3,})\s*略")),
    (
        "代码中偷懒注释 (// 略。 / # 略。)",
        re.compile(
            rf"(?://|#|/\*|--)\s*(?:此处)?(?:代码|实现|细节|内容|其余|过程)?\s*(?<![{_SAFE_LUE_PREFIX}])略(?:[。．.]|\s*$|\s*\*/)",
            re.MULTILINE,
        ),
    ),
    (
        "代码中偷懒注释 (// 同上)",
        re.compile(r"(?:^|\n)\s*(?://|#|/\*|--)\s*同上(?:\s|$|\*/)"),
    ),
]

BOILERPLATE_WARNING_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("套话标记 (【图表 / 图示文字化】)", re.compile(r"【\s*(?:图表\s*/\s*图示|图表|图示)文字化\s*】")),
    ("套话标记 (【与前后知识联系】)", re.compile(r"【\s*与前后知识联系\s*】")),
]

EXERCISE_ORIGIN_TAG_RE = re.compile(r"【\s*(?:原题|模拟题)")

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
    cap = strip_rich_markup(oimg.get("caption", "") or "")
    src = str(oimg.get("source", "") or "").strip()
    if cap and src and src not in cap:
        return f"原图：{cap}（{src}）"
    return f"原图：{cap or src or '课件图示'}"
