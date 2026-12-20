"""Shared fixtures, synthetic media factories, and HTML/DOM audit helpers for starnote-notes tests."""

from __future__ import annotations

import importlib.util
import json
import os
import re
import subprocess
import sys
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import pymupdf as fitz
import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
V45_SKILL_DIR = PLUGIN_ROOT / "skills" / "ppt-to-starnote-notes"
V45_SCRIPTS_DIR = V45_SKILL_DIR / "scripts"
V50_SKILL_DIR = PLUGIN_ROOT / "skills" / "ppt-to-starnote-notes-v5"
V50_SCRIPTS_DIR = V50_SKILL_DIR / "scripts"
GLOBAL_RULES_DIR = Path.home() / ".gemini" / "config" / "rules"


# ---------------------------------------------------------------------------
# Module & CLI Helpers
# ---------------------------------------------------------------------------

def load_script_module(script_path: Path, module_name: str, extra_sys_path: Path | None = None):
    """Import a standalone script module cleanly with its scripts dir on sys.path."""
    if extra_sys_path is not None:
        sp = str(extra_sys_path)
        if sp not in sys.path:
            sys.path.insert(0, sp)
    sp_parent = str(script_path.parent)
    if sp_parent not in sys.path:
        sys.path.insert(0, sp_parent)
    spec = importlib.util.spec_from_file_location(module_name, str(script_path))
    assert spec is not None and spec.loader is not None, f"Cannot load {script_path}"
    mod = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = mod
    spec.loader.exec_module(mod)
    return mod


def run_cli(
    script: Path,
    args: list[str],
    cwd: Path | None = None,
    timeout: int = 120,
    extra_pythonpath: Path | None = None,
) -> subprocess.CompletedProcess[str]:
    """Run a Python CLI script with UTF-8 stdio and return CompletedProcess."""
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    if extra_pythonpath is not None:
        prev = env.get("PYTHONPATH", "")
        env["PYTHONPATH"] = str(extra_pythonpath) + (os.pathsep + prev if prev else "")
    return subprocess.run(
        [sys.executable, str(script), *args],
        cwd=str(cwd) if cwd else None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        env=env,
    )


# ---------------------------------------------------------------------------
# HTML Well-Formedness & DOM ID Audit Helper
# ---------------------------------------------------------------------------

_VOID_TAGS = frozenset(
    {
        "area", "base", "br", "col", "embed", "hr", "img", "input",
        "link", "meta", "param", "source", "track", "wbr",
    }
)
_RAW_TEXT_TAGS = frozenset({"script", "style"})
_CSS_SAFE_ID_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_:\-\.]*$")


class HTMLAuditResult:
    def __init__(self) -> None:
        self.ids: list[str] = []
        self.duplicate_ids: list[str] = []
        self.unsafe_ids: list[str] = []
        self.internal_hrefs: list[str] = []
        self.broken_anchors: list[str] = []
        self.tag_errors: list[str] = []


def audit_html(html_text: str) -> HTMLAuditResult:
    """Parse HTML and audit tag nesting, unique CSS-safe DOM IDs, and internal anchor targets."""
    result = HTMLAuditResult()
    seen_ids: set[str] = set()
    stack: list[str] = []
    in_raw: str | None = None
    in_svg_depth = 0

    class _Parser(HTMLParser):
        def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
            nonlocal in_raw, in_svg_depth
            t = tag.lower()
            if in_raw is not None:
                return
            attr_dict = dict(attrs)
            dom_id = attr_dict.get("id")
            if dom_id is not None:
                result.ids.append(dom_id)
                if dom_id in seen_ids:
                    result.duplicate_ids.append(dom_id)
                seen_ids.add(dom_id)
                if not _CSS_SAFE_ID_RE.match(dom_id):
                    result.unsafe_ids.append(dom_id)
            href = attr_dict.get("href")
            if href and href.startswith("#") and len(href) > 1:
                result.internal_hrefs.append(href[1:])
            if t == "svg":
                in_svg_depth += 1
            if t in _RAW_TEXT_TAGS:
                in_raw = t
                stack.append(t)
            elif t not in _VOID_TAGS and in_svg_depth == 0:
                stack.append(t)

        def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
            if in_raw is not None:
                return
            attr_dict = dict(attrs)
            dom_id = attr_dict.get("id")
            if dom_id is not None:
                result.ids.append(dom_id)
                if dom_id in seen_ids:
                    result.duplicate_ids.append(dom_id)
                seen_ids.add(dom_id)
                if not _CSS_SAFE_ID_RE.match(dom_id):
                    result.unsafe_ids.append(dom_id)

        def handle_endtag(self, tag: str) -> None:
            nonlocal in_raw, in_svg_depth
            t = tag.lower()
            if in_raw is not None:
                if t == in_raw:
                    in_raw = None
                    if stack and stack[-1] == t:
                        stack.pop()
                return
            if t == "svg" and in_svg_depth > 0:
                in_svg_depth -= 1
                return
            if in_svg_depth > 0 or t in _VOID_TAGS:
                return
            if not stack:
                result.tag_errors.append(f"Unexpected closing </{t}> with empty stack")
                return
            if stack[-1] == t:
                stack.pop()
            else:
                result.tag_errors.append(f"Mismatched closing </{t}>, expected </{stack[-1]}>")
                if t in stack:
                    while stack and stack[-1] != t:
                        stack.pop()
                    if stack:
                        stack.pop()

    parser = _Parser(convert_charrefs=False)
    parser.feed(html_text)
    parser.close()
    if stack:
        result.tag_errors.append(f"Unclosed tags at EOF: {stack[:10]}")
    id_set = set(result.ids)
    for target in result.internal_hrefs:
        if target not in id_set:
            result.broken_anchors.append(target)
    return result


# ---------------------------------------------------------------------------
# Synthetic Image / PDF / PPTX Factories
# ---------------------------------------------------------------------------

def make_sample_png(
    path: Path,
    width: int = 360,
    height: int = 220,
    seed_offset: int = 0,
) -> Path:
    """Create a rich colorful diagram PNG (passes color complexity & size filters)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (width, height), (245, 250, 247))
    draw = ImageDraw.Draw(img)
    # Draw colorful boxes, gradient bars, and connecting arrows
    for i in range(6):
        x0 = 12 + i * (width // 7)
        y0 = 20 + ((i * 19 + seed_offset) % 45)
        x1 = min(width - 12, x0 + 48)
        y1 = min(height - 20, y0 + 95)
        color = (
            (35 + i * 37 + seed_offset) % 240,
            (90 + i * 29 + seed_offset * 3) % 240,
            (60 + i * 43 + seed_offset * 5) % 240,
        )
        draw.rectangle([x0, y0, x1, y1], fill=color, outline=(20, 50, 35), width=2)
    for x in range(10, width - 10, 4):
        c = ((x * 3 + seed_offset) % 255, (x * 5 + 80) % 255, (200 - x % 180))
        draw.line([(x, height - 35), (x, height - 10)], fill=c, width=2)
    draw.ellipse([width // 3, 18, width // 3 + 70, 88], fill=(215, 75, 65), outline=(30, 30, 30), width=2)
    img.save(path, format="PNG")
    return path


def make_small_logo_png(path: Path) -> Path:
    """Create a tiny corner watermark/logo PNG."""
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (48, 36), (20, 90, 55))
    draw = ImageDraw.Draw(img)
    draw.rectangle([4, 4, 43, 31], fill=(235, 195, 50), outline=(255, 255, 255), width=2)
    img.save(path, format="PNG")
    return path


def make_rotated_pdf(path: Path, tmp_dir: Path) -> Path:
    """Generate a 3-page PDF with /Rotate 90, 180, 270 and embedded rich images."""
    path.parent.mkdir(parents=True, exist_ok=True)
    img_path = make_sample_png(tmp_dir / "rot_diagram.png", width=340, height=220, seed_offset=11)
    doc = fitz.open()
    for idx, rot in enumerate((90, 180, 270), start=1):
        page = doc.new_page(width=720, height=540)
        page.insert_text((60, 60), f"Rotated Slide {idx} (rot={rot})", fontsize=22)
        page.insert_text((60, 100), f"Core principle on rotated page {rot} degrees.", fontsize=13)
        page.insert_image(fitz.Rect(140, 140, 580, 440), filename=str(img_path))
        page.set_rotation(rot)
    doc.save(str(path))
    doc.close()
    return path


def make_animated_pdf(path: Path, tmp_dir: Path) -> Path:
    """Generate a 4-slide animated build sharing the same central image xref + corner logo xref."""
    path.parent.mkdir(parents=True, exist_ok=True)
    central_png = make_sample_png(tmp_dir / "anim_central.png", width=420, height=260, seed_offset=23)
    logo_png = make_small_logo_png(tmp_dir / "anim_logo.png")
    doc = fitz.open()
    central_xref = 0
    logo_xref = 0
    bullets = [
        "1. Parse lexical tokens cleanly",
        "2. Build abstract syntax tree",
        "3. Run semantic type checking",
        "4. Emit optimized target bytecode",
    ]
    headers = [
        "Compiler   Design  Course",
        "Compiler Design Course",
        "Compiler  Design   Course",
        "Compiler Design Course",
    ]
    for i in range(4):
        page = doc.new_page(width=720, height=540)
        # Repeated header with varying internal whitespace
        page.insert_text((40, 26), headers[i], fontsize=10)
        # Slide title
        page.insert_text((40, 66), "Compilation Pipeline Overview", fontsize=22)
        # Incremental bullet build
        y = 105
        for b in bullets[: i + 1]:
            page.insert_text((48, y), b, fontsize=13)
            y += 22
        # Shared central diagram xref (large, central, identical bbox)
        central_rect = fitz.Rect(150, 210, 570, 470)
        if central_xref == 0:
            central_xref = page.insert_image(central_rect, filename=str(central_png))
        else:
            page.insert_image(central_rect, xref=central_xref)
        # Shared tiny top-right corner logo xref
        logo_rect = fitz.Rect(658, 10, 708, 44)
        if logo_xref == 0:
            logo_xref = page.insert_image(logo_rect, filename=str(logo_png))
        else:
            page.insert_image(logo_rect, xref=logo_xref)
        # Slide number footer
        page.insert_text((650, 520), f"{i + 1}/4", fontsize=10)
    doc.save(str(path))
    doc.close()
    return path


def make_underlined_paragraph_pdf(path: Path) -> Path:
    """Generate a PDF with 1.15x tight line-spaced multi-line paragraph + line & filled-rect underlines."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    page = doc.new_page(width=720, height=540)
    page.insert_text((50, 55), "Underline Detection Test", fontsize=22)

    fs = 14.0
    line_step = round(fs * 1.15, 2)  # 16.1pt tight spacing
    y1 = 120.0
    y2 = y1 + line_step
    y3 = y2 + line_step

    # Line 1: underline under "KeyTheorem" via vector line segment
    page.insert_text((50, y1), "First line introduces ", fontsize=fs)
    page.insert_text((200, y1), "KeyTheorem", fontsize=fs)
    page.insert_text((295, y1), " in tight paragraph.", fontsize=fs)
    shape = page.new_shape()
    shape.draw_line(fitz.Point(198, y1 + 2.2), fitz.Point(285, y1 + 2.2))
    shape.finish(color=(0.1, 0.1, 0.1), width=1.0)
    shape.commit()

    # Line 2: immediate next line at 1.15x spacing (no underline)
    page.insert_text((50, y2), "Second line sits tightly at 1.15x spacing below line one.", fontsize=fs)

    # Line 3: filled thin rect ("re") underline under "FilledTarget"
    page.insert_text((50, y3), "Third line highlights ", fontsize=fs)
    page.insert_text((200, y3), "FilledTarget", fontsize=fs)
    page.insert_text((295, y3), " with a filled rect.", fontsize=fs)
    shape2 = page.new_shape()
    shape2.draw_rect(fitz.Rect(198, y3 + 1.5, 285, y3 + 2.9))
    shape2.finish(color=None, fill=(0.15, 0.15, 0.15))
    shape2.commit()

    doc.save(str(path))
    doc.close()
    return path


def make_widescreen_pdf(path: Path) -> Path:
    """Generate a widescreen 1920x1080 pt slide deck."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    page = doc.new_page(width=1920, height=1080)
    page.insert_text((100, 140), "Widescreen 1080p Lecture Title", fontsize=56)
    page.insert_text((100, 260), "Body paragraph at 28pt should not be misclassified as title.", fontsize=28)
    page.insert_text((100, 320), "Second body bullet at 28pt on high-pt widescreen canvas.", fontsize=28)
    doc.save(str(path))
    doc.close()
    return path


def make_oversized_pdf(path: Path, num_pages: int = 75) -> Path:
    """Generate an oversized single PDF (default 75 pages) to trigger intra-PDF sharding."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    for p in range(1, num_pages + 1):
        page = doc.new_page(width=720, height=540)
        page.insert_text((50, 60), f"Chapter 1 Topic {p}", fontsize=20)
        page.insert_text((50, 110), f"Detailed concept explanation for slide page {p} of {num_pages}.", fontsize=13)
        page.insert_text((50, 140), f"Key formula value: F({p}) = {p * 2 + 1}", fontsize=13)
    doc.save(str(path))
    doc.close()
    return path


def make_vector_diagram_pdf(path: Path) -> Path:
    """Generate a PDF slide with header, left body text column, and right clustered vector diagram."""
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    page = doc.new_page(width=720, height=540)
    page.insert_text((40, 48), "System Architecture & Vector Clustering", fontsize=22)
    # Left text column
    for idx in range(6):
        page.insert_text(
            (40, 100 + idx * 32),
            f"Bullet {idx + 1}: Left text column describing component {idx + 1}.",
            fontsize=12,
        )
    # Right vector diagram cluster: 3 boxes + connecting lines + circle
    shape = page.new_shape()
    boxes = [
        fitz.Rect(390, 110, 520, 170),
        fitz.Rect(560, 110, 680, 170),
        fitz.Rect(470, 260, 610, 330),
        fitz.Rect(470, 380, 610, 445),
    ]
    for bx in boxes:
        shape.draw_rect(bx)
    shape.draw_line(fitz.Point(520, 140), fitz.Point(560, 140))
    shape.draw_line(fitz.Point(455, 170), fitz.Point(520, 260))
    shape.draw_line(fitz.Point(620, 170), fitz.Point(560, 260))
    shape.draw_line(fitz.Point(540, 330), fitz.Point(540, 380))
    shape.draw_circle(fitz.Point(425, 360), 26)
    shape.finish(color=(0.1, 0.35, 0.2), fill=(0.9, 0.96, 0.92), width=1.8)
    shape.commit()
    page.insert_text((415, 145), "Input", fontsize=12)
    page.insert_text((590, 145), "Cache", fontsize=12)
    page.insert_text((505, 300), "Engine", fontsize=12)
    page.insert_text((505, 418), "Output", fontsize=12)
    doc.save(str(path))
    doc.close()
    return path


def make_synthetic_pptx(path: Path, tmp_dir: Path) -> Path:
    """Generate a .pptx with speaker notes, bold/red/underline runs, native table, PNG, and LaTeX math."""
    path.parent.mkdir(parents=True, exist_ok=True)
    png_path = make_sample_png(tmp_dir / "pptx_embed.png", width=320, height=200, seed_offset=41)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: Title + styled runs (bold, red, underline) + speaker notes
    slide1 = prs.slides.add_slide(prs.slide_layouts[1])
    slide1.shapes.title.text = "第一章 核心概念与重点标记"
    tf = slide1.placeholders[1].text_frame
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = "普通文本，"
    r1.font.size = Pt(18)

    r2 = p.add_run()
    r2.text = "下划线概念"
    r2.font.underline = True
    r2.font.size = Pt(18)

    r3 = p.add_run()
    r3.text = "，以及"
    r3.font.size = Pt(18)

    r4 = p.add_run()
    r4.text = "粗体术语"
    r4.font.bold = True
    r4.font.size = Pt(18)

    r5 = p.add_run()
    r5.text = "与"
    r5.font.size = Pt(18)

    r6 = p.add_run()
    r6.text = "标红必考点"
    r6.font.color.rgb = RGBColor(0xD9, 0x2B, 0x2B)
    r6.font.size = Pt(18)

    notes1 = slide1.notes_slide.notes_text_frame
    notes1.text = "老师口头补充：此处为期末必考大题，务必区分时间复杂度与空间复杂度。"

    # Slide 2: Native table + embedded PNG + speaker notes
    slide2 = prs.slides.add_slide(prs.slide_layouts[5])
    slide2.shapes.title.text = "算法复杂度对比表与示意图"
    tbl_shape = slide2.shapes.add_table(3, 3, Inches(0.6), Inches(1.4), Inches(6.0), Inches(2.5))
    table = tbl_shape.table
    headers = ["算法", "平均时间", "最坏时间"]
    rows = [
        ["快速排序", "O(n log n)", "O(n^2)"],
        ["归并排序", "O(n log n)", "O(n log n)"],
    ]
    for c, h in enumerate(headers):
        table.cell(0, c).text = h
    for r_idx, r_vals in enumerate(rows, start=1):
        for c, val in enumerate(r_vals):
            table.cell(r_idx, c).text = val

    slide2.shapes.add_picture(str(png_path), Inches(7.2), Inches(1.5), width=Inches(5.2))
    slide2.notes_slide.notes_text_frame.text = "表格重点：归并排序稳定，快排不稳定。"

    # Slide 3: LaTeX math + code expressions
    slide3 = prs.slides.add_slide(prs.slide_layouts[1])
    slide3.shapes.title.text = "数学公式与边界代码"
    tf3 = slide3.placeholders[1].text_frame
    tf3.paragraphs[0].text = "能量方程 $E = mc^2$，收敛判据 $$\\sum_{i=1}^{n} \\frac{1}{i^2} = \\frac{\\pi^2}{6}$$"
    p3_2 = tf3.add_paragraph()
    p3_2.text = "边界表达式：++obj.val，ptr->cnt++，a==b，2**3，x < 10 且 y > 5，vector<int>"
    slide3.notes_slide.notes_text_frame.text = "注意公式推导步骤，勿遗漏求和下界。"

    prs.save(str(path))
    return path


def make_boundary_v4_workspace(tmp_path: Path) -> dict[str, Any]:
    """Create a complete v4 workspace exercising all schema, rich-text, anchor, and cross-chapter edge cases."""
    ws = tmp_path / "v4_course_ws"
    meta_dir = ws / "_meta"
    chapters_dir = ws / "chapters"
    assets_dir = ws / "assets" / "ch01"
    meta_dir.mkdir(parents=True, exist_ok=True)
    chapters_dir.mkdir(parents=True, exist_ok=True)
    assets_dir.mkdir(parents=True, exist_ok=True)

    orig_img = make_sample_png(assets_dir / "fig_orig_01.png", width=360, height=220, seed_offset=7)
    aux_img = make_sample_png(assets_dir / "fig_aux_01.png", width=360, height=220, seed_offset=17)

    rel_orig = orig_img.relative_to(ws).as_posix()
    rel_aux = aux_img.relative_to(ws).as_posix()

    course_config = {
        "course_name": "测试课程：数据结构与系统原理",
        "subtitle": "精选配图 · 重点高亮 · 自动化回归测试",
        "out_prefix": "TestCourse",
        "author": "QA Test Suite",
        "appendix": {
            "title": "复习大纲专题（含页码索引与快跳）",
            "intro": "测试跨章目标引用与页码回填。",
            "syllabus_outline": [
                {
                    "chapter": "第 1 章 基础概念与边界表达式",
                    "items": [
                        {
                            "num": "1",
                            "text": "指针与自增边界：掌握 ++obj.val 与 vector<int>",
                            "targets": [{"ref": "1.1.1", "label": "1.1.1"}],
                        },
                        {
                            "num": "2",
                            "text": "协议字段与案例易错点",
                            "targets": [{"ref": "1.1.2", "label": "1.1.2"}],
                        },
                    ],
                },
                {
                    "chapter": "第 2 章 跨章综合与调度",
                    "items": [
                        {
                            "num": "1",
                            "text": "时间片轮转调度策略",
                            "targets": [{"ref": "2.1.1", "label": "2.1.1"}],
                        }
                    ],
                },
            ],
            "checklist": [],
            "comparisons": [],
            "commands": [],
            "terms": [],
        },
    }
    (meta_dir / "course_config.json").write_text(
        json.dumps(course_config, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    ch01 = {
        "chapter_num": 1,
        "chapter_title": "基础概念与边界表达式",
        "ppt_range": "01_基础概念（共4页）",
        "total_slides": 4,
        "terms": [],
        "formulas": [],
        "comparisons": [],
        "sections": [
            {
                "sec_id": "1.1",
                "sec_title": "运算符与泛型边界",
                "exam_level": "core",
                "source_slides": [1, 2],
                "knowledge_points": [
                    {
                        "kp_id": "1.1.1",
                        "kp_title": "自增、比较与战略术语",
                        "ppt_source": "L1-1 P1",
                        "exam_level": "core",
                        "source_slides": [1],
                        "definition": (
                            "在 C++ 中常见 ++obj.val、ptr->cnt++、++i++ 与 a==b、2**3；"
                            "同时注意条件 x < 10 且 y > 5 及泛型 vector<int>。"
                            "这是整体战略。也是核心方略。并非缩略。同时突出 **++核心++** 概念。"
                        ),
                        "mechanism": [
                            "（1）先求值左端表达式并校验合法性；",
                            "（2）再更新对象状态避免未定义行为；",
                            "1、区分前置与后置自增返回值差异；",
                            "① 检查边界条件与类型推导。",
                        ],
                        "code": "# include <stdio.h>\nint main() {\n    int x = 0;\n    ++x;\n    return x;\n}",
                        "formulas": ["T(n) = O(n log n)"],
                        "original_images": [
                            {
                                "file": rel_orig,
                                "caption": "图1.1 核心架构示意",
                                "source": "L1-1 P1",
                                "after": "definition",
                            }
                        ],
                        "aux_figures": [
                            {
                                "file": rel_aux,
                                "caption": "非原图 · 执行流程梳理",
                                "after": "mechanism",
                            }
                        ],
                        "exercises": [
                            {
                                "id": "ex-ch01-01",
                                "number": "例1.1",
                                "type": "【原题·例题】简答题",
                                "ppt_source": "L1-1 P1",
                                "source_slides": [1],
                                "related_kp": ["1.1.1"],
                                "stem": "判断 ++obj.val 与 vector<int> 的合法性。",
                                "answer": "++obj.val 合法，前提是 obj.val 为可修改左值。",
                                "explanation": "前置自增返回左值引用，vector<int> 为标准模板实例化。",
                            }
                        ],
                        "exercise_refs": [
                            {
                                "title": "教材习题 1-3",
                                "source": "教材 P28",
                                "note": "见PPT第1页课后自查提示",
                            }
                        ],
                    },
                    {
                        "kp_id": "1.1.2",
                        "kp_title": "仅含 fields 的知识点",
                        "ppt_source": "L1-1 P2",
                        "exam_level": "exam",
                        "source_slides": [2],
                        "fields": [
                            {"name": "version", "size_or_type": "4 bit", "meaning": "协议版本号"},
                            {"name": "flags", "size_or_type": "3 bit", "meaning": "控制标志位，用于++分片控制++"},
                        ],
                    },
                ],
            },
            {
                "sec_id": "1.2",
                "sec_title": "案例与易错点",
                "exam_level": "exam",
                "source_slides": [3, 4],
                "knowledge_points": [
                    {
                        "kp_id": "1.2.1",
                        "kp_title": "仅含 examples 的知识点",
                        "ppt_source": "L1-1 P3",
                        "exam_level": "exam",
                        "source_slides": [3],
                        "examples": [
                            "例：当 x < 10 且 y > 5 时进入快路径，返回值固定为 ==0==。"
                        ],
                    },
                    {
                        "kp_id": "1.2.2",
                        "kp_title": "仅含 pitfalls 的知识点",
                        "ppt_source": "L1-1 P4",
                        "exam_level": "",
                        "source_slides": [4],
                        "pitfalls": [
                            "误区：把 a==b 误写成赋值 a=b，或在同一表达式混用多次自增导致未定义行为。"
                        ],
                    },
                ],
            },
        ],
        "mock_exercises": [
            {
                "id": "ex-ch01-mock-01",
                "number": "1",
                "type": "【原题·题库】简答题",
                "ppt_source": "L1-1 P2",
                "source_slides": [2],
                "related_kp": ["1.1.1", "1.1.2"],
                "stem": "给定 vector<int> v，说明 ++v[0] 的作用。",
                "answer": "将首元素加 1 并返回其引用。",
                "explanation": "下标运算符返回元素左值引用。",
            },
            {
                "id": "ex-ch01-ref-02",
                "number": "参考题1.2",
                "title": "参考题1.2（自增求值顺序对比）",
                "type": "【原题·大纲点名】参考题",
                "ref_only": True,
                "ppt_source": "L1-1 P4",
                "source_slides": [4],
                "related_kp": ["1.2.2"],
            },
        ],
        "exercises": [],
        "uncertainties": [
            {
                "location": "L1-1 P4",
                "issue": "页脚公式字号模糊",
                "note": "见PPT第4页脚注（人工复核备注，不应触发正文禁用词报错）。",
            }
        ],
    }

    ch02 = {
        "chapter_num": 2,
        "chapter_title": "跨章综合与调度",
        "ppt_range": "02_系统调度（共2页）",
        "total_slides": 2,
        "terms": [],
        "formulas": [],
        "comparisons": [],
        "sections": [
            {
                "sec_id": "2.1",
                "sec_title": "调度核心策略",
                "exam_level": "core",
                "source_slides": [1, 2],
                "knowledge_points": [
                    {
                        "kp_id": "2.1.1",
                        "kp_title": "时间片轮转调度",
                        "ppt_source": "L2-1 P1-P2",
                        "exam_level": "core",
                        "source_slides": [1, 2],
                        "definition": "时间片轮转（RR）按++固定时间片++依次分配 CPU，防止长任务饥饿。",
                        "mechanism": [
                            "时间片过大退化为先来先服务（FCFS）。",
                            "时间片过小导致上下文切换开销剧增。",
                        ],
                    }
                ],
            }
        ],
        "mock_exercises": [
            {
                "id": "ex-ch02-mock-01",
                "number": "1",
                "type": "【模拟题·跨章综合】设计题",
                "ppt_source": "考点定位 1.1.1 / 2.1.1",
                "source_slides": [2],
                "related_kp": ["1.1.1", "2.1.1"],
                "stem": "结合第一章容器与本章调度，设计就绪队列的数据结构。",
                "answer": "使用循环队列或双向链表实现 O(1) 入队与出队。",
                "explanation": "跨章综合题同时关联 1.1.1 与 2.1.1。",
            }
        ],
        "exercises": [],
        "uncertainties": [],
    }

    (chapters_dir / "ch01.json").write_text(
        json.dumps(ch01, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (chapters_dir / "ch02.json").write_text(
        json.dumps(ch02, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    return {
        "workspace": ws,
        "meta_dir": meta_dir,
        "chapters_dir": chapters_dir,
        "assets_dir": assets_dir,
        "orig_img": rel_orig,
        "aux_img": rel_aux,
        "ch01_path": chapters_dir / "ch01.json",
        "ch02_path": chapters_dir / "ch02.json",
        "config_path": meta_dir / "course_config.json",
    }


# ---------------------------------------------------------------------------
# Pytest Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture
def sample_png(tmp_path: Path) -> Path:
    return make_sample_png(tmp_path / "sample.png")


@pytest.fixture
def rotated_pdf(tmp_path: Path) -> Path:
    return make_rotated_pdf(tmp_path / "rotated.pdf", tmp_path)


@pytest.fixture
def animated_pdf(tmp_path: Path) -> Path:
    return make_animated_pdf(tmp_path / "animated.pdf", tmp_path)


@pytest.fixture
def underlined_pdf(tmp_path: Path) -> Path:
    return make_underlined_paragraph_pdf(tmp_path / "underlined.pdf")


@pytest.fixture
def widescreen_pdf(tmp_path: Path) -> Path:
    return make_widescreen_pdf(tmp_path / "widescreen.pdf")


@pytest.fixture
def oversized_pdf(tmp_path: Path) -> Path:
    return make_oversized_pdf(tmp_path / "oversized_75p.pdf", num_pages=75)


@pytest.fixture
def vector_diagram_pdf(tmp_path: Path) -> Path:
    return make_vector_diagram_pdf(tmp_path / "vector_diagram.pdf")


@pytest.fixture
def synthetic_pptx(tmp_path: Path) -> Path:
    return make_synthetic_pptx(tmp_path / "lecture_01.pptx", tmp_path)


@pytest.fixture
def boundary_v4_ws(tmp_path: Path) -> dict[str, Any]:
    return make_boundary_v4_workspace(tmp_path)
