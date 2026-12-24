"""Property-based fuzz tests, historical bug regressions, and interleaved code-layout tests."""

from __future__ import annotations

import copy
import json
import random
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as xml_escape

import pymupdf as fitz
import pytest
from PIL import Image

from conftest import (
    SCRIPTS_DIR,
    audit_html,
    load_script_module,
    make_animated_pdf,
    make_rotated_pdf,
    make_sample_png,
    make_synthetic_pptx,
    make_underlined_paragraph_pdf,
    make_vector_diagram_pdf,
)

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from _core import docx_export, pdf_outline, rich_text, state_io, svg_diagrams, web_render, web_template  # noqa: E402
from _core.pptx_native import extract_pptx, format_pptx_shard_text  # noqa: E402

PREP_SCRIPT = SCRIPTS_DIR / "prep_slides.py"
VALIDATOR_SCRIPT = SCRIPTS_DIR / "schema_validator.py"
COMPILER_SCRIPT = SCRIPTS_DIR / "doc_compiler.py"

_STRICT_CSS_ID_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_-]*$")


@pytest.fixture
def prep_mod():
    return load_script_module(PREP_SCRIPT, "qa_prep_slides", extra_sys_path=SCRIPTS_DIR)


@pytest.fixture
def val_mod():
    return load_script_module(VALIDATOR_SCRIPT, "qa_schema_validator", extra_sys_path=SCRIPTS_DIR)


@pytest.fixture
def cmp_mod():
    return load_script_module(COMPILER_SCRIPT, "qa_doc_compiler", extra_sys_path=SCRIPTS_DIR)


def _base_chapter_doc(kp: dict[str, Any], chapter_num: int = 1) -> dict[str, Any]:
    return {
        "chapter_num": chapter_num,
        "chapter_title": "回归与交错布局测试",
        "ppt_range": "01_test.pdf（共1页）",
        "total_slides": 1,
        "terms": [],
        "formulas": [],
        "comparisons": [],
        "uncertainties": [],
        "sections": [
            {
                "sec_id": f"{chapter_num}.1",
                "sec_title": "核心机制与代码",
                "exam_level": "core",
                "source_slides": [1],
                "knowledge_points": [kp],
            }
        ],
    }


def _default_cfg() -> dict[str, Any]:
    return {
        "course_name": "QA回归课程",
        "subtitle": "属性测试 · 历史回归 · 交错布局",
        "out_prefix": "QARegression",
        "author": "tests-qa",
        "appendix": {},
    }


def _empty_summaries(chapters: list[dict[str, Any]]) -> dict[str, Any]:
    kps = sum(len(s.get("knowledge_points", [])) for c in chapters for s in c.get("sections", []))
    return {
        "terms": [],
        "formulas": [],
        "protocols": [],
        "comparisons": [],
        "uncertainties": [],
        "pitfalls": [],
        "six_dim": [],
        "stats": {
            "chapters": len(chapters),
            "kps": kps,
            "original_images": 0,
            "aux_figures": 0,
            "exercises": 0,
        },
    }


# ---------------------------------------------------------------------------
# 1. Property-Based Seeded Fuzz Tests (200-500 deterministic inputs each)
# ---------------------------------------------------------------------------

def test_prop_rich_text_inline_and_block_balanced_and_operator_safe() -> None:
    rng = random.Random(20261224)
    prose_words = ["核心", "机制", "协议", "并发", "调度", "缓存", "边界", "事务", "alpha", "beta", "node", "value"]
    operators = ["++obj.val", "a==b", "2**3", "vector<int>", "x < 10", "ptr->cnt++", "++i++"]
    math_samples = [r"$E=mc^2$", r"$\frac12$", r"$\sqrt2$", r"$a \not= b$", r"$\text{if } x > 0$", r"$x_i^2 + y_j$"]
    html_pairs = [
        ("<strong>", "</strong>"),
        ("<u>", "</u>"),
        ('<span class="hl-red">', "</span>"),
        ("<code>", "</code>"),
    ]
    markers = ["**", "++", "=="]

    # 350 inline fuzz samples
    for _ in range(350):
        parts: list[str] = []
        planted_ops: list[str] = []
        for _seg in range(rng.randint(2, 8)):
            kind = rng.choice(["prose", "emph", "adj", "nested", "unmatched", "triple", "op", "math", "html", "currency", "nl"])
            if kind == "prose":
                parts.append(rng.choice(prose_words))
            elif kind == "emph":
                m = rng.choice(markers)
                parts.append(f"{m}{rng.choice(prose_words)}{m}")
            elif kind == "adj":
                m = rng.choice(markers)
                parts.append(f"{m}{rng.choice(prose_words)}{m}{m}{rng.choice(prose_words)}{m}")
            elif kind == "nested":
                m1, m2 = rng.sample(markers, 2)
                parts.append(f"{m1}{m2}{rng.choice(prose_words)}{m2}{m1}")
            elif kind == "unmatched":
                parts.append(rng.choice(markers) + rng.choice(prose_words))
            elif kind == "triple":
                ch = rng.choice(["*", "+", "="]) * 3
                parts.append(f"{ch}{rng.choice(prose_words)}{ch}")
            elif kind == "op":
                op = rng.choice(operators)
                planted_ops.append(op)
                # Pad with Chinese punctuation/spaces so operator is not glued to unmatched emphasis
                parts.append(f" {op} ")
            elif kind == "math":
                parts.append(rng.choice(math_samples))
            elif kind == "html":
                o_tag, c_tag = rng.choice(html_pairs)
                parts.append(f"{o_tag}{rng.choice(prose_words)}{c_tag}")
            elif kind == "currency":
                parts.append(rng.choice([r"\$10", "$5 和 $10", "$19.99"]))
            else:
                parts.append("\n")
        sample = " ".join(parts)
        rendered = rich_text.render_rich_inline(sample)
        audit = audit_html(f"<div>{rendered}</div>")
        assert not audit.tag_errors, f"Unbalanced HTML for {sample!r}: {audit.tag_errors} -> {rendered!r}"
        for op in planted_ops:
            esc_op = op.replace("<", "&lt;").replace(">", "&gt;")
            assert op in rendered or esc_op in rendered, f"Operator {op!r} corrupted in {sample!r} -> {rendered!r}"

    # 250 block fuzz samples (str & list[str])
    for _ in range(250):
        mode = rng.choice(["list", "lines"])
        line_count = rng.randint(1, 6)
        lines: list[str] = []
        for idx in range(1, line_count + 1):
            lkind = rng.choice(["plain", "bullet", "num", "subnum", "cnnum", "display_math", "blank"])
            w = rng.choice(prose_words)
            if lkind == "plain":
                lines.append(f"{w} **{w}** {rng.choice(operators)}")
            elif lkind == "bullet":
                lines.append(f"- {w} ++{w}++")
            elif lkind == "num":
                lines.append(f"{idx}. {w} =={w}==")
            elif lkind == "subnum":
                lines.append(f"（{idx}） {w} vector<int>")
            elif lkind == "cnnum":
                lines.append(f"一、 {w}")
            elif lkind == "display_math":
                lines.append(r"$$\frac12 + \sqrt2$$")
            else:
                lines.append("")
        value: Any = lines if mode == "list" else "\n".join(lines)
        blk_html = rich_text.render_rich_block(value)
        audit = audit_html(f"<div>{blk_html}</div>")
        assert not audit.tag_errors, f"Unbalanced block HTML for {value!r}: {audit.tag_errors} -> {blk_html!r}"


def test_prop_strip_rich_markup_idempotent_and_operator_safe() -> None:
    rng = random.Random(20261225)
    words = ["并发", "线程", "锁", "索引", "事务", "HTTP", "Servlet", "node", "key"]
    ops = ["++obj.val", "a==b", "2**3", "vector<int>", "x < 10"]
    markers = ["**", "++", "=="]

    for _ in range(350):
        pieces: list[str] = []
        planted_ops: list[str] = []
        for _j in range(rng.randint(1, 7)):
            kind = rng.choice(["w", "emph", "adj", "nested", "op", "math", "code", "html"])
            w = rng.choice(words)
            if kind == "w":
                pieces.append(w)
            elif kind == "emph":
                m = rng.choice(markers)
                pieces.append(f"{m}{w}{m}")
            elif kind == "adj":
                m = rng.choice(markers)
                pieces.append(f"{m}{w}{m}{m}{rng.choice(words)}{m}")
            elif kind == "nested":
                m1, m2 = rng.sample(markers, 2)
                pieces.append(f"{m1}{m2}{w}{m2}{m1}")
            elif kind == "op":
                op = rng.choice(ops)
                planted_ops.append(op)
                pieces.append(f" {op} ")
            elif kind == "math":
                pieces.append(rng.choice([r"$E=mc^2$", r"$\frac12$", r"$$a \not= b$$"]))
            elif kind == "code":
                pieces.append(f"<code>{rng.choice(ops)}</code>")
            else:
                pieces.append(f"<strong>{w}</strong>")
        sample = " ".join(pieces)
        once = rich_text.strip_rich_markup(sample)
        twice = rich_text.strip_rich_markup(once)
        assert twice == once, f"strip_rich_markup not idempotent!\nraw={sample!r}\nonce={once!r}\ntwice={twice!r}"
        for op in planted_ops:
            assert op in once, f"strip_rich_markup corrupted operator {op!r} in {sample!r} -> {once!r}"


def test_prop_latex_to_mathml_always_valid_xml() -> None:
    rng = random.Random(20261226)
    atoms = [
        "x", "y", "n", "i", "0", "1", "2", "12",
        r"\alpha", r"\beta", r"\gamma", r"\theta", r"\pi", r"\sigma", r"\Omega", r"\Delta",
        r"\infty", r"\partial", r"\nabla", r"\emptyset", r"\mathbb{R}", r"\mathcal{L}",
    ]
    rels = ["=", "<", ">", r"\le", r"\ge", r"\ne", r"\not=", r"\not<", r"\not>", r"\not\in", r"\not\subset", r"\approx", r"\to"]
    texts = ["if ", " and ", "else", "最大 & 最小", "x < 0", 'val="ok"', "条件"]
    envs = ["pmatrix", "bmatrix", "Bmatrix", "vmatrix", "cases", "matrix", "aligned"]
    edge_frags = [
        r"\frac12", r"\sqrt2", r"\frac{a}b", r"\sqrt[3]{x}", r"{}", r"a_", r"b^",
        r"\frac", r"\frac{1}", r"\sqrt", r"\left( x", r"\left. \frac12 \right|",
        r"\begin{pmatrix} 1 & 2", r"\text{unclosed", "a & b % c $ d", "\\",
    ]

    def _gen_expr(depth: int) -> str:
        if depth <= 0:
            return rng.choice(atoms)
        kind = rng.choice([
            "atom", "frac", "frac_short", "sqrt", "nroot", "subsup", "prime",
            "rel", "bigop", "limit", "accent", "text", "matrix", "fence", "binom", "edge",
        ])
        if kind == "atom":
            return rng.choice(atoms)
        if kind == "frac":
            return rf"\frac{{{_gen_expr(depth - 1)}}}{{{_gen_expr(depth - 1)}}}"
        if kind == "frac_short":
            return rng.choice([r"\frac12", r"\frac34", rf"\frac{rng.randint(1, 9)}{rng.choice(['x', 'n', '2'])}"])
        if kind == "sqrt":
            return rf"\sqrt{{{_gen_expr(depth - 1)}}}"
        if kind == "nroot":
            return rf"\sqrt[{rng.randint(2, 5)}]{{{_gen_expr(depth - 1)}}}"
        if kind == "subsup":
            return rf"({_gen_expr(depth - 1)})_{{{rng.choice(['i', '0', 'n-1'])}}}^{{{rng.choice(['2', 'k+1', 'n'])}}}"
        if kind == "prime":
            return f"{rng.choice(['f', 'g', 'y'])}{'\'' * rng.randint(1, 2)}(x)"
        if kind == "rel":
            return f"{_gen_expr(depth - 1)} {rng.choice(rels)} {_gen_expr(depth - 1)}"
        if kind == "bigop":
            return rf"{rng.choice([r'\sum', r'\prod', r'\int'])}_{{i=1}}^{{n}} {_gen_expr(depth - 1)}"
        if kind == "limit":
            return rf"\lim_{{x \to 0}} {_gen_expr(depth - 1)}"
        if kind == "accent":
            return rf"{rng.choice([r'\hat', r'\bar', r'\vec', r'\tilde', r'\overline'])}{{{_gen_expr(depth - 1)}}}"
        if kind == "text":
            return rf"\text{{{rng.choice(texts)}}} {_gen_expr(depth - 1)}"
        if kind == "matrix":
            env = rng.choice(envs)
            return rf"\begin{{{env}}} {_gen_expr(depth - 1)} & {_gen_expr(depth - 1)} \\ {rng.choice(atoms)} & {rng.choice(atoms)} \end{{{env}}}"
        if kind == "fence":
            return rf"\left( {_gen_expr(depth - 1)} \right)"
        if kind == "binom":
            return rf"\binom{{{_gen_expr(depth - 1)}}}{{{_gen_expr(depth - 1)}}}"
        return rng.choice(edge_frags)

    for idx in range(350):
        expr = _gen_expr(depth=rng.randint(1, 3))
        display = (idx % 2 == 0)
        mml = rich_text.latex_to_mathml(expr, display=display)
        assert mml, f"Empty MathML for {expr!r}"
        root = ET.fromstring(mml)
        assert root.tag.endswith("math"), f"Unexpected root tag {root.tag} for {expr!r}"
        assert root.attrib.get("display") == ("block" if display else "inline")


def test_prop_dom_id_allocator_unique_and_css_safe() -> None:
    rng = random.Random(20261227)
    alloc = web_render.DOMIdAllocator()
    alphabet = (
        "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
        "-_.:/\\!@#$%^&*()[]{}<>\"'+= \t\n"
        "中文知识点标题αβγδمرحبا🔥✨\u200b\u00a0"
    )
    reserved = set(web_template.STATIC_TEMPLATE_IDS)
    sample_reserved = sorted(reserved)
    allocated: list[str] = []

    fixed_edges = ["", "   ", "---", "___", "123", "0-foo", "-bar", "_baz", "中文", "a<b>&\"c'", "a\x00b", "kp-1"]
    inputs = fixed_edges + [rng.choice(sample_reserved) for _ in range(60)]
    inputs += ["".join(rng.choice(alphabet) for _ in range(rng.randint(0, 32))) for _ in range(400)]
    # Force deliberate duplicate collisions
    inputs += ["dup-key"] * 15 + ["123"] * 10 + ["中文"] * 10

    for raw in inputs:
        prefix = rng.choice(["id", "kp", "sec", "ex", "app"])
        dom_id = alloc.alloc(raw, fallback_prefix=prefix)
        assert _STRICT_CSS_ID_RE.match(dom_id), f"Non-CSS-safe DOM ID {dom_id!r} for raw={raw!r}"
        assert dom_id not in reserved, f"Allocated ID collided with STATIC_TEMPLATE_IDS: {dom_id!r}"
        allocated.append(dom_id)

    assert len(allocated) == len(set(allocated)), f"Duplicate DOM IDs emitted: {Counter(allocated).most_common(5)}"


def test_prop_svg_diagrams_valid_xml_and_distinct_marker_ids() -> None:
    rng = random.Random(20261228)
    snippets = [
        "请求进入", "Tomcat 容器", "Filter 链", "Servlet <T>", "A & B", 'key="v"', "x > 0",
        "响应回传", "核心层", "数据层", "1997", "HTTP/2", "缓存命中", "端口 8080", "XML's",
    ]
    colors = ["green", "teal", "amber", "blue", "red", "slate", "unknown_fallback", ""]
    url_ref_re = re.compile(r"url\(#([^)]+)\)")
    all_seen_ids: set[str] = set()
    flow_marker_ids: set[str] = set()

    for idx in range(200):
        kind = svg_diagrams.VALID_DIAGRAM_TYPES[idx % len(svg_diagrams.VALID_DIAGRAM_TYPES)]
        width = rng.choice([480, 640, 760, 920])
        spec: dict[str, Any] = {
            "kind": kind,
            "title": rng.choice(snippets) + f" #{idx}",
            "subtitle": rng.choice(snippets) if rng.random() < 0.5 else "",
            "width": width,
        }
        if kind == "flow":
            spec["direction"] = rng.choice(["horizontal", "vertical"])
            spec["nodes"] = [
                {
                    "label": rng.choice(snippets),
                    "desc": rng.choice(snippets) if rng.random() < 0.7 else "",
                    "color": rng.choice(colors),
                    "edge_label": rng.choice(snippets) if rng.random() < 0.4 else "",
                }
                for _ in range(rng.randint(1, 5))
            ]
        elif kind == "architecture":
            spec["side_note"] = rng.choice(snippets) if rng.random() < 0.5 else ""
            spec["layers"] = [
                {
                    "name": rng.choice(snippets),
                    "components": [rng.choice(snippets) for _ in range(rng.randint(0, 4))],
                    "desc": rng.choice(snippets),
                    "color": rng.choice(colors),
                }
                for _ in range(rng.randint(1, 4))
            ]
        elif kind == "timeline":
            spec["events"] = [
                {
                    "time": f"T{i}",
                    "title": rng.choice(snippets),
                    "desc": rng.choice(snippets),
                    "color": rng.choice(colors),
                }
                for i in range(rng.randint(1, 4))
            ]
        elif kind == "card_grid":
            spec["cards"] = [
                {
                    "title": rng.choice(snippets),
                    "badge": rng.choice(["核心", "必考", ""]),
                    "desc": rng.choice(snippets),
                    "items": [rng.choice(snippets) for _ in range(rng.randint(0, 2))],
                    "color": rng.choice(colors),
                }
                for _ in range(rng.randint(1, 4))
            ]
        else:
            spec["headers"] = [rng.choice(snippets) for _ in range(rng.randint(2, 4))]
            spec["rows"] = [
                [rng.choice(snippets) for _ in range(len(spec["headers"]))]
                for _ in range(rng.randint(1, 3))
            ]

        assert not svg_diagrams.validate_diagram_spec(spec), f"Spec invalid: {spec}"

        for salt_tag in ("sA", "sB"):
            salt = f"{salt_tag}-{idx}"
            svg = svg_diagrams.render_svg_diagram(spec, uid_salt=salt)
            root = ET.fromstring(svg)
            assert root.tag.endswith("svg")
            local_ids = {el.attrib["id"] for el in root.iter() if "id" in el.attrib}
            local_marker_ids = {el.attrib["id"] for el in root.iter() if el.tag.endswith("marker") and "id" in el.attrib}
            # Every url(#...) reference must resolve inside the same SVG
            for ref in url_ref_re.findall(svg):
                assert ref in local_ids, f"Dangling SVG url(#{ref}) in {kind}"
            # Global ID uniqueness across specs and salts
            overlap = all_seen_ids & local_ids
            assert not overlap, f"Duplicate SVG element IDs across salts/specs: {overlap}"
            all_seen_ids.update(local_ids)
            if kind == "flow":
                assert local_marker_ids, f"Flow SVG missing <marker id=...>: {svg[:200]}"
                assert flow_marker_ids.isdisjoint(local_marker_ids)
                flow_marker_ids.update(local_marker_ids)


def test_prop_safe_workspace_relpath_rejects_escapes_and_accepts_safe(tmp_path: Path) -> None:
    rng = random.Random(20261229)
    ws = tmp_path / "safe_ws"
    ws.mkdir()

    bad_cases: list[Any] = [
        None, "", "   ", "\t\n", 123, ["assets/a.png"], {"path": "assets/a.png"},
        "/etc/passwd", "//etc/passwd", " /etc/passwd", "\t/root/a.png",
        "\\windows\\system32", "\\\\server\\share\\a.png", "//server/share/a.png",
        "\\\\?\\C:\\temp\\a.png", "\\\\.\\pipe\\foo",
        "C:\\Users\\a.png", "c:/temp/a.png", "D:relative\\file.png", "  Z:/x.png",
        "..", "../outside.png", "..\\outside.png", "a/../../outside.png",
        "a\\..\\..\\outside.png", "a/b/../c.png", "assets/./../escape.png", " ../x",
        "a\x00.png", "\x00a.png", "assets/\x00/a.png", "assets/a\x00/../b.png",
    ]

    # Generate 260+ adversarial permutations
    drives = "ACDGZacdz"
    seps = ["/", "\\"]
    segs = ["assets", "ch01", "sub", "img.png", "课件图.png"]
    for _ in range(260):
        cat = rng.choice(["abs_posix", "drive", "unc", "nul", "traversal", "ws_pad"])
        sep = rng.choice(seps)
        if cat == "abs_posix":
            p = ("/" * rng.randint(1, 3)) + sep.join(rng.choices(segs, k=rng.randint(1, 3)))
        elif cat == "drive":
            d = rng.choice(drives)
            opt_sep = rng.choice(["", "/", "\\", "//"])
            p = f"{d}:{opt_sep}" + sep.join(rng.choices(segs, k=rng.randint(1, 3)))
        elif cat == "unc":
            prefix = rng.choice([r"\\", "//", r"\\?\\", r"\\.\\"])
            p = f"{prefix}srv{sep}shr{sep}{rng.choice(segs)}"
        elif cat == "nul":
            base = sep.join(rng.choices(segs, k=rng.randint(1, 3)))
            pos = rng.randint(0, len(base))
            p = base[:pos] + "\x00" + base[pos:]
        elif cat == "traversal":
            parts = rng.choices(segs, k=rng.randint(0, 2)) + [".."] * rng.randint(1, 3) + rng.choices(segs, k=rng.randint(0, 2))
            rng.shuffle(parts)
            p = sep.join(parts)
        else:
            lead = rng.choice([" ", "  ", "\t", "\n"])
            p = lead + rng.choice(["/etc/passwd", r"C:\a.png", "../escape.png", r"\\srv\shr\x"])
        bad_cases.append(p)

    for bad in bad_cases:
        resolved, err = state_io.safe_workspace_relpath(ws, bad)
        assert resolved is None and err, f"safe_workspace_relpath MUST reject {bad!r}, got ({resolved!r}, {err!r})"

    # 100 valid relative paths must succeed and stay within ws.resolve()
    ws_root = ws.resolve()
    valid_parts = ["assets", "ch01", "课件插图", "my img", "v1..2", "sub-dir_01"]
    valid_exts = [".png", ".jpg", ".webp", ".svg"]
    for _ in range(100):
        rel = "/".join(rng.choices(valid_parts, k=rng.randint(1, 3))) + rng.choice(valid_exts)
        if rng.random() < 0.25:
            rel = "./" + rel
        resolved, err = state_io.safe_workspace_relpath(ws, rel)
        assert err is None and resolved is not None, f"Valid path rejected: {rel!r} -> {err!r}"
        resolved.relative_to(ws_root)


# ---------------------------------------------------------------------------
# 2. Explicit Regression Tests (Historical v4.0 -> v4.5 -> v5.0 & Counterexamples)
# ---------------------------------------------------------------------------

def test_reg_adjacent_and_nested_emphasis() -> None:
    assert rich_text.render_rich_inline("**A****B**") == "<strong>A</strong><strong>B</strong>"
    assert rich_text.render_rich_inline("++A++++B++") == '<span class="hl-underline">A</span><span class="hl-underline">B</span>'
    assert rich_text.render_rich_inline("==A====B==") == '<span class="hl-red">A</span><span class="hl-red">B</span>'

    for s in ("***A***", "+++A+++", "===A===", "**++A++**", "==**++A++**==", "**A****B**与++C++++D++"):
        html = rich_text.render_rich_inline(s)
        audit = audit_html(f"<div>{html}</div>")
        assert not audit.tag_errors, f"Malformed emphasis HTML for {s!r}: {audit.tag_errors} -> {html}"

    stats = rich_text.analyze_emphasis("**A****B** ++C++++D++ ==E====F== **++G++**")
    assert stats["bold"] == ["A", "B", "G"]
    assert stats["underline"] == ["C", "D", "G"]
    assert stats["red"] == ["E", "F"]
    assert rich_text.strip_rich_markup("**A****B** ++C++++D++ ==E====F==") == "AB CD EF"

    # Mixed adjacent emphasis vs protected standalone ++i++ (#7 / #9)
    assert rich_text.render_rich_inline("**a**++b++") == '<strong>a</strong><span class="hl-underline">b</span>'
    assert rich_text.render_rich_inline("++a++**b**") == '<span class="hl-underline">a</span><strong>b</strong>'
    assert rich_text.render_rich_inline("==a==++b++") == '<span class="hl-red">a</span><span class="hl-underline">b</span>'
    for mixed in ("**a**++b++", "++a++**b**", "==a==++b++"):
        s1 = rich_text.strip_rich_markup(mixed)
        assert s1 == "ab" and rich_text.strip_rich_markup(s1) == s1
    assert "++i++" in rich_text.render_rich_inline("测试：++i++")
    assert "++i++" in rich_text.strip_rich_markup("测试：++i++")


def test_reg_latex_edge_syntax() -> None:
    f12 = rich_text.latex_to_mathml(r"\frac12")
    assert "<mfrac><mn>1</mn><mn>2</mn></mfrac>" in f12
    assert ET.fromstring(f12).tag.endswith("math")

    sq2 = rich_text.latex_to_mathml(r"\sqrt2")
    assert "<msqrt><mn>2</mn></msqrt>" in sq2
    assert ET.fromstring(sq2).tag.endswith("math")

    neq = rich_text.latex_to_mathml(r"a \not= b")
    assert "≠" in neq and "¬" not in neq
    assert ET.fromstring(neq).tag.endswith("math")

    notin = rich_text.latex_to_mathml(r"x \not\in A")
    assert "∉" in notin
    assert ET.fromstring(notin).tag.endswith("math")

    nleq = rich_text.latex_to_mathml(r"a \not\leq b")
    assert "≰" in nleq and "¬" not in nleq
    assert ET.fromstring(nleq).tag.endswith("math")

    esc_sp = rich_text.latex_to_mathml(r"a \ b")
    assert '<mspace width="0.25em"/>' in esc_sp
    assert ET.fromstring(esc_sp).tag.endswith("math")

    txt = rich_text.latex_to_mathml(r"\text{if } x > 0")
    assert "&#xA0;" in txt and "&gt;" in txt
    root = ET.fromstring(txt)
    mtext_el = next(el for el in root.iter() if el.tag.endswith("mtext"))
    assert mtext_el.text == "if\xa0", f"Expected preserved trailing space in <mtext>, got {mtext_el.text!r}"

    txt_esc = rich_text.latex_to_mathml(r"\text{a & b < c}")
    assert ET.fromstring(txt_esc).tag.endswith("math")


def test_reg_script_breakout_and_verify_web_output_stripping(tmp_path: Path) -> None:
    payload = {"evil": "</script><script>alert(1)</script>", "mixed": "</SCRIPT>ok"}
    safe_json = web_render._safe_js_json(payload)
    assert "</script" not in safe_json.lower(), f"Literal </script> breakout leaked: {safe_json}"
    assert json.loads(safe_json) == payload

    # verify_web_output MUST ignore id/href tokens inside <script>...</script>
    pad = "<!--" + "x" * 600 + "-->"
    good_html = tmp_path / "good_reader.html"
    good_html.write_text(
        f'<!doctype html><html><head><title>t</title></head><body>{pad}'
        '<div id="real-1"><a href="#real-1">ok</a></div>'
        '<script>const tpl = \'<div id="dup"></div><div id="dup"></div><a href="#fake"></a>\';</script>'
        '<SCRIPT type="text/javascript">const u = \'<div id="dup2"></div><div id="dup2"></div>\';</SCRIPT>'
        "</body></html>",
        encoding="utf-8",
    )
    assert web_render.verify_web_output(good_html) == []

    # verify_web_output MUST flag duplicate real DOM IDs, broken anchors, broken img, CDN, missing script
    dup_html = tmp_path / "dup.html"
    dup_html.write_text(
        f'<html><body>{pad}<div id="dup"></div><div id="dup"></div><a href="#ghost">x</a>'
        '<img src="./missing.png"><script src="https://cdn.example.com/x.js"></script>'
        "<script>1</script></body></html>",
        encoding="utf-8",
    )
    errs = web_render.verify_web_output(dup_html)
    assert any("重复 DOM id" in e for e in errs), errs
    assert any("内部锚点死链" in e for e in errs), errs
    assert any("图片死链" in e for e in errs), errs
    assert any("外部 CDN" in e for e in errs), errs

    no_js = tmp_path / "no_js.html"
    no_js.write_text(f"<html><body>{pad}<div id='a'></div></body></html>", encoding="utf-8")
    assert any("缺少内嵌交互脚本" in e for e in web_render.verify_web_output(no_js))


def test_reg_infer_chapter_num_tech_version_tokens(prep_mod) -> None:
    fn = prep_mod.infer_chapter_num
    for name in (
        "JDK17_安装.pdf",
        "JDK_17_安装.pdf",
        "Java8_Lambda.pdf",
        "Java_8_Lambda.pdf",
        "Java 8 Lambda.pdf",
        "HTTP2_详解.pdf",
        "HTTP-2_详解.pdf",
        "UTF8_编码.pdf",
        "UTF-8_编码.pdf",
        "Vue3_入门.pdf",
        "ES6_新特性.pdf",
        "V8_引擎.pdf",
        "H2_数据库.pdf",
        "DB2_事务.pdf",
        "S3_对象存储.pdf",
        "EC2_实例.pdf",
        "Go1.18_泛型.pdf",
        "HTML5与CSS3.pdf",
        "Tomcat10_配置.pdf",
        "Tomcat 10 部署.pdf",
        "Spring Boot 3 实战.pdf",
        "no_number_intro.pdf",
    ):
        assert fn(name, fallback=99) == 99, f"Tech version token misclassified in {name!r}: got {fn(name, fallback=99)}"

    assert fn("第一章_导论.pdf", fallback=99) == 1
    assert fn("第十二章_进阶.pdf", fallback=99) == 12
    assert fn("00_导论.pdf", fallback=99) == 0
    assert fn("01_基础.pdf", fallback=99) == 1
    assert fn("L1_导论.pdf", fallback=99) == 1
    assert fn("C01_基础.pdf", fallback=99) == 1
    assert fn("P3_练习.pdf", fallback=99) == 3
    assert fn("4-2_switch_03.pdf", fallback=9) == 4
    assert fn("chapter_02/switch_03.pdf", fallback=9) == 2
    assert fn("01_bench_02.pdf", fallback=7) == 1


def test_reg_doc_compiler_duplicate_kp_id_merge_warn(cmp_mod, tmp_path: Path, capsys) -> None:
    data_dir = tmp_path / "chapters"
    data_dir.mkdir()

    s1 = _base_chapter_doc(
        {"kp_id": "1.1.1", "kp_title": "分片A", "ppt_source": "P1", "definition": "定义A"},
        chapter_num=1,
    )
    s1["sections"][0]["exam_level"] = "exam"
    s2 = _base_chapter_doc(
        {"kp_id": "1.1.1", "kp_title": "分片B", "ppt_source": "P2", "definition": "定义B"},
        chapter_num=1,
    )
    s2["sections"][0]["exam_level"] = "core"
    (data_dir / "ch01_p1.json").write_text(json.dumps(s1, ensure_ascii=False), encoding="utf-8")
    (data_dir / "ch01_p2.json").write_text(json.dumps(s2, ensure_ascii=False), encoding="utf-8")
    (data_dir / "notes_meta.json").write_text(json.dumps({"not": "a chapter"}), encoding="utf-8")

    capsys.readouterr()
    merged = cmp_mod.load_and_merge_chapters(data_dir)
    err = capsys.readouterr().err

    assert "[WARN]" in err and "kp_id='1.1.1'" in err, f"Missing duplicate kp_id merge warning: {err!r}"
    assert "跳过非章节元数据" in err
    assert len(merged) == 1
    sec = merged[0]["sections"][0]
    assert sec["exam_level"] == "core"
    assert [kp["kp_title"] for kp in sec["knowledge_points"]] == ["分片A", "分片B"]


def test_reg_docx_export_interleaved_and_verify(tmp_path: Path) -> None:
    ws = tmp_path / "docx_ws"
    img_path = make_sample_png(ws / "assets" / "fig1.png", width=300, height=180, seed_offset=3)
    rel_img = img_path.relative_to(ws).as_posix()

    kp = {
        "kp_id": "1.1.1",
        "kp_title": "Tomcat 端口与 Servlet 入口",
        "ppt_source": "P1-P4",
        "exam_level": "core",
        "definition": "将原理与配置代码紧邻排布。",
        "mechanism": [
            {"title": "日志编码", "text": "避免控制台中文乱码。", "code": {"title": "logging.properties", "code": "encoding = GBK"}},
            {"title": "监听端口", "text": "修改 Connector 端口。", "code": {"title": "server.xml", "code": '<Connector port="8080"/>'}},
        ],
        "steps": [
            {"title": "编写表单", "desc": "提交到 login 路径。", "code": {"title": "login.html", "code": '<form action="login"></form>'}},
        ],
        "blocks": [
            {"type": "heading", "text": "控制器处理"},
            {"type": "text", "content": "读取参数并转发。"},
            {"type": "code", "title": "LoginServlet.java", "code": "class LoginServlet {}"},
            {"type": "table", "headers": ["键", "值"], "rows": [["port", "8080"]]},
        ],
        "code": [{"title": "补充命令", "code": "startup.bat"}],
        "original_images": [{"file": rel_img, "caption": "架构图", "source": "P1"}],
        "pitfalls": ["端口冲突时需改 8080"],
        "exercises": [
            {"number": "例1", "type": "【原题·例题】简答", "stem": "默认端口是多少？", "answer": "8080", "explanation": "位于 server.xml Connector。"}
        ],
    }
    ch = _base_chapter_doc(kp)
    summaries = _empty_summaries([ch])
    out_docx = ws / "notes.docx"
    unc_docx = ws / "待确认与遗漏清单.docx"

    docx_export.write_docx_notes(out_docx, [ch], summaries, ws, "JavaWeb笔记", "交错布局测试")
    docx_export.write_uncertainties_docx(unc_docx, [{"chapter": "第1章", "location": "P2", "issue": "字迹模糊", "note": "见PPT第2页"}], "JavaWeb笔记")

    assert docx_export.verify_docx_file(out_docx) == []
    assert docx_export.verify_docx_file(unc_docx) == []

    # Verify interleaved ordering inside word/document.xml
    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert any(name.startswith("word/media/img_") for name in zf.namelist())
    positions = [
        doc_xml.index("避免控制台中文乱码"),
        doc_xml.index("encoding = GBK"),
        doc_xml.index("修改 Connector 端口"),
        doc_xml.index(xml_escape('<Connector port="8080"/>')),
        doc_xml.index("提交到 login 路径"),
        doc_xml.index(xml_escape('<form action="login"></form>')),
        doc_xml.index("读取参数并转发"),
        doc_xml.index("class LoginServlet {}"),
    ]
    assert positions == sorted(positions), f"DOCX interleaved order broken: {positions}"

    # Negative checks on verify_docx_file
    assert docx_export.verify_docx_file(ws / "missing.docx")

    bad_xml = ws / "bad_xml.docx"
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(bad_xml, "w") as zout:
        for item in zin.infolist():
            data = b"<broken><xml>" if item.filename == "word/styles.xml" else zin.read(item.filename)
            zout.writestr(item, data)
    assert any("XML解析错误" in e for e in docx_export.verify_docx_file(bad_xml))

    bad_media = ws / "bad_media.docx"
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(bad_media, "w") as zout:
        for item in zin.infolist():
            if not item.filename.startswith("word/media/"):
                zout.writestr(item, zin.read(item.filename))
    assert any("缺失媒体" in e for e in docx_export.verify_docx_file(bad_media))

    bad_docpr = ws / "bad_docpr.docx"
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(bad_docpr, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                s = data.decode("utf-8")
                s = s.replace("</w:body>", '<w:p><w:r><w:drawing><wp:docPr xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" id="1" name="Dup"/></w:drawing></w:r></w:p></w:body>')
                data = s.encode("utf-8")
            zout.writestr(item, data)
    assert any("重复 wp:docPr id=1" in e for e in docx_export.verify_docx_file(bad_docpr))

    bad_text = ws / "bad_text.docx"
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(bad_text, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = data.decode("utf-8").replace("JavaWeb笔记", "详见PPT第3页").encode("utf-8")
            zout.writestr(item, data)
    assert any("禁用模式" in e for e in docx_export.verify_docx_file(bad_text))


def test_reg_historical_v45_v50_bugs(prep_mod, tmp_path: Path, capsys, monkeypatch) -> None:
    # 1. Rotated PDF page transform (/Rotate 90, 180, 270) yields non-degenerate crops
    rot_pdf = make_rotated_pdf(tmp_path / "rot.pdf", tmp_path)
    r_doc = fitz.open(str(rot_pdf))
    try:
        for pno in range(len(r_doc)):
            page = r_doc[pno]
            imgs = page.get_images(full=True)
            assert imgs, f"Expected image on rotated page {pno + 1}"
            rects = page.get_image_rects(imgs[0][0])
            assert rects and rects[0].width > 50 and rects[0].height > 50
    finally:
        r_doc.close()

    # 2. Repeated template xref filtering & header whitespace normalization via prep_slides
    anim_ws = tmp_path / "anim_ws"
    anim_ws.mkdir()
    anim_pdf = make_animated_pdf(anim_ws / "01_anim.pdf", tmp_path)
    a_doc = fitz.open(str(anim_pdf))
    try:
        assert len(a_doc) == 4
        xref_pages = {}
        for i in range(len(a_doc)):
            for im_info in a_doc[i].get_images(full=True):
                xref_pages.setdefault(im_info[0], set()).add(i + 1)
        assert any(len(ps) >= 3 for ps in xref_pages.values())
    finally:
        a_doc.close()

    # 3. Compact 1.15x line-spacing underline detection (vector line + filled rect)
    ul_pdf = make_underlined_paragraph_pdf(tmp_path / "ul.pdf")
    u_doc = fitz.open(str(ul_pdf))
    try:
        pg = u_doc[0]
        segs = prep_mod.collect_underline_segments(pg)
        spans = []
        bboxes = []
        for b in pg.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    t = sp.get("text", "").strip()
                    if t:
                        bb = tuple(float(v) for v in sp["bbox"])
                        bboxes.append(bb)
                        spans.append((t, bb))
        hits = [t for t, bb in spans if prep_mod.span_is_underlined(bb, segs, bboxes)]
        assert any("KeyTheorem" in h for h in hits)
        assert any("FilledTarget" in h for h in hits)
        assert not any("Second line" in h for h in hits)
    finally:
        u_doc.close()

    # 4. Vector diagram clustering excludes left prose column
    vec_pdf = make_vector_diagram_pdf(tmp_path / "vec.pdf")
    v_doc = fitz.open(str(vec_pdf))
    try:
        clusters = prep_mod.cluster_vector_diagrams(v_doc[0])
        assert any(r.x0 >= 320 and r.width < v_doc[0].rect.width * 0.7 for r in clusters)
    finally:
        v_doc.close()

    # 5. Native PPTX speaker notes emit !NOTE:
    pptx_path = make_synthetic_pptx(tmp_path / "notes.pptx", tmp_path)
    deck = extract_pptx(pptx_path, assets_dir=tmp_path / "pptx_assets", chapter_slug="ch01")
    shard_txt = format_pptx_shard_text(deck, rel_asset_prefix="assets/ch01/")
    assert "!NOTE:" in shard_txt and "老师口头补充" in shard_txt

    # 6. svg_spec anti-redundancy lint + dirty salt/control-char XML safety
    assert any("compare_table" in w for w in svg_diagrams.lint_diagram_spec({"kind": "compare_table", "headers": ["A", "B"], "rows": [["1", "2"]]}))
    bloated = {"kind": "card_grid", "cards": [{"title": f"C{i}", "desc": "字" * 80} for i in range(5)]}
    assert len(svg_diagrams.lint_diagram_spec(bloated)) >= 3
    dirty_svg = svg_diagrams.render_svg_diagram(
        {"kind": "flow", "title": "含\x0b控制字符", "nodes": [{"label": "A\x0b1"}, {"label": "B"}]},
        uid_salt='a b"c',
    )
    assert ET.fromstring(dirty_svg).tag.endswith("svg")

    # 7. Corrupt build_state.json emits visible [WARN] (commit 9d56d96)
    meta = tmp_path / "corrupt_meta"
    meta.mkdir()
    (meta / "build_state.json").write_text("{bad json", encoding="utf-8")
    capsys.readouterr()
    st = state_io.load_build_state(meta)
    assert "compiled" in st and "[WARN]" in capsys.readouterr().err

    # 8. Fast lossless PNG save returns sha1 digest & preserves exact pixels (commit 9d56d96)
    src_im = Image.new("RGB", (64, 48), (12, 134, 77))
    png_out = tmp_path / "fast.png"
    digest = prep_mod._save_fast_png_and_sha1(src_im, png_out)
    assert re.fullmatch(r"sha1:[0-9a-f]{16}", digest)
    with Image.open(png_out) as roundtrip:
        assert roundtrip.getpixel((10, 10)) == (12, 134, 77)

    # 9. svg_diagrams.render_svg_to_png isolates Chrome profile via --user-data-dir
    captured_cmds: list[list[str]] = []

    def _fake_run(cmd, **kwargs):
        captured_cmds.append(list(cmd))
        for arg in cmd:
            if arg.startswith("--screenshot="):
                Path(arg.split("=", 1)[1]).write_bytes(b"PNG")
        class _R:
            returncode = 0
            stderr = ""
        return _R()

    monkeypatch.setattr(svg_diagrams, "_find_browser", lambda: Path("chrome.exe"))
    monkeypatch.setattr(svg_diagrams.subprocess, "run", _fake_run)
    svg_s = svg_diagrams.render_svg_diagram({"kind": "flow", "nodes": [{"label": "A"}, {"label": "B"}]})
    svg_diagrams.render_svg_to_png(svg_s, tmp_path / "diag.png", scale=2)
    assert captured_cmds and any(a.startswith("--user-data-dir=") for a in captured_cmds[0])

    # 10. pdf_outline @page CSS injection, </style> breakout guard, & X=0 outline destination clamping
    inj = pdf_outline._inject_running_header_css("<html><head></head><body>x</body></html>", "标题</style><script>1", skip_first_page=True)
    assert "@page {" in inj and "@page :first" in inj and "@top-left" in inj and "@bottom-right" in inj
    assert "</style><script>" not in inj.lower()
    p_doc = fitz.open()
    try:
        p_doc.new_page(width=595, height=842).insert_text((40, 80), "[[TOC:t1]] Ch1\n[[TOC:t3]] KP3")
        toc = pdf_outline._resolve_outline_destinations_fitz(
            p_doc,
            [{"level": 1, "title": "Ch1", "token": "t1"}, {"level": 4, "title": "Deep", "token": "t3"}],
        )
        assert toc[0][0] == 1 and toc[1][0] == 2  # level jump clamped
        assert all(abs(float(e[3]["to"].x)) <= 0.001 for e in toc)
    finally:
        p_doc.close()


# ---------------------------------------------------------------------------
# 3. Interleaved Knowledge-Code Layout Tests
# ---------------------------------------------------------------------------

def test_interleaved_mechanism_and_steps_inline_code(tmp_path: Path) -> None:
    kp = {
        "kp_id": "2.1.1",
        "kp_title": "Tomcat 与登录链路",
        "ppt_source": "P1-P4",
        "mechanism": [
            {"title": "机制零-日志编码", "text": "MECH_TEXT_0", "code": {"title": "logging.properties", "code": "MECH_CODE_0"}},
            {"title": "机制一-连接器端口", "text": "MECH_TEXT_1", "code": {"title": "server.xml", "code": "MECH_CODE_1"}},
        ],
        "steps": [
            {"title": "步骤零-前端表单", "desc": "STEP_TEXT_0", "code": {"title": "login.html", "code": "STEP_CODE_0"}},
            {"title": "步骤一-后端Servlet", "desc": "STEP_TEXT_1", "code": {"title": "LoginServlet.java", "code": "STEP_CODE_1"}},
        ],
    }
    ch = _base_chapter_doc(kp, chapter_num=2)

    for for_pdf in (False, True):
        built = web_render.build_html_document(
            chapters=[ch], summaries=_empty_summaries([ch]), cfg=_default_cfg(),
            workspace=tmp_path, out_prefix="InterleaveTest", res_dir=tmp_path / f"res_{for_pdf}",
            for_pdf=for_pdf, single_file=True, include_cover=False, include_globals=False, include_appendix=False,
        )
        html = built["html"]
        audit = audit_html(html)
        assert not audit.tag_errors and not audit.duplicate_ids and not audit.broken_anchors

        markers = [
            "MECH_TEXT_0", "MECH_CODE_0", "MECH_TEXT_1", "MECH_CODE_1",
            "STEP_TEXT_0", "STEP_CODE_0", "STEP_TEXT_1", "STEP_CODE_1",
        ]
        idxs = [html.index(m) for m in markers]
        assert idxs == sorted(idxs), f"Inline code not interleaved (for_pdf={for_pdf}): {dict(zip(markers, idxs))}"
        assert "kp-point-code" in html and "step-code-inline" in html
        if for_pdf:
            assert 'class="code-copy-btn' not in html
        else:
            assert 'class="code-copy-btn' in html
            # Check frontend design invariants preserved
            assert "transition: all" not in html and "transition:all" not in html
            assert "prefers-reduced-motion" in html
            assert "cover-eyebrow" not in html


def test_interleaved_kp_code_list_with_after_anchors(tmp_path: Path) -> None:
    kp = {
        "kp_id": "2.2.1",
        "kp_title": "after 锚点交错",
        "ppt_source": "P5",
        "definition": "DEF_ANCHOR_TEXT",
        "mechanism": ["MECH_ITEM_0", "MECH_ITEM_1"],
        "steps": ["STEP_ITEM_0", "STEP_ITEM_1"],
        "code": [
            {"title": "def.conf", "code": "CODE_AFTER_DEF", "after": "definition"},
            {"title": "m0.xml", "code": "CODE_AFTER_M0", "after": "mechanism:0"},
            {"title": "s0.java", "code": "CODE_AFTER_S0", "after": "steps:0"},
            {"title": "tail.sh", "code": "CODE_TAIL_DEFAULT"},
        ],
    }
    ch = _base_chapter_doc(kp, chapter_num=2)
    built = web_render.build_html_document(
        chapters=[ch], summaries=_empty_summaries([ch]), cfg=_default_cfg(),
        workspace=tmp_path, out_prefix="AfterAnchor", single_file=True,
        for_pdf=False, include_cover=False, include_globals=False, include_appendix=False,
    )
    html = built["html"]
    markers = [
        "DEF_ANCHOR_TEXT", "CODE_AFTER_DEF",
        "MECH_ITEM_0", "CODE_AFTER_M0", "MECH_ITEM_1",
        "STEP_ITEM_0", "CODE_AFTER_S0", "STEP_ITEM_1",
        "CODE_TAIL_DEFAULT",
    ]
    idxs = [html.index(m) for m in markers]
    assert idxs == sorted(idxs), f"after-anchor order mismatch: {dict(zip(markers, idxs))}"
    assert not audit_html(html).tag_errors


def test_interleaved_kp_blocks_stream_order(tmp_path: Path) -> None:
    kp = {
        "kp_id": "2.3.1",
        "kp_title": "blocks 有序叙事流",
        "ppt_source": "P6",
        "blocks": [
            {"type": "heading", "text": "BLK_HEAD_1"},
            {"type": "text", "title": "BLK_TEXT_TITLE", "content": "BLK_TEXT_BODY"},
            {"type": "code", "title": "BLK_CODE_FILE", "code": "BLK_CODE_BODY"},
            {"type": "table", "title": "BLK_TBL_TITLE", "headers": ["H1"], "rows": [["BLK_TBL_CELL"]]},
            {"type": "formula", "title": "BLK_FML_TITLE", "items": ["E = mc^2"]},
            {"type": "image", "caption": "非原图 · BLK_SVG_CAP", "svg_spec": {"kind": "flow", "nodes": [{"label": "BLK_N1"}, {"label": "BLK_N2"}]}},
            {"type": "callout", "style": "exam", "heading": "BLK_CALL_HEAD", "content": "BLK_CALL_BODY"},
            {"type": "pitfall", "items": ["BLK_PITFALL_1"]},
        ],
    }
    ch = _base_chapter_doc(kp, chapter_num=2)
    built = web_render.build_html_document(
        chapters=[ch], summaries=_empty_summaries([ch]), cfg=_default_cfg(),
        workspace=tmp_path, out_prefix="BlocksStream", single_file=True,
        for_pdf=False, include_cover=False, include_globals=False, include_appendix=False,
    )
    html = built["html"]
    markers = [
        "BLK_HEAD_1", "BLK_TEXT_BODY", "BLK_CODE_BODY", "BLK_TBL_CELL",
        "BLK_FML_TITLE", "BLK_SVG_CAP", "BLK_CALL_BODY", "BLK_PITFALL_1",
    ]
    idxs = [html.index(m) for m in markers]
    assert idxs == sorted(idxs), f"blocks stream order mismatch: {dict(zip(markers, idxs))}"
    audit = audit_html(html)
    assert not audit.tag_errors and not audit.duplicate_ids


def test_legacy_monolithic_code_auto_split_and_validator_lint(val_mod, tmp_path: Path) -> None:
    samples = [
        (
            "<!-- ==== 1. login.html ==== -->\n<form></form>\n<!-- ==== 2. LoginServlet.java ==== -->\nclass LoginServlet {}",
            ("1. login.html", "2. LoginServlet.java"),
        ),
        (
            "// ==== 1. A.java ====\nclass A {}\n// ==== 2. B.java ====\nclass B {}",
            ("1. A.java", "2. B.java"),
        ),
        (
            "# ==== 1. server.properties ====\nport=8080\n# ==== 2. run.py ====\nprint(1)",
            ("1. server.properties", "2. run.py"),
        ),
        (
            "/* ==== 1. style.css ==== */\nbody{}\n/* ==== 2. app.js ==== */\nlet x=1;",
            ("1. style.css", "2. app.js"),
        ),
        (
            "-- ==== 1. schema.sql ====\nCREATE TABLE t(id INT);\n-- ==== 2. seed.sql ====\nINSERT INTO t VALUES(1);",
            ("1. schema.sql", "2. seed.sql"),
        ),
    ]
    for raw_code, (t1, t2) in samples:
        html_web = web_render.render_code_card_html({"title": "综合代码", "code": raw_code, "notes": "尾部注释"}, for_pdf=False)
        assert html_web.count('class="code-card"') == 2, f"Expected 2 auto-split code cards: {html_web}"
        assert t1 in html_web and t2 in html_web
        assert "尾部注释" in html_web
        assert html_web.count('class="code-copy-btn') == 2

        html_pdf = web_render.render_code_card_html({"title": "综合代码", "code": raw_code}, for_pdf=True)
        assert html_pdf.count('class="code-card"') == 2
        assert 'class="code-copy-btn' not in html_pdf

    # schema_validator anti-code-dumping [WARN]
    mono_dump = (
        "<!-- ==== 1. logging.properties ==== -->\nencoding = GBK\n"
        "<!-- ==== 2. server.xml ==== -->\n<Connector port=\"8080\"/>"
    )
    ch_dump = _base_chapter_doc(
        {"kp_id": "1.1.1", "kp_title": "堆砌示例", "ppt_source": "P1", "code": {"title": "all", "code": mono_dump}}
    )
    errs, warns, *_ = val_mod.validate_shard(ch_dump, "ch_dump.json", tmp_path)
    assert not errs, errs
    assert any("====" in w for w in warns), f"Expected anti-code-dumping warning, got: {warns}"

    # Adding `after` anchor OR splitting into list / mechanism[i].code suppresses the warning
    ch_anchored = copy.deepcopy(ch_dump)
    ch_anchored["sections"][0]["knowledge_points"][0]["code"]["after"] = "mechanism:0"
    errs_a, warns_a, *_ = val_mod.validate_shard(ch_anchored, "ch_anc.json", tmp_path)
    assert not errs_a and not any("====" in w for w in warns_a)

    ch_split = _base_chapter_doc({
        "kp_id": "1.1.1",
        "kp_title": "交错示例",
        "ppt_source": "P1",
        "mechanism": [{"title": "编码", "text": "设 GBK", "code": {"title": "logging.properties", "code": "encoding=GBK"}}],
        "steps": [{"title": "改端口", "desc": "8080", "code": {"title": "server.xml", "code": "<Connector/>"}}],
        "blocks": [{"type": "code", "title": "extra.sh", "code": "startup.bat"}],
    })
    errs_s, warns_s, *_ = val_mod.validate_shard(ch_split, "ch_split.json", tmp_path)
    assert not errs_s and not any("====" in w for w in warns_s)

    ch_bad_code = _base_chapter_doc({"kp_id": "1.1.1", "kp_title": "非法code", "ppt_source": "P1", "code": 12345})
    assert val_mod.validate_shard(ch_bad_code, "ch_bad.json", tmp_path)[0]


# ---------------------------------------------------------------------------
# 4. Multi-Signal Core-Focus Engine & prep_slides !CORE_FOCUS: Tests
# ---------------------------------------------------------------------------

def test_focus_engine_multi_signal_scoring_and_filler_demotion() -> None:
    from _core import focus_engine as fe

    filler_words = ["如下", "主要", "注意", "方法", "内容", "相关", "进行", "实现", "问题", "一般", "可以", "通过", "主要方法", "注意事项"]
    kps = [
        {
            "kp_id": "1.1.1",
            "kp_title": "Tomcat 配置与 Servlet",
            "exam_level": "core",
            "definition": (
                "核心配置文件 server.xml 与 logging.properties 决定监听端口 8080 和 UTF-8 编码；"
                "编写 HttpServlet 子类覆盖 doGet 与 doPost 并用 ==@WebServlet== 映射。"
                + " ".join(f"=={w}==" if i % 2 == 0 else f"++{w}++" for i, w in enumerate(filler_words))
                + " ==这是一段非常长但没有任何技术名词或规则标记的纯粹空洞描述性文字句子用来验证过长泛化句惩罚机制=="
            ),
            "pitfalls": ["修改 server.xml 端口 8080 避免冲突", "logging.properties 与 UTF-8 乱码排查", "重写 doGet 时勿错写签名"],
            "teacher_notes": ["==严禁把 shutdown 端口（默认 8005）和 HTTP Connector 端口（默认 8080）改成同一个数字=="],
            "exercises": [
                {
                    "stem": "Tomcat 的主要作用与常见问题是什么？请说明 doGet/doPost 的用法。",
                    "answer": "修改 server.xml 将 HTTP 端口设为 8080，在 HttpServlet 中重写 doGet 与 doPost，并用 @WebServlet 标注。",
                    "explanation": "UTF-8 编码配置需注意 logging.properties。",
                }
            ],
        },
        {
            "kp_id": "1.1.2",
            "kp_title": "编码与跨考点引用",
            "exam_level": "core",
            "definition": "该考点同样引用 server.xml 与 UTF-8，且未手动添加任何高亮标记。",
            "syllabus_card": {"core": ["HttpServlet", "UTF-8"]},
        },
    ]
    ch = {
        "chapter_num": 1,
        "chapter_title": "Java Web 核心",
        "sections": [{"sec_id": "1.1", "sec_title": "核心", "exam_level": "core", "knowledge_points": kps}],
        "exercises": [{"stem": "请选出正确注解", "answer": "@WebServlet", "syllabus_named": True}],
    }
    idx = fe.analyze_course_focus([ch])
    assert set(idx.keys()) == {"terms", "top_terms", "kp_auto_terms"}
    assert len(idx["top_terms"]) <= 24
    # Sorted by (-score, -count)
    keys = [(-x["score"], -x["count"]) for x in idx["top_terms"]]
    assert keys == sorted(keys)

    # Proven exam-backed technical terms promoted to core (>=72); exact boundary: doPost = 32+22+16 = 70 (key)
    for tech in ("server.xml", "httpservlet", "doget", "8080", "utf-8", "@webservlet", "logging.properties"):
        ent = idx["terms"].get(tech)
        assert ent is not None, f"Missing expected core term: {tech}"
        assert ent["tier"] == "core" and ent["score"] >= 72, f"{tech} expected core, got {ent}"
    assert idx["terms"]["dopost"]["tier"] == "key" and idx["terms"]["dopost"]["score"] == 70

    # Every filler stopword MUST be demoted to aux even when red-highlighted in a core KP & present in stem
    for fw in filler_words:
        ent = idx["terms"].get(fw.lower())
        assert ent is not None and ent["tier"] == "aux" and ent["score"] < 45, f"Filler {fw!r} not demoted: {ent}"
    assert all(x["term"] not in filler_words for x in idx["top_terms"])

    # Long non-technical highlight demoted; long technical exam-rule highlight preserved
    long_plain = "这是一段非常长但没有任何技术名词或规则标记的纯粹空洞描述性文字句子用来验证过长泛化句惩罚机制"
    assert idx["terms"][long_plain]["tier"] == "aux"
    long_tech = "严禁把 shutdown 端口（默认 8005）和 HTTP Connector 端口（默认 8080）改成同一个数字"
    assert idx["terms"][long_tech.lower()]["tier"] == "core"

    # Sparse KP auto-terms capped at <=2 proven terms (>=75)
    assert len(idx["kp_auto_terms"].get("1.1.2", [])) <= 2
    assert idx["kp_auto_terms"].get("1.1.2"), "Expected auto-terms for sparse KP 1.1.2"
    for t in idx["kp_auto_terms"]["1.1.2"]:
        assert idx["terms"][t.lower()]["score"] >= 75

    # Standalone classify_highlight_span works without focus_index
    t_aux, s_aux, r_aux = fe.classify_highlight_span("主要方法", "red", focus_index=None, kp_context=kps[0])
    assert t_aux == "aux" and s_aux < 45 and r_aux
    t_core, s_core, r_core = fe.classify_highlight_span("server.xml", "ul", focus_index=None, kp_context=kps[0])
    assert t_core == "core" and s_core >= 72 and "习题答案命中" in r_core


def test_focus_engine_html_annotation_safety_and_auto_promote() -> None:
    from _core import focus_engine as fe

    idx = {
        "terms": {
            "get": {"term": "GET", "score": 92, "tier": "core", "reasons": ["习题答案命中", "易错点"], "count": 3, "kp_ids": ["1.1.1"]},
            "8080": {"term": "8080", "score": 88, "tier": "core", "reasons": ["核心考纲"], "count": 2, "kp_ids": ["1.1.1"]},
            "主要": {"term": "主要", "score": 0, "tier": "aux", "reasons": ["泛化填充词"], "count": 1, "kp_ids": ["1.1.1"]},
            "server.xml": {"term": "server.xml", "score": 90, "tier": "core", "reasons": ["习题答案命中"], "count": 2, "kp_ids": ["1.1.2"]},
            "core": {"term": "core", "score": 85, "tier": "core", "reasons": ["title=x"], "count": 2, "kp_ids": ["1.1.2"]},
        },
        "top_terms": [],
        "kp_auto_terms": {
            "1.1.1": ["GET", "8080"],
            "1.1.2": ["server.xml", "core"],
            "1.1.3": ["GET", "8080"],
        },
    }
    raw_html = (
        '<h1>GET 8080</h1><h2>GET</h2><h3>8080</h3>'
        '<pre>GET 8080 <span class="hl-red">GET</span></pre>'
        '<code>GET 8080</code>'
        '<script>const x = "GET 8080";</script>'
        '<style>.a{content:"GET 8080"}</style>'
        '<math><mi>GET</mi></math>'
        '<svg><text>GET 8080</text></svg>'
        '<a href="#g">GET 8080</a>'
        '<p>TARGET 与 getElementById 和 18080 不应误伤，但真实 GET 与 8080 应被自动提升；第二次 GET 保持原样。</p>'
        '<p><span class="note"><span class="hl-red">主要</span></span></p>'
    )
    out = fe.annotate_html_highlights(raw_html, idx, kp_context={"kp_id": "1.1.1", "exam_level": "core"})
    assert not audit_html(f"<div>{out}</div>").tag_errors
    # Protected regions untouched byte-for-byte
    for block in (
        "<h1>GET 8080</h1>",
        "<h2>GET</h2>",
        "<h3>8080</h3>",
        '<pre>GET 8080 <span class="hl-red">GET</span></pre>',
        "<code>GET 8080</code>",
        '<script>const x = "GET 8080";</script>',
        '<style>.a{content:"GET 8080"}</style>',
        "<math><mi>GET</mi></math>",
        "<svg><text>GET 8080</text></svg>",
        '<a href="#g">GET 8080</a>',
    ):
        assert block in out, f"Protected block mutated: {block}"
    # Nested highlight inside <span class="note"> annotated as aux with NO "一般提示" hover tooltip
    assert 'data-focus-tier="aux"' in out and "泛化填充词" in out and "一般提示" not in out
    assert re.search(r'<span\b[^>]*data-focus-tier="aux"[^>]*title=', out) is None
    # Word boundaries respected & at most 2 auto-promoted first occurrences
    assert "TARGET" in out and "getElementById" in out and "18080" in out
    assert out.count("hl-auto") == 2
    assert '第二次 GET 保持原样' in out
    # Idempotence
    assert fe.annotate_html_highlights(out, idx, kp_context={"kp_id": "1.1.1"}) == out

    # Attribute-injection guard: `core` must NOT match inside `data-focus-tier="core"` of server.xml!
    attr_guard = fe.annotate_html_highlights("<p>修改 server.xml 与 core 模块。</p>", idx, kp_context={"kp_id": "1.1.2"})
    assert not audit_html(f"<div>{attr_guard}</div>").tag_errors
    assert attr_guard.count("hl-auto") == 2

    # Dense KP (>=2 explicit highlights) gets ZERO auto-promotions
    dense = '<p><span class="hl-red">主要</span>与<span class="hl-underline"><code>GET</code></span>，正文 GET 和 8080。</p>'
    dense_out = fe.annotate_html_highlights(dense, idx, kp_context={"kp_id": "1.1.3"})
    assert "hl-auto" not in dense_out and not audit_html(f"<div>{dense_out}</div>").tag_errors


def test_prop_focus_engine_html_always_balanced_and_protected() -> None:
    from _core import focus_engine as fe

    rng = random.Random(20261230)
    idx = {
        "terms": {
            "get": {"term": "GET", "score": 90, "tier": "core", "reasons": ["core", "title"], "count": 4, "kp_ids": ["kp"]},
            "a&b": {"term": "A&B", "score": 84, "tier": "core", "reasons": ["span", "key"], "count": 2, "kp_ids": ["kp"]},
            "8080": {"term": "8080", "score": 80, "tier": "core", "reasons": ["核心"], "count": 2, "kp_ids": ["kp"]},
            "注意": {"term": "注意", "score": 0, "tier": "aux", "reasons": ["泛化填充词"], "count": 1, "kp_ids": ["kp"]},
        },
        "top_terms": [],
        "kp_auto_terms": {"kp": ["GET", "A&B"]},
    }
    protected_pool = [
        "<pre>GET A&amp;B 8080</pre>",
        "<code>GET &lt;T&gt; A&amp;B</code>",
        "<math><mi>GET</mi></math>",
        "<svg><text>GET 8080</text></svg>",
        "<h1>GET</h1>",
        "<h2>A&amp;B</h2>",
        "<h3>8080</h3>",
    ]
    prose_pool = [
        "<p>发送 GET 请求到 8080 端口，对比 A&amp;B。</p>",
        '<p><span class="hl-red">注意</span> TARGET getX 18080</p>',
        '<p><span class="note"><span class="hl-underline"><code>GET</code> 规则</span></span></p>',
        '<p><a href="#x">GET 8080</a> 与正常 GET 文本</p>',
        "<p>plain prose without terms</p>",
    ]
    for _ in range(180):
        prot = rng.sample(protected_pool, k=rng.randint(1, 4))
        prose = rng.choices(prose_pool, k=rng.randint(1, 4))
        chunks = prot + prose
        rng.shuffle(chunks)
        raw = "".join(chunks)
        out = fe.annotate_html_highlights(raw, idx, kp_context={"kp_id": "kp", "exam_level": "core"})
        assert not audit_html(f"<div>{out}</div>").tag_errors, f"Tag error for:\n{raw}\n->\n{out}"
        for p in prot:
            assert p in out, f"Protected tag modified: {p!r} in {out!r}"
        assert fe.annotate_html_highlights(out, idx, kp_context={"kp_id": "kp", "exam_level": "core"}) == out


def test_prep_slides_core_focus_and_template_boilerplate_filter(prep_mod, tmp_path: Path) -> None:
    # 10-slide deck: boilerplate red repeated 5/10 (50% >= 40%), boilerplate ul repeated 4/10 (40% >= 40%)
    slides = []
    for i in range(1, 11):
        reds = ["XX大学 内部讲义"] if i <= 5 else []
        uls = ["通用提示"] if i <= 4 else []
        if i in (2, 7):
            reds.append("server.xml")
        if i in (3, 8):
            uls.append("HttpServlet")
        if i == 4:
            reds.append("如下")
        slides.append({"page": i, "text": f"第{i}页 正文内容示例", "red_spans": reds, "underline_spans": uls, "bold_spans": []})
    txt, _ = prep_mod.build_compact_shard_text([{"file": "ch01_demo.pdf", "pages": 10, "slides": slides}], tmp_path)
    assert "!CORE_FOCUS:" in txt
    core_line = next(ln for ln in txt.splitlines() if ln.startswith("!CORE_FOCUS:"))
    assert "server.xml" in core_line and "HttpServlet" in core_line
    assert "XX大学 内部讲义" not in txt
    assert "通用提示" not in txt
    assert "如下" not in core_line

    # Short deck (< 6 slides) MUST NOT strip repeated terms at 50%
    short_slides = [
        {"page": i, "text": f"第{i}页 短课件", "red_spans": ["UTF-8"] if i <= 2 else [], "underline_spans": [], "bold_spans": []}
        for i in range(1, 5)
    ]
    stxt, _ = prep_mod.build_compact_shard_text([{"file": "short.pdf", "pages": 4, "slides": short_slides}], tmp_path)
    assert "UTF-8" in stxt and "!CORE_FOCUS: UTF-8" in stxt
