"""Comprehensive regression & integration tests for StarNote v5.0 (ppt-to-starnote-notes-v5)."""

from __future__ import annotations

import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import pymupdf as fitz
import pytest
from PIL import Image

from conftest import (
    V50_SCRIPTS_DIR,
    audit_html,
    make_oversized_pdf,
    make_rotated_pdf,
    make_synthetic_pptx,
    make_vector_diagram_pdf,
    run_cli,
)

V5_CLI = V50_SCRIPTS_DIR / "starnote_v5_cli.py"


def _ensure_v5_importable() -> None:
    sp = str(V50_SCRIPTS_DIR)
    if sp not in sys.path:
        sys.path.insert(0, sp)


def test_v5_cli_help_and_version():
    res = run_cli(V5_CLI, ["--help"], extra_pythonpath=V50_SCRIPTS_DIR)
    assert res.returncode == 0, res.stderr
    for sub in ("prep", "validate", "migrate", "diagram", "compile"):
        assert sub in res.stdout
    res_v = run_cli(V5_CLI, ["--version"], extra_pythonpath=V50_SCRIPTS_DIR)
    assert res_v.returncode == 0, res_v.stderr


def test_v5_native_pptx_speaker_notes_styles_tables_and_media(synthetic_pptx: Path, tmp_path: Path):
    _ensure_v5_importable()
    from starnote_v5.ingest.pptx_native import extract_pptx, format_pptx_shard_text

    assets_dir = tmp_path / "assets" / "ch01"
    deck = extract_pptx(synthetic_pptx, assets_dir=assets_dir, chapter_slug="ch01_lec")

    slides = deck.get("slides", [])
    assert len(slides) == 3

    # Slide 1: speaker notes + exact run-level underline/bold/red cues
    s1 = slides[0]
    assert "老师口头补充" in s1.get("speaker_notes", "")
    assert "期末必考大题" in s1.get("speaker_notes", "")
    clues = s1.get("emphasis_clues", {})
    assert any("下划线概念" in x for x in clues.get("underline", [])), f"Missing underline clue: {s1}"
    assert any("粗体术语" in x for x in clues.get("bold", [])), f"Missing bold clue: {s1}"
    assert any("标红必考点" in x for x in clues.get("red", [])), f"Missing red clue: {s1}"

    # Slide 2: native table + lossless embedded PNG + speaker notes
    s2 = slides[1]
    assert "归并排序稳定" in s2.get("speaker_notes", "")
    tables = s2.get("tables", [])
    assert len(tables) == 1
    assert tables[0]["headers"] == ["算法", "平均时间", "最坏时间"]
    assert len(tables[0]["rows"]) == 2
    images = s2.get("images", [])
    assert len(images) == 1
    img_file = assets_dir / Path(images[0]["file"]).name
    assert img_file.is_file(), f"Extracted PPTX media missing: {images}"
    with Image.open(img_file) as im:
        assert im.width == 320 and im.height == 200

    # Slide 3: LaTeX math preserved in shard text
    shard_txt = format_pptx_shard_text(deck, rel_asset_prefix="assets/ch01")
    assert "$E = mc^2$" in shard_txt
    assert "老师口头补充" in shard_txt
    assert "快速排序" in shard_txt


def test_v5_pdf_vector_clustering_crop_and_rotation_and_sharding(tmp_path: Path):
    _ensure_v5_importable()
    from starnote_v5.ingest.pdf_ingest import (
        cluster_vector_diagrams,
        extract_vector_diagram_crops,
        ingest_pdf,
        shard_pdf_page_ranges,
    )

    # 1) Vector diagram clustering excludes left prose column & header, crops right diagram region tightly
    vec_pdf = make_vector_diagram_pdf(tmp_path / "01_vec.pdf")
    doc = fitz.open(str(vec_pdf))
    try:
        page = doc[0]
        clusters = cluster_vector_diagrams(page)
        assert len(clusters) >= 1, "Expected vector diagram cluster to be detected on right half"
        # At least one cluster should sit in the right diagram region (x0 > 320) and be narrower than full page
        right_clusters = [r for r in clusters if r.x0 >= 320 and r.width < page.rect.width * 0.7]
        assert right_clusters, f"Expected tight right-half vector cluster excluding left text column, got: {clusters}"

        crop_dir = tmp_path / "vec_crops"
        crops = extract_vector_diagram_crops(page, crop_dir, prefix="p001")
        assert len(crops) >= 1
        crop_path = crop_dir / Path(crops[0]["file"]).name
        assert crop_path.is_file()
        with Image.open(crop_path) as im:
            assert im.width >= 100 and im.height >= 100
    finally:
        doc.close()

    # 2) Rotated PDF ingestion works cleanly
    rot_pdf = make_rotated_pdf(tmp_path / "02_rot.pdf", tmp_path)
    rot_deck = ingest_pdf(rot_pdf, assets_dir=tmp_path / "rot_assets", chapter_slug="ch02_rot")
    rot_pages = rot_deck.get("pages", [])
    assert len(rot_pages) == 3
    for s in rot_pages:
        assert "Rotated Slide" in s.get("text", "")

    # 3) Intra-PDF sharding helper
    ranges = shard_pdf_page_ranges(total_pages=75, max_pages_per_shard=30)
    assert len(ranges) == 3
    assert ranges[0][0] == 1 and ranges[-1][1] == 75


def test_v5_offline_latex_to_mathml_and_emphasis_isolation():
    _ensure_v5_importable()
    from starnote_v5.render.richtext_math import (
        analyze_emphasis,
        latex_to_mathml,
        render_rich_inline,
        strip_rich_markup,
    )

    # 1) Native offline MathML Core rendering for common LaTeX constructs
    mml_inline = latex_to_mathml(r"E = mc^2", display=False)
    assert "<math" in mml_inline and "<msup>" in mml_inline
    assert "cdn" not in mml_inline.lower() and "katex" not in mml_inline.lower() and "mathjax" not in mml_inline.lower()

    mml_block = latex_to_mathml(
        r"\sum_{i=1}^{n} \frac{\alpha + \beta}{\sqrt{n}} \le \infty \Rightarrow x \in \mathbb{R}",
        display=True,
    )
    assert 'display="block"' in mml_block
    assert "<mfrac>" in mml_block
    assert "<msqrt>" in mml_block
    assert "≤" in mml_block or "&#x2264;" in mml_block or "&le;" in mml_block
    assert "∞" in mml_block or "&#x221E;" in mml_block

    # 2) Emphasis isolation: math ($...$) and inline <code>...</code> are protected BEFORE ++/** /== parsing
    tricky = (
        "公式 $a**2 + ++x + a==b$ 与行内代码 <code>++i++</code> 和正文运算符 "
        "++obj.val、ptr->cnt++、a==b、2**3、x < 10 且 y > 5、vector<int>，"
        "最后突出 **++核心++** 与 ==必考==。"
    )
    html = render_rich_inline(tricky)
    assert "<math" in html
    assert "<code>++i++</code>" in html
    assert "++obj.val" in html
    assert "a==b" in html
    assert "2**3" in html
    assert "vector&lt;int&gt;" in html
    assert "x &lt; 10 且 y &gt; 5" in html
    assert "核心" in html and "必考" in html
    # Zero interleaved tags
    audit = audit_html(f"<div>{html}</div>")
    assert not audit.tag_errors, f"Malformed inline HTML from richtext_math: {audit.tag_errors} | HTML: {html}"

    # 3) Emphasis stats must not count math/code operators as prose emphasis
    stats = analyze_emphasis(tricky)
    assert len(stats["red"]) == 1, f"Expected only 1 red span ('必考'), got: {stats}"
    assert all("a==b" not in k for k in stats["red"])
    assert all("obj.val" not in k for k in stats["underline"])

    # 4) strip_rich_markup keeps operators intact
    plain = strip_rich_markup("++obj.val 且 x < 10 且 vector<int> 与 ++重点++")
    assert "++obj.val" in plain
    assert "x < 10" in plain
    assert "vector<int>" in plain
    assert "重点" in plain and "++重点++" not in plain


def test_v5_svg_diagram_engine_all_five_kinds_and_unique_ids(tmp_path: Path):
    _ensure_v5_importable()
    from starnote_v5.render.svg_diagrams import render_svg_diagram, validate_diagram_spec, wrap_cjk_text

    # CJK wrapping check
    wrapped = wrap_cjk_text("数据结构与操作系统核心调度机制深度解析", max_width_px=120, font_size=14.0)
    assert len(wrapped) >= 3

    specs = [
        {
            "kind": "card_grid",
            "title": "三种调度算法对比",
            "subtitle": "时间片与响应时间权衡",
            "cards": [
                {"title": "FCFS", "items": ["先来先服务", "非抢占式，可能护航效应"]},
                {"title": "SJF", "items": ["短作业优先", "平均等待时间最优"]},
                {"title": "RR", "items": ["时间片轮转", "兼顾公平与交互响应"]},
            ],
        },
        {
            "kind": "flow",
            "title": "编译前端流水线",
            "nodes": [
                {"title": "词法分析", "desc": "输出 Token 流"},
                {"title": "语法分析", "desc": "构造 AST"},
                {"title": "语义检查", "desc": "类型与作用域验证"},
            ],
        },
        {
            "kind": "compare_table",
            "title": "TCP vs UDP 对比",
            "headers": ["维度", "TCP", "UDP"],
            "rows": [
                ["连接性", "面向连接（三次握手）", "无连接"],
                ["可靠性", "可靠传输、重传与流控", "尽最大努力交付"],
            ],
        },
        {
            "kind": "architecture",
            "title": "操作系统分层架构",
            "layers": [
                {"name": "应用层", "desc": "用户进程与 Shell"},
                {"name": "系统调用接口", "desc": "POSIX / Win32 API"},
                {"name": "内核层", "desc": "进程、内存、文件系统、驱动"},
            ],
        },
        {
            "kind": "timeline",
            "title": "HTTP 协议演进时间线",
            "events": [
                {"time": "1997", "title": "HTTP/1.1", "desc": "持久连接与管线化"},
                {"time": "2015", "title": "HTTP/2", "desc": "二进制分帧与多路复用"},
                {"time": "2022", "title": "HTTP/3", "desc": "基于 QUIC/UDP 零队头阻塞"},
            ],
        },
    ]

    all_ids: list[str] = []
    for sp in specs:
        assert not validate_diagram_spec(sp), f"Valid spec rejected: {sp}"
        svg = render_svg_diagram(sp)
        root = ET.fromstring(svg)
        assert root.tag.endswith("svg")
        vb = [float(x) for x in root.attrib["viewBox"].split()]
        assert len(vb) == 4 and vb[2] > 0 and vb[3] > 0
        for el in root.iter():
            if "id" in el.attrib:
                all_ids.append(el.attrib["id"])

    # Unique per-diagram marker/defs IDs so multiple SVGs on one HTML page never collide
    assert len(all_ids) == len(set(all_ids)), f"Colliding SVG element IDs across diagrams: {all_ids}"

    # CLI diagram subcommand smoke
    spec_file = tmp_path / "flow_spec.json"
    out_svg = tmp_path / "flow_out.svg"
    spec_file.write_text(json.dumps(specs[1], ensure_ascii=False), encoding="utf-8")
    res = run_cli(V5_CLI, ["diagram", str(spec_file), str(out_svg)], extra_pythonpath=V50_SCRIPTS_DIR)
    assert res.returncode == 0, res.stderr
    assert out_svg.is_file()
    ET.fromstring(out_svg.read_text(encoding="utf-8"))


def test_v5_migrate_v4_to_v5_validate_and_e2e_pdf_and_web(boundary_v4_ws: dict[str, Any], tmp_path: Path):
    ws = boundary_v4_ws["workspace"]
    v5_chapters_dir = ws / "_meta_v5" / "chapters"
    v5_meta_dir = ws / "_meta_v5"
    v5_meta_dir.mkdir(parents=True, exist_ok=True)

    # 1) CLI migrate directory from v4 chapters -> v5 chapters
    res_mig = run_cli(
        V5_CLI,
        ["migrate", str(boundary_v4_ws["chapters_dir"]), str(v5_chapters_dir)],
        extra_pythonpath=V50_SCRIPTS_DIR,
    )
    assert res_mig.returncode == 0, f"migrate failed:\n{res_mig.stdout}\n{res_mig.stderr}"

    v5_ch01_path = v5_chapters_dir / "ch01.json"
    v5_ch02_path = v5_chapters_dir / "ch02.json"
    assert v5_ch01_path.is_file() and v5_ch02_path.is_file()

    ch01_v5 = json.loads(v5_ch01_path.read_text(encoding="utf-8"))
    assert ch01_v5.get("schema_version") == 5
    kp1 = ch01_v5["sections"][0]["knowledge_points"][0]
    assert isinstance(kp1.get("blocks"), list) and len(kp1["blocks"]) >= 3

    # Enrich migrated v5 chapter with v5-native features: LaTeX math formula, teacher_notes, inline svg_diagram
    kp1["teacher_notes"] = ["老师补充：注意前置自增与后置自增的性能差异，期末必考。"]
    kp1["blocks"].append(
        {
            "type": "formula",
            "title": "渐近收敛公式",
            "items": [r"$$\sum_{i=1}^{n} \frac{1}{i^2} = \frac{\pi^2}{6}$$"],
        }
    )
    kp1["blocks"].append(
        {
            "type": "svg_diagram",
            "caption": "图1.2 内联矢量调度流程图",
            "spec": {
                "kind": "flow",
                "title": "表达式求值流水线",
                "nodes": [
                    {"title": "词法扫描", "desc": "识别 ++ 与 =="},
                    {"title": "MathML 隔离", "desc": "保护 $...$ 公式"},
                    {"title": "安全渲染", "desc": "输出合法 HTML"},
                ],
            },
        }
    )
    v5_ch01_path.write_text(json.dumps(ch01_v5, ensure_ascii=False, indent=2), encoding="utf-8")

    # Migrate course_config.json as well
    v5_cfg_path = v5_meta_dir / "course_config.json"
    res_mig_cfg = run_cli(
        V5_CLI,
        ["migrate", str(boundary_v4_ws["config_path"]), str(v5_cfg_path)],
        extra_pythonpath=V50_SCRIPTS_DIR,
    )
    assert res_mig_cfg.returncode == 0, res_mig_cfg.stderr

    # 2) Strict v5 validation
    res_val = run_cli(
        V5_CLI,
        [
            "validate",
            "--workspace", str(ws),
            "--meta-dir", str(v5_meta_dir),
            "--data-dir", str(v5_chapters_dir),
            "--config", str(v5_cfg_path),
            "--all",
        ],
        extra_pythonpath=V50_SCRIPTS_DIR,
    )
    assert res_val.returncode == 0, f"v5 validate failed:\n{res_val.stdout}\n{res_val.stderr}"

    # 3) E2E v5 compile: A4 PDF + next-gen interactive offline Web App + --verify
    out_dir = tmp_path / "v5_out"
    out_dir.mkdir()
    res_cmp = run_cli(
        V5_CLI,
        [
            "compile",
            "--workspace", str(ws),
            "--meta-dir", str(v5_meta_dir),
            "--data-dir", str(v5_chapters_dir),
            "--config", str(v5_cfg_path),
            "--out-dir", str(out_dir),
            "--outline-depth", "3",
            "--web",
            "--verify",
        ],
        timeout=180,
        extra_pythonpath=V50_SCRIPTS_DIR,
    )
    assert res_cmp.returncode == 0, f"v5 compile failed:\n{res_cmp.stdout}\n{res_cmp.stderr}"

    pdfs = sorted(out_dir.glob("*.pdf"))
    htmls = sorted(out_dir.glob("*.html"))
    assert pdfs, f"No v5 PDF generated in {out_dir}"
    assert htmls, f"No v5 Web HTML generated in {out_dir}"

    # 4) Verify Web HTML: self-contained, MathML, inline SVG, localStorage mastery, blind quiz, search, zero DOM bugs
    html_text = htmls[0].read_text(encoding="utf-8")
    audit = audit_html(html_text)
    assert not audit.tag_errors, f"v5 Web HTML tag errors: {audit.tag_errors[:10]}"
    assert not audit.duplicate_ids, f"v5 Web HTML duplicate DOM IDs: {audit.duplicate_ids[:10]}"
    assert not audit.unsafe_ids, f"v5 Web HTML unsafe DOM IDs: {audit.unsafe_ids[:10]}"
    assert not audit.broken_anchors, f"v5 Web HTML broken internal anchors: {audit.broken_anchors[:10]}"

    # Zero external CDN script/stylesheet links
    assert not re.search(r'<script[^>]+src=["\']https?://', html_text, re.I), "External CDN <script> forbidden!"
    assert not re.search(r'<link[^>]+href=["\']https?://', html_text, re.I), "External CDN <link> forbidden!"

    # Offline MathML + inline SVG + teacher notes + interactive study features
    assert "<math" in html_text and "<mfrac>" in html_text
    assert "<svg" in html_text and "表达式求值流水线" in html_text
    assert "老师补充" in html_text
    assert "localStorage" in html_text, "Missing localStorage mastery persistence hooks in v5 Web App"

    # 5) Verify A4 PDF: multi-page, valid native /Outlines, X=0 destination
    doc = fitz.open(str(pdfs[0]))
    try:
        assert doc.page_count >= 2, f"Expected multi-page v5 PDF, got {doc.page_count}"
        toc = doc.get_toc(simple=False)
        assert len(toc) >= 4, f"Expected multi-level v5 PDF outlines, got {toc}"
        levels = {item[0] for item in toc}
        assert 1 in levels and 2 in levels
        for lvl, title, page_no, dest in toc:
            if isinstance(dest, dict) and "to" in dest and dest["to"] is not None:
                pt = dest["to"]
                x_val = pt.x if hasattr(pt, "x") else pt[0]
                assert abs(float(x_val)) <= 2.0, f"v5 bookmark {title!r} has non-zero X offset {x_val}"
    finally:
        doc.close()


def test_v5_cli_prep_on_mixed_pptx_and_pdf_workspace(tmp_path: Path):
    ws = tmp_path / "v5_mixed_ws"
    ws.mkdir()
    make_synthetic_pptx(ws / "01_slides.pptx", tmp_path)
    make_vector_diagram_pdf(ws / "02_vectors.pdf")

    res = run_cli(
        V5_CLI,
        ["prep", "--workspace", str(ws)],
        timeout=120,
        extra_pythonpath=V50_SCRIPTS_DIR,
    )
    assert res.returncode == 0, f"v5 prep failed:\n{res.stdout}\n{res.stderr}"
    shards_dir = ws / ".tmp" / "notes_build" / "shards"
    assert shards_dir.is_dir()
    shard_files = list(shards_dir.glob("*.txt"))
    assert len(shard_files) >= 2, f"Expected shard texts for both decks, got: {shard_files}"


def test_v5_validator_negative_cases_code_lazy_and_path_traversal(boundary_v4_ws: dict[str, Any]):
    _ensure_v5_importable()
    from starnote_v5.schema.migrate import migrate_v4_chapter_to_v5
    from starnote_v5.schema.validator import validate_chapter_v5

    ws = boundary_v4_ws["workspace"]
    ch01_v4 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))
    ch01_v5 = migrate_v4_chapter_to_v5(ch01_v4)

    # Valid migrated chapter passes cleanly (keeps '# include <stdio.h>', '战略。', uncertainties '见PPT')
    res_ok = validate_chapter_v5(ch01_v5, "ch01.json", ws)
    assert res_ok.ok, f"Unexpected errors on valid v5 chapter: {res_ok.errors}"

    # 1) Lazy '// 略。' inside code block MUST fail
    bad_code = json.loads(json.dumps(ch01_v5))
    code_blk = next(b for b in bad_code["sections"][0]["knowledge_points"][0]["blocks"] if b["type"] == "code")
    code_blk["code"] = "int f() {\n    // 略。\n    return 0;\n}"
    res_bad_code = validate_chapter_v5(bad_code, "ch01_bad_code.json", ws)
    assert not res_bad_code.ok, "Lazy '// 略。' inside v5 code block must fail validation"

    # 2) Path traversal '..' in figure block MUST fail
    bad_fig = json.loads(json.dumps(ch01_v5))
    fig_blk = next(b for b in bad_fig["sections"][0]["knowledge_points"][0]["blocks"] if b["type"] == "figure")
    fig_blk["file"] = "../escape.png"
    res_bad_fig = validate_chapter_v5(bad_fig, "ch01_bad_fig.json", ws)
    assert not res_bad_fig.ok, "Path traversal '..' in v5 figure block must fail validation"

    # 3) Bool total_slides=True MUST fail
    bad_bool = json.loads(json.dumps(ch01_v5))
    bad_bool["total_slides"] = True
    res_bad_bool = validate_chapter_v5(bad_bool, "ch01_bad_bool.json", ws)
    assert not res_bad_bool.ok, "Boolean total_slides=True must fail v5 validation"

