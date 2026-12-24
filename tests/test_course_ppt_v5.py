"""Unified flagship regression & integration tests for course ppt v6 (legacy v5 filename preserved)."""

from __future__ import annotations

import copy
import json
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Any

import pymupdf as fitz
import pytest
from PIL import Image

from conftest import (
    SCRIPTS_DIR,
    audit_html,
    load_script_module,
    make_rotated_pdf,
    make_synthetic_pptx,
    make_vector_diagram_pdf,
    run_cli,
)

PREP_SCRIPT = SCRIPTS_DIR / "prep_slides.py"
VALIDATOR_SCRIPT = SCRIPTS_DIR / "schema_validator.py"
COMPILER_SCRIPT = SCRIPTS_DIR / "doc_compiler.py"


def _ensure_core_importable() -> None:
    sp = str(SCRIPTS_DIR)
    if sp not in sys.path:
        sys.path.insert(0, sp)


def test_native_pptx_extraction_and_prep_cli_mixed_workspace(tmp_path: Path):
    _ensure_core_importable()
    from _core.pptx_native import extract_pptx, format_pptx_shard_text

    ws = tmp_path / "mixed_ws"
    ws.mkdir()
    pptx_path = make_synthetic_pptx(ws / "01_slides.pptx", tmp_path)
    make_vector_diagram_pdf(ws / "02_vectors.pdf")

    # 1) Direct native PPTX extraction check
    assets_dir = tmp_path / "direct_assets" / "ch01"
    deck = extract_pptx(pptx_path, assets_dir=assets_dir, chapter_slug="ch01_lec")
    slides = deck["slides"]
    assert len(slides) == 3
    assert "老师口头补充" in slides[0]["speaker_notes"]
    clues = slides[0]["emphasis_clues"]
    assert any("下划线概念" in x for x in clues["underline"])
    assert any("粗体术语" in x for x in clues["bold"])
    assert any("标红必考点" in x for x in clues["red"])
    assert len(slides[1]["tables"]) == 1
    assert slides[1]["tables"][0]["headers"] == ["算法", "平均时间", "最坏时间"]
    img_file = assets_dir / Path(slides[1]["images"][0]["file"]).name
    assert img_file.is_file()
    with Image.open(img_file) as im:
        assert im.size == (320, 200)
    direct_txt = format_pptx_shard_text(deck, rel_asset_prefix="assets/ch01/")
    assert "!NOTE:" in direct_txt and "!TABLE" in direct_txt and "$E = mc^2$" in direct_txt

    # 2) CLI --index-only supports native .pptx
    res_idx = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--index-only"])
    assert res_idx.returncode == 0, f"{res_idx.stdout}\n{res_idx.stderr}"
    inv = json.loads((ws / ".tmp" / "notes_build" / "inventory_summary.json").read_text(encoding="utf-8"))
    assert inv["total_pdfs"] == 2
    assert any(f.get("source_type") == "pptx_native" for f in inv["files"])

    # 3) CLI full prep on mixed .pptx + .pdf workspace
    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"], timeout=120)
    assert res.returncode == 0, f"prep failed:\n{res.stdout}\n{res.stderr}"

    manifest = json.loads((ws / ".tmp" / "notes_build" / "shards" / "manifest.json").read_text(encoding="utf-8"))
    ch1_shard = manifest["chapters"]["1"]["shards"][0]
    assert "pptx_native" in ch1_shard["source_types"]
    assert ch1_shard["slides_with_notes"] == 3
    ch1_txt = (ws / ch1_shard["text_file"]).read_text(encoding="utf-8")
    assert "!NOTE:" in ch1_txt and "老师口头补充" in ch1_txt
    assert "!TABLE" in ch1_txt and "快速排序" in ch1_txt
    assert "!RED:" in ch1_txt and "!UL:" in ch1_txt and "!BOLD:" in ch1_txt
    assert "!FIG:" in ch1_txt

    ch2_raw = json.loads((ws / ".tmp" / "notes_build" / "raw_slides" / "ch02.json").read_text(encoding="utf-8"))
    ch2_slide = ch2_raw["files"][0]["slides"][0]
    assert ch2_slide["figure_kind"] == "pdf_vector_crop"
    assert len(ch2_slide["extracted_figures"]) >= 1

    # 4) Same-stem .pptx + .pdf prefers native .pptx by default
    same_ws = tmp_path / "same_stem_ws"
    same_ws.mkdir()
    make_synthetic_pptx(same_ws / "01_lec.pptx", tmp_path)
    make_vector_diagram_pdf(same_ws / "01_lec.pdf")
    res_pref = run_cli(PREP_SCRIPT, ["--workspace", str(same_ws), "--index-only"])
    assert res_pref.returncode == 0, res_pref.stderr
    inv_pref = json.loads((same_ws / ".tmp" / "notes_build" / "inventory_summary.json").read_text(encoding="utf-8"))
    assert inv_pref["total_pdfs"] == 1
    assert inv_pref["files"][0]["source_type"] == "pptx_native"

    # --prefer-pdf overrides back to PDF
    res_pdf = run_cli(PREP_SCRIPT, ["--workspace", str(same_ws), "--index-only", "--prefer-pdf"])
    assert res_pdf.returncode == 0, res_pdf.stderr
    inv_pdf = json.loads((same_ws / ".tmp" / "notes_build" / "inventory_summary.json").read_text(encoding="utf-8"))
    assert inv_pdf["total_pdfs"] == 1
    assert inv_pdf["files"][0]["source_type"] == "pdf"


def test_pdf_vector_clustering_tight_crop_and_rotation_aware(tmp_path: Path):
    prep_mod = load_script_module(PREP_SCRIPT, "v5_prep_vec", extra_sys_path=SCRIPTS_DIR)

    # Normal slide: exclude left prose column & header, crop right vector diagram tightly
    vec_pdf = make_vector_diagram_pdf(tmp_path / "01_vec.pdf")
    doc = fitz.open(str(vec_pdf))
    try:
        page = doc[0]
        clusters = prep_mod.cluster_vector_diagrams(page)
        assert clusters
        right_clusters = [r for r in clusters if r.x0 >= 320 and r.width < page.rect.width * 0.7]
        assert right_clusters, f"Expected tight right-half cluster, got: {clusters}"
        crops = prep_mod.extract_vector_diagram_crops(page, tmp_path / "crops", prefix="p001")
        assert len(crops) >= 1
        assert (tmp_path / "crops" / crops[0]["file"]).is_file()
    finally:
        doc.close()

    # Rotated 90° slide: cluster bbox must stay in rotated visual page.rect coords
    rot_vec_pdf = tmp_path / "02_rot_vec.pdf"
    d = fitz.open()
    pg = d.new_page(width=720, height=540)
    sh = pg.new_shape()
    for bx in (fitz.Rect(380, 120, 500, 180), fitz.Rect(540, 120, 660, 180), fitz.Rect(460, 260, 580, 320)):
        sh.draw_rect(bx)
    sh.draw_line(fitz.Point(500, 150), fitz.Point(540, 150))
    sh.draw_line(fitz.Point(440, 180), fitz.Point(520, 260))
    sh.finish(color=(0.1, 0.35, 0.2), fill=(0.9, 0.96, 0.92), width=1.8)
    sh.commit()
    pg.set_rotation(90)
    d.save(str(rot_vec_pdf))
    d.close()

    d2 = fitz.open(str(rot_vec_pdf))
    try:
        p2 = d2[0]
        r_clusters = prep_mod.cluster_vector_diagrams(p2)
        assert r_clusters, "Expected rotation-aware cluster on /Rotate 90 page"
        for rc in r_clusters:
            assert p2.rect.contains(rc) or (rc & p2.rect) == rc
    finally:
        d2.close()


def test_offline_latex_to_mathml_and_atomic_emphasis_isolation():
    _ensure_core_importable()
    from _core.rich_text import (
        analyze_emphasis,
        collect_emphasis_stats,
        latex_to_mathml,
        render_rich_block,
        render_rich_inline,
        strip_rich_markup,
    )

    mml_inline = latex_to_mathml(r"E = mc^2", display=False)
    assert "<math" in mml_inline and "<msup>" in mml_inline
    assert "cdn" not in mml_inline.lower() and "katex" not in mml_inline.lower()

    mml_block = latex_to_mathml(
        r"\sum_{i=1}^{n} \frac{\alpha + \beta}{\sqrt{n}} \le \infty \Rightarrow x \in \mathbb{R}",
        display=True,
    )
    assert 'display="block"' in mml_block
    assert "<mfrac>" in mml_block and "<msqrt>" in mml_block
    assert "≤" in mml_block and "∞" in mml_block

    # Atomic isolation: math, escaped dollar, currency, inline code, C/C++/Python operators, nested emphasis
    tricky = (
        r"价格 \$10 与 $5 和 $10；公式 $a**2 + ++x + a==b$ 与行内代码 <code>++i++</code> 和运算符 "
        "++obj.val、ptr->cnt++、a==b、2**3、x < 10 且 y > 5、vector<int>，突出 **++核心++** 与 ==必考==。"
    )
    html = render_rich_inline(tricky)
    assert "<math" in html
    assert "$10" in html and "$5 和 $10" in html
    assert "<code>++i++</code>" in html
    assert "++obj.val" in html
    assert "a==b" in html
    assert "2**3" in html
    assert "vector&lt;int&gt;" in html
    assert "x &lt; 10 且 y &gt; 5" in html
    assert "核心" in html and "必考" in html
    audit = audit_html(f"<div>{html}</div>")
    assert not audit.tag_errors, f"Malformed inline HTML: {audit.tag_errors} | {html}"

    # Stats ignore math/code operators and never double-count nested wrappers
    stats = analyze_emphasis(tricky)
    assert stats["red"] == ["必考"], f"Unexpected red stats: {stats}"
    assert all("a==b" not in k for k in stats["red"])
    assert all("obj.val" not in k for k in stats["underline"])
    bc, uc, rc = Counter(), Counter(), Counter()
    collect_emphasis_stats("$$\\frac{a}{b}$$", bc, uc, rc)
    assert not bc and not uc and not rc

    # Standalone display math block
    blk_html = render_rich_block(r"$$\sum_{i=1}^{n} \frac{1}{i^2} = \frac{\pi^2}{6}$$")
    assert "math-display-wrap" in blk_html and 'display="block"' in blk_html

    plain = strip_rich_markup("++obj.val 且 $E=mc^2$ 且 vector<int> 与 ++重点++")
    assert "++obj.val" in plain and "E=mc^2" in plain and "vector<int>" in plain
    assert "重点" in plain and "++重点++" not in plain


def test_svg_spec_engine_anti_redundancy_and_validator(boundary_v4_ws: dict[str, Any]):
    _ensure_core_importable()
    from _core.svg_diagrams import lint_diagram_spec, render_svg_diagram, validate_diagram_spec, wrap_cjk_text

    val_mod = load_script_module(VALIDATOR_SCRIPT, "v5_validator_svg", extra_sys_path=SCRIPTS_DIR)

    assert len(wrap_cjk_text("数据结构与操作系统核心调度机制深度解析", max_width_px=120, font_size=14.0)) >= 3

    specs = [
        {"kind": "card_grid", "title": "三类模型", "cards": [{"title": "A", "desc": "短标签"}, {"title": "B", "desc": "短标签"}]},
        {"kind": "flow", "title": "请求链路", "nodes": [{"label": "浏览器", "desc": "发 HTTP"}, {"label": "Servlet", "desc": "处理业务"}]},
        {"kind": "compare_table", "title": "对比", "headers": ["项", "TCP", "UDP"], "rows": [["连接", "有", "无"]]},
        {"kind": "architecture", "title": "分层", "layers": [{"name": "应用层", "components": ["HTTP", "DNS"]}]},
        {"kind": "timeline", "title": "演进", "events": [{"time": "1997", "title": "HTTP/1.1", "desc": "持久连接"}]},
    ]
    all_ids: list[str] = []
    for idx, sp in enumerate(specs):
        assert not validate_diagram_spec(sp)
        svg = render_svg_diagram(sp, uid_salt=f"t{idx}")
        root = ET.fromstring(svg)
        assert root.tag.endswith("svg")
        for el in root.iter():
            if "id" in el.attrib:
                all_ids.append(el.attrib["id"])
    assert len(all_ids) == len(set(all_ids))

    # Identical flow specs with different uid_salt must produce distinct marker IDs
    s1 = render_svg_diagram(specs[1], uid_salt="s1")
    s2 = render_svg_diagram(specs[1], uid_salt="s2")
    ids1 = {el.attrib["id"] for el in ET.fromstring(s1).iter() if "id" in el.attrib}
    ids2 = {el.attrib["id"] for el in ET.fromstring(s2).iter() if "id" in el.attrib}
    assert ids1.isdisjoint(ids2)

    # Anti-redundancy warnings
    assert any("compare_table" in w for w in lint_diagram_spec(specs[2]))
    bloated_cards = {"kind": "card_grid", "cards": [{"title": f"卡片{i}", "desc": "复述正文" * 20} for i in range(5)]}
    b_warns = lint_diagram_spec(bloated_cards)
    assert any("卡片过多" in w for w in b_warns)
    assert any("过长" in w for w in b_warns)
    assert any("总字数偏胖" in w for w in b_warns)
    fat_flow = {"kind": "flow", "nodes": [{"label": "非常非常长的节点标题超过二十六个汉字的写法测试测试测试测试", "desc": "ok"}]}
    assert any("label 过长" in w for w in lint_diagram_spec(fat_flow))

    # Validator integration on aux_figures[].svg_spec
    ws = boundary_v4_ws["workspace"]
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))
    ch01["sections"][0]["knowledge_points"][0]["aux_figures"] = [
        {"caption": "非原图 · 简化流程", "after": "mechanism", "svg_spec": specs[1]},
        {"caption": "非原图 · 对比警示测试", "after": "mechanism", "svg_spec": specs[2]},
    ]
    errs, warns, *_ = val_mod.validate_shard(ch01, "ch01_svg.json", ws)
    assert not errs, f"Valid inline svg_spec without file must pass: {errs}"
    assert any("compare_table" in w for w in warns)

    # Negative: missing '非原图', invalid kind, missing both file & svg_spec
    bad_cap = copy.deepcopy(ch01)
    bad_cap["sections"][0]["knowledge_points"][0]["aux_figures"] = [{"caption": "流程图", "svg_spec": specs[1]}]
    assert val_mod.validate_shard(bad_cap, "bad_cap.json", ws)[0]

    bad_kind = copy.deepcopy(ch01)
    bad_kind["sections"][0]["knowledge_points"][0]["aux_figures"] = [{"caption": "非原图", "svg_spec": {"kind": "pie"}}]
    assert val_mod.validate_shard(bad_kind, "bad_kind.json", ws)[0]

    bad_empty = copy.deepcopy(ch01)
    bad_empty["sections"][0]["knowledge_points"][0]["aux_figures"] = [{"caption": "非原图 · 空"}]
    assert val_mod.validate_shard(bad_empty, "bad_empty.json", ws)[0]


def test_course_ppt_v5_e2e_mathml_svg_interactive_quiz_and_print_light(boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    ch01_path = boundary_v4_ws["ch01_path"]
    ch01 = json.loads(ch01_path.read_text(encoding="utf-8"))
    kp1 = ch01["sections"][0]["knowledge_points"][0]
    kp1["teacher_notes"] = ["讲师口头补充：期末必考前置/后置自增与公式推导。"]
    kp1["formulas"] = [r"$$\sum_{i=1}^{n} \frac{1}{i^2} = \frac{\pi^2}{6}$$", r"时间复杂度 $T(n) = O(n \log n)$"]
    # Two identical flow svg_specs to guarantee uid_salt deduplication prevents duplicate DOM IDs
    flow_spec = {
        "kind": "flow",
        "title": "编译校验流程",
        "nodes": [
            {"label": "词法隔离", "desc": "保护公式与代码"},
            {"label": "矢量渲染", "desc": "输出内联 SVG"},
            {"label": "PDF 导出", "desc": "写入分层书签"},
        ],
    }
    kp1["aux_figures"] = [
        {"caption": "非原图 · 渲染流水线 A", "after": "mechanism", "svg_spec": flow_spec},
        {"caption": "非原图 · 渲染流水线 B", "after": "formulas", "svg_spec": flow_spec},
    ]
    kp1["exercises"][0]["teacher_hint"] = "答题时写清左值约束条件。"
    ch01_path.write_text(json.dumps(ch01, ensure_ascii=False, indent=2), encoding="utf-8")

    res_val = run_cli(
        VALIDATOR_SCRIPT,
        [
            "--workspace", str(ws),
            "--meta-dir", str(boundary_v4_ws["meta_dir"]),
            "--data-dir", str(boundary_v4_ws["chapters_dir"]),
            "--config", str(boundary_v4_ws["config_path"]),
            "--all",
        ],
    )
    assert res_val.returncode == 0, f"validate failed:\n{res_val.stdout}\n{res_val.stderr}"

    res_cmp = run_cli(
        COMPILER_SCRIPT,
        [
            "--workspace", str(ws),
            "--meta-dir", str(boundary_v4_ws["meta_dir"]),
            "--data-dir", str(boundary_v4_ws["chapters_dir"]),
            "--config", str(boundary_v4_ws["config_path"]),
            "--web",
            "--outline-depth", "3",
            "--verify",
        ],
        timeout=180,
    )
    assert res_cmp.returncode == 0, f"compile failed:\n{res_cmp.stdout}\n{res_cmp.stderr}"

    pdf_path = next(ws.glob("TestCourse*.pdf"))
    html_path = next(ws.glob("TestCourse*.html"))
    html_text = html_path.read_text(encoding="utf-8")

    # HTML well-formedness & zero duplicate IDs (including repeated SVG marker IDs!)
    audit = audit_html(html_text)
    assert not audit.tag_errors, f"Tag errors: {audit.tag_errors[:10]}"
    assert not audit.duplicate_ids, f"Duplicate DOM IDs: {audit.duplicate_ids[:10]}"
    assert not audit.unsafe_ids, f"Unsafe DOM IDs: {audit.unsafe_ids[:10]}"
    assert not audit.broken_anchors, f"Broken anchors: {audit.broken_anchors[:10]}"

    # Offline MathML, SVG, teacher notes/hints, zero CDN
    assert not re.search(r'<script[^>]+src=["\']https?://', html_text, re.I)
    assert not re.search(r'<link[^>]+href=["\']https?://', html_text, re.I)
    assert "<math" in html_text and "<mfrac>" in html_text
    assert html_text.count('class="sn-svg-diagram"') == 2
    assert "讲师口头补充" in html_text and "答题时写清左值约束条件" in html_text

    # Interactive offline quiz controls & print force-light
    for token in (
        "blindQuizBtn", "dashCard", "dashWrongCount", "dashProgFill", "btnExportProgress",
        "selChapter", "selLevel", "selOrigin", "selStatus", "btnResetFilters",
        "data-kp-mastery", "data-grade-ex", 'data-origin="original"', 'data-origin="mock"',
        "localStorage", 'html[data-theme="dark"], html[data-theme="sepia"]',
        'body.blind-quiz .answer-panel',
    ):
        assert token in html_text, f"Missing v6 interactive/print feature token: {token}"

    # Verify embedded JS syntax via node --check
    m_js = re.search(r"<script>(.*?)</script>", html_text, re.S)
    assert m_js is not None
    tmp_js = ws / "_chk_v5.js"
    tmp_js.write_text(m_js.group(1), encoding="utf-8")
    nres = subprocess.run(["node", "--check", str(tmp_js)], capture_output=True, text=True)
    assert nres.returncode == 0, f"Embedded JS syntax error: {nres.stderr}"

    # Verify PDF outlines
    doc = fitz.open(str(pdf_path))
    try:
        assert doc.page_count >= 2
        toc = doc.get_toc(simple=False)
        assert {r[0] for r in toc} >= {1, 2}
        for _lvl, title, _pg, dest in toc:
            if isinstance(dest, dict) and dest.get("to") is not None:
                assert abs(float(dest["to"].x)) <= 2.0, f"Non-zero X on bookmark {title!r}"
    finally:
        doc.close()


def test_no_future_warning_and_parallel_export_and_state_warn(tmp_path: Path, capsys) -> None:
    """Verify zero fitz FutureWarning, deterministic parallel export_web_images, and visible corrupt-state warn."""
    # 1. Zero FutureWarning when importing core PDF modules in fresh interpreter
    code = (
        f"import sys, warnings; sys.path.insert(0, {str(SCRIPTS_DIR)!r}); "
        "warnings.simplefilter('error', FutureWarning); "
        "import prep_slides, doc_compiler, _core.pdf_outline"
    )
    res = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True)
    assert res.returncode == 0, f"Unexpected FutureWarning on import:\n{res.stderr}"

    # 2. Parallel export_web_images deterministic + cache reuse
    sys.path.insert(0, str(SCRIPTS_DIR))
    from PIL import Image
    from _core import web_render
    from _core import state_io

    ws = tmp_path / "ws"
    assets = ws / "assets"
    assets.mkdir(parents=True)
    rels = []
    for i in range(6):
        p = assets / f"fig_{i}.png"
        Image.new("RGB", (240 + i * 20, 120 + i * 10), (40 * i, 120, 200)).save(p)
        rels.append(f"assets/fig_{i}.png")
    chapters = [{"sections": [{"knowledge_points": [{"original_images": [{"file": r} for r in rels]}]}]}]

    meta_single, miss_s = web_render.export_web_images(
        chapters, ws, None, "web", single_file=True, for_pdf=False
    )
    assert miss_s == []
    assert list(meta_single.keys()) == sorted(rels)
    assert all(m["src"].startswith("data:image/") and m["w"] >= 240 for m in meta_single.values())

    pdf_res_dir = tmp_path / "pdf_imgs"
    meta_p1, miss_p1 = web_render.export_web_images(
        chapters, ws, pdf_res_dir, "pdf_imgs", single_file=False, for_pdf=True
    )
    meta_p2, miss_p2 = web_render.export_web_images(
        chapters, ws, pdf_res_dir, "pdf_imgs", single_file=False, for_pdf=True
    )
    assert miss_p1 == [] and miss_p2 == []
    assert list(meta_p1.keys()) == list(meta_p2.keys()) == sorted(rels)
    assert all(meta_p1[r]["w"] == meta_p2[r]["w"] and meta_p1[r]["out_file"].exists() for r in rels)

    # 3. Corrupt build_state.json logs visible warning to stderr instead of silent pass
    meta_dir = tmp_path / "meta"
    meta_dir.mkdir()
    (meta_dir / "build_state.json").write_text("{corrupt json", encoding="utf-8")
    capsys.readouterr()
    st = state_io.load_build_state(meta_dir)
    err = capsys.readouterr().err
    assert isinstance(st, dict) and "compiled" in st
    assert "[WARN]" in err
