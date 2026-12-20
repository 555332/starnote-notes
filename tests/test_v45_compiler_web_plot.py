"""Comprehensive regression tests for v4.5 doc_compiler.py, web_exporter.py, and plot_style.py."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pymupdf as fitz
import pytest

from conftest import V45_SCRIPTS_DIR, audit_html, load_script_module, run_cli

COMPILER_SCRIPT = V45_SCRIPTS_DIR / "doc_compiler.py"
WEB_SCRIPT = V45_SCRIPTS_DIR / "web_exporter.py"
PLOT_SCRIPT = V45_SCRIPTS_DIR / "plot_style.py"


@pytest.fixture
def plot_mod():
    return load_script_module(PLOT_SCRIPT, "v45_plot_style", extra_sys_path=V45_SCRIPTS_DIR)


@pytest.fixture
def web_mod():
    return load_script_module(WEB_SCRIPT, "v45_web_exporter_cmp", extra_sys_path=V45_SCRIPTS_DIR)


def test_compiler_cli_help_clean():
    res = run_cli(COMPILER_SCRIPT, ["--help"])
    assert res.returncode == 0, res.stderr
    assert "--web" in res.stdout
    assert "--outline-depth" in res.stdout


def test_plot_style_cjk_wrap_overflow_and_guards(plot_mod, tmp_path: Path, capsys):
    # CJK East-Asian-Width aware wrapping: each CJK char ~ width 2
    wrapped = plot_mod._wrap_lines(["数据结构与操作系统核心调度机制深入剖析"], width_chars=12)
    assert len(wrapped) >= 3, f"CJK string should wrap by display width (2 cols/char), got: {wrapped}"

    # Card overflow emits warning to stderr
    fig, ax = plot_mod.init_canvas(figsize=(8, 4), title="测试卡片溢出", subtitle="CJK 宽度换行验证")
    many_lines = [f"第{i}条：这是一段用于测试卡片区域高度溢出的中文说明文本。" for i in range(1, 20)]
    plot_mod.draw_card(ax, 0.5, 0.5, 4.0, 2.0, "溢出卡片标题", many_lines)
    plot_mod.draw_arrow(ax, 4.8, 1.5, 7.5, 2.5, label="弯曲标签", rad=0.25)

    # ZeroDivisionError guards on draw_table_grid (sum(col_widths)==0)
    plot_mod.draw_table_grid(ax, 5.0, 0.5, 4.5, 2.0, ["列A", "列B"], [["1", "2"]], col_widths=[0, 0])

    out_png = tmp_path / "plot_card.png"
    plot_mod.save_fig(fig, str(out_png), max_width_px=1200)
    assert out_png.is_file() and out_png.stat().st_size > 1000

    captured = capsys.readouterr()
    assert captured.err.strip(), "Expected explicit overflow/truncation warning on stderr for overflowing card"

    # Guard cols<=0 in make_check_sheet (must not raise ZeroDivisionError)
    sheet_path = tmp_path / "check_sheet.jpg"
    plot_mod.make_check_sheet([str(out_png)], str(sheet_path), cols=0)
    assert sheet_path.is_file()


def test_v45_end_to_end_compile_pdf_and_web_smoke(boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    res = run_cli(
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
    assert res.returncode == 0, f"v4.5 E2E compile failed!\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    # Locate generated PDF and Web HTML
    pdfs = sorted(ws.glob("TestCourse*.pdf"))
    htmls = sorted(ws.glob("TestCourse*.html"))
    assert pdfs, f"No compiled PDF found in {ws}: {list(ws.iterdir())}"
    assert htmls, f"No compiled Web HTML found in {ws}: {list(ws.iterdir())}"

    pdf_path = pdfs[0]
    html_path = htmls[0]

    # 1) HTML well-formedness, zero duplicate IDs, zero broken internal anchors, reference-only exercise anchored
    html_text = html_path.read_text(encoding="utf-8")
    audit = audit_html(html_text)
    assert not audit.tag_errors, f"Malformed HTML tags: {audit.tag_errors[:10]}"
    assert not audit.duplicate_ids, f"Duplicate DOM IDs found: {audit.duplicate_ids[:10]}"
    assert not audit.unsafe_ids, f"Non-CSS-safe DOM IDs found: {audit.unsafe_ids[:10]}"
    assert not audit.broken_anchors, f"Broken internal #href anchors: {audit.broken_anchors[:10]}"

    # Reference-only exercise MUST be present with a valid DOM ID so KP-1.4 links jump cleanly
    assert "参考题1.2" in html_text
    assert "vector&lt;int&gt;" in html_text
    assert "++obj.val" in html_text

    # 2) PDF structure, multi-level outlines, collapse state (L1 open, L2 collapsed), and X=0 destination
    doc = fitz.open(str(pdf_path))
    try:
        assert doc.page_count >= 2, f"Expected multi-page PDF, got {doc.page_count}"
        toc_detailed = doc.get_toc(simple=False)
        assert len(toc_detailed) >= 4, f"Expected multi-level PDF outline, got: {toc_detailed}"

        levels = {item[0] for item in toc_detailed}
        assert 1 in levels and 2 in levels, f"Expected L1 and L2 outlines, got levels={levels}"

        # Check X=0 destination on outline entries that specify a point ('to')
        for lvl, title, page_no, dest in toc_detailed:
            if isinstance(dest, dict) and "to" in dest and dest["to"] is not None:
                pt = dest["to"]
                x_val = pt.x if hasattr(pt, "x") else pt[0]
                assert abs(float(x_val)) <= 2.0, (
                    f"Bookmark {title!r} has non-zero X offset {x_val} (should be 0, not hardcoded 72)"
                )

        # Check outline collapse state in PDF /Outlines dictionary:
        # L1 items with children should have positive /Count (expanded),
        # L2 items with L3 children should have negative /Count (collapsed).
        if 3 in levels:
            cat_xref = doc.pdf_catalog()
            outlines_ref = doc.xref_get_key(cat_xref, "Outlines")
            assert outlines_ref[0] == "xref", f"Missing /Outlines in catalog: {outlines_ref}"
            root_xref = int(outlines_ref[1].split()[0])
            first_ref = doc.xref_get_key(root_xref, "First")
            assert first_ref[0] == "xref"

            l1_counts = []
            l2_counts = []
            cur = int(first_ref[1].split()[0])
            visited = set()
            while cur and cur not in visited:
                visited.add(cur)
                cnt = doc.xref_get_key(cur, "Count")
                if cnt[0] == "int":
                    l1_counts.append(int(cnt[1]))
                child = doc.xref_get_key(cur, "First")
                if child[0] == "xref":
                    c2 = int(child[1].split()[0])
                    v2 = set()
                    while c2 and c2 not in v2:
                        v2.add(c2)
                        cnt2 = doc.xref_get_key(c2, "Count")
                        if cnt2[0] == "int":
                            l2_counts.append(int(cnt2[1]))
                        nxt2 = doc.xref_get_key(c2, "Next")
                        c2 = int(nxt2[1].split()[0]) if nxt2[0] == "xref" else 0
                nxt = doc.xref_get_key(cur, "Next")
                cur = int(nxt[1].split()[0]) if nxt[0] == "xref" else 0

            if l1_counts:
                assert all(c > 0 for c in l1_counts), f"L1 bookmarks should be open (+Count), got {l1_counts}"
            if l2_counts:
                assert all(c < 0 for c in l2_counts), f"L2 bookmarks with L3 children should be collapsed (-Count), got {l2_counts}"
    finally:
        doc.close()


def test_duplicate_ids_and_headings_disambiguated_in_web_html(web_mod, boundary_v4_ws: dict[str, Any], tmp_path: Path):
    ws = boundary_v4_ws["workspace"]
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))
    # Deliberately introduce two KPs with identical kp_id/kp_title to verify global unique DOM ID allocator
    dup_kp = json.loads(json.dumps(ch01["sections"][0]["knowledge_points"][0]))
    dup_kp["kp_title"] = "重复标题测试"
    ch01["sections"][0]["knowledge_points"].append(dup_kp)

    cfg = json.loads(boundary_v4_ws["config_path"].read_text(encoding="utf-8"))
    out_dir = tmp_path / "web_dup_out"
    out_dir.mkdir()

    export_res = web_mod.export_web_reader(
        chapters=[ch01],
        summaries={"terms": [], "formulas": [], "mechanisms": [], "comparisons": [], "exercises": [], "uncertainties": []},
        cfg=cfg,
        workspace=ws,
        out_prefix="DupTest",
        out_dir=out_dir,
        single_file=True,
        outline_depth=3,
    )
    html_path = export_res["html_path"] if isinstance(export_res, dict) else export_res
    html_text = Path(html_path).read_text(encoding="utf-8")
    audit = audit_html(html_text)
    assert not audit.duplicate_ids, f"Global DOM ID allocator failed to disambiguate duplicate IDs: {audit.duplicate_ids}"
    assert not audit.tag_errors, f"Malformed HTML tags: {audit.tag_errors[:10]}"
