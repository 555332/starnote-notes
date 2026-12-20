"""Comprehensive regression tests for v4.5 schema_validator.py and _core/rich_text.py."""

from __future__ import annotations

import copy
import json
from collections import Counter
from pathlib import Path
from typing import Any

import pytest

from conftest import V45_SCRIPTS_DIR, load_script_module, run_cli

VALIDATOR_SCRIPT = V45_SCRIPTS_DIR / "schema_validator.py"
WEB_SCRIPT = V45_SCRIPTS_DIR / "web_exporter.py"


@pytest.fixture
def val_mod():
    return load_script_module(VALIDATOR_SCRIPT, "v45_schema_validator", extra_sys_path=V45_SCRIPTS_DIR)


@pytest.fixture
def web_mod():
    return load_script_module(WEB_SCRIPT, "v45_web_exporter", extra_sys_path=V45_SCRIPTS_DIR)


def test_validator_cli_help_clean():
    res = run_cli(VALIDATOR_SCRIPT, ["--help"])
    assert res.returncode == 0, res.stderr
    assert "--all" in res.stdout


def test_richtext_operator_and_html_angle_bracket_protection(val_mod, web_mod):
    # C/C++/Python operators must NEVER be parsed as emphasis or stripped
    exprs = [
        "++obj.val",
        "ptr->cnt++",
        "++i++",
        "a==b",
        "2**3",
        "x < 10 且 y > 5",
        "vector<int>",
    ]
    sample = "测试：" + " ， ".join(exprs)

    bold_c, ul_c, red_c = Counter(), Counter(), Counter()
    val_mod.collect_emphasis_stats(sample, bold_c, ul_c, red_c)
    assert sum(ul_c.values()) == 0, f"Operators falsely counted as underline: {ul_c}"
    assert sum(red_c.values()) == 0, f"Operators falsely counted as red: {red_c}"
    assert sum(bold_c.values()) == 0, f"Operators falsely counted as bold: {bold_c}"

    stripped = web_mod.strip_rich_markup(sample)
    for e in exprs:
        assert e in stripped, f"strip_rich_markup mangled {e!r}: got {stripped!r}"

    rendered = web_mod.render_rich_inline(sample)
    assert "++obj.val" in rendered
    assert "ptr-&gt;cnt++" in rendered or "ptr->cnt++" in rendered
    assert "a==b" in rendered
    assert "2**3" in rendered
    assert "vector&lt;int&gt;" in rendered
    assert "x &lt; 10 且 y &gt; 5" in rendered
    assert "<u" not in rendered and "<strong" not in rendered and "hl-red" not in rendered


def test_nested_emphasis_no_double_counting_and_valid_html(val_mod, web_mod):
    text = "这里突出 **++核心++** 概念。"
    bold_c, ul_c, red_c = Counter(), Counter(), Counter()
    val_mod.collect_emphasis_stats(text, bold_c, ul_c, red_c)
    # Should not inflate/double-count '核心' with leftover markers like '++核心++'
    assert sum(bold_c.values()) + sum(ul_c.values()) <= 2
    assert all("++" not in k and "**" not in k for k in bold_c), f"Leaked markup in bold keys: {bold_c}"
    assert all("++" not in k and "**" not in k for k in ul_c), f"Leaked markup in ul keys: {ul_c}"

    html = web_mod.render_rich_inline(text)
    assert "核心" in html
    assert "++" not in html and "**" not in html
    # Must not interleave tags (e.g. <strong><u>核心</strong></u>)
    assert "</strong></u>" not in html and "</u></strong>" not in html


def test_boundary_workspace_passes_all_validation(boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    res = run_cli(
        VALIDATOR_SCRIPT,
        [
            "--workspace", str(ws),
            "--meta-dir", str(boundary_v4_ws["meta_dir"]),
            "--data-dir", str(boundary_v4_ws["chapters_dir"]),
            "--config", str(boundary_v4_ws["config_path"]),
            "--all",
        ],
    )
    assert res.returncode == 0, f"Boundary valid workspace failed validation!\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
    state_file = boundary_v4_ws["meta_dir"] / "build_state.json"
    assert state_file.is_file(), "Atomic build_state.json must be written when --no-state is omitted"
    state = json.loads(state_file.read_text(encoding="utf-8"))
    assert isinstance(state, dict)


def test_forbidden_patterns_precision_and_code_lazy_detection(val_mod, boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))

    # 1) Valid ch01 contains '# include <stdio.h>', '战略。', '方略。', '缩略。', and '见PPT' in uncertainties
    #    None of these should produce errors!
    errs = val_mod.validate_shard(ch01, "ch01.json", ws)[0]
    assert not errs, f"False-positive errors on valid boundary ch01: {errs}"

    # 2) Lazy '// 略。' or '// 见PPT' inside code MUST be caught!
    bad_code_ch = copy.deepcopy(ch01)
    bad_code_ch["sections"][0]["knowledge_points"][0]["code"] = "int f() {\n    // 略。\n    return 0;\n}"
    errs2 = val_mod.validate_shard(bad_code_ch, "ch01_bad_code.json", ws)[0]
    assert errs2, "Expected '// 略。' inside code block to be rejected!"

    bad_code_ch2 = copy.deepcopy(ch01)
    bad_code_ch2["sections"][0]["knowledge_points"][0]["code"] = "int f() {\n    // 见PPT\n    return 0;\n}"
    errs3 = val_mod.validate_shard(bad_code_ch2, "ch01_bad_code2.json", ws)[0]
    assert errs3, "Expected '// 见PPT' inside code block to be rejected!"


def test_has_body_accepts_fields_examples_pitfalls_and_rejects_empty(val_mod, boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))
    # ch01 already has KP-1.2 (fields-only), KP-1.3 (examples-only), KP-1.4 (pitfalls-only)
    errs = val_mod.validate_shard(ch01, "ch01.json", ws)[0]
    assert not errs, f"fields/examples/pitfalls-only KPs should pass has_body: {errs}"

    # Empty KP with no body fields MUST fail
    bad_ch = copy.deepcopy(ch01)
    bad_ch["sections"][0]["knowledge_points"].append(
        {"kp_id": "1.1.99", "kp_title": "空壳知识点", "ppt_source": "L1-1 P1", "exam_level": "", "source_slides": [1]}
    )
    errs2 = val_mod.validate_shard(bad_ch, "ch01_empty_kp.json", ws)[0]
    assert errs2, "KP with zero body fields must fail validation"


def test_top_level_dict_and_bool_total_slides_guards(val_mod, tmp_path: Path):
    # Top-level non-dict (e.g. list) must produce validation error, not crash
    errs_list = val_mod.validate_shard([], "bad_list.json", tmp_path)[0]
    assert errs_list, "Top-level JSON list must be rejected cleanly"

    # bool total_slides (True is an instance of int in Python!) must be rejected
    bad_bool = {
        "chapter_num": 1,
        "chapter_title": "Test",
        "ppt_range": "01.pdf",
        "total_slides": True,
        "terms": [],
        "formulas": [],
        "comparisons": [],
        "uncertainties": [],
        "sections": [],
    }
    errs_bool = val_mod.validate_shard(bad_bool, "bad_bool.json", tmp_path)[0]
    assert errs_bool, "Boolean total_slides=True must be rejected!"


def test_path_traversal_and_absolute_image_path_rejected(val_mod, boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))

    # Path traversal '..'
    bad_trav = copy.deepcopy(ch01)
    bad_trav["sections"][0]["knowledge_points"][0]["original_images"][0]["file"] = "../outside.png"
    errs_t = val_mod.validate_shard(bad_trav, "ch01_trav.json", ws)[0]
    assert errs_t, "Relative '..' path traversal in image path must be rejected"

    # Absolute path
    bad_abs = copy.deepcopy(ch01)
    abs_path = str((ws / boundary_v4_ws["orig_img"]).resolve())
    bad_abs["sections"][0]["knowledge_points"][0]["original_images"][0]["file"] = abs_path
    errs_a = val_mod.validate_shard(bad_abs, "ch01_abs.json", ws)[0]
    assert errs_a, "Absolute image path must be rejected"


def test_course_config_syllabus_target_and_cross_chapter_related_kp(boundary_v4_ws: dict[str, Any]):
    ws = boundary_v4_ws["workspace"]

    # 1) Invalid syllabus target ref in course_config.json MUST fail --all validation
    bad_cfg = json.loads(boundary_v4_ws["config_path"].read_text(encoding="utf-8"))
    bad_cfg["appendix"]["syllabus_outline"][0]["items"].append(
        {"num": "99", "text": "不存在的考点", "targets": [{"ref": "99.9.9", "label": "99.9.9"}]}
    )
    bad_cfg_path = boundary_v4_ws["meta_dir"] / "bad_course_config.json"
    bad_cfg_path.write_text(json.dumps(bad_cfg, ensure_ascii=False), encoding="utf-8")

    res_bad_cfg = run_cli(
        VALIDATOR_SCRIPT,
        [
            "--workspace", str(ws),
            "--meta-dir", str(boundary_v4_ws["meta_dir"]),
            "--data-dir", str(boundary_v4_ws["chapters_dir"]),
            "--config", str(bad_cfg_path),
            "--all",
            "--no-state",
        ],
    )
    assert res_bad_cfg.returncode != 0, (
        f"Invalid syllabus_outline target ref must fail validation!\nSTDOUT:\n{res_bad_cfg.stdout}"
    )

    # 2) Valid cross-chapter related_kp ('1.1.1' in ch02 -> ch01) resolves globally without warning;
    #    unknown related_kp ('99.9.9') MUST be flagged in --all validation!
    res_good_kp = run_cli(
        VALIDATOR_SCRIPT,
        [
            "--workspace", str(ws),
            "--meta-dir", str(boundary_v4_ws["meta_dir"]),
            "--data-dir", str(boundary_v4_ws["chapters_dir"]),
            "--config", str(boundary_v4_ws["config_path"]),
            "--all",
            "--no-state",
        ],
    )
    assert res_good_kp.returncode == 0
    assert "未匹配到任何章节的 kp_id" not in res_good_kp.stdout

    ch02_path = boundary_v4_ws["ch02_path"]
    orig_ch02 = ch02_path.read_text(encoding="utf-8")
    try:
        ch02_bad = json.loads(orig_ch02)
        ch02_bad["mock_exercises"][0]["related_kp"].append("99.9.9")
        ch02_path.write_text(json.dumps(ch02_bad, ensure_ascii=False), encoding="utf-8")
        res_bad_kp = run_cli(
            VALIDATOR_SCRIPT,
            [
                "--workspace", str(ws),
                "--meta-dir", str(boundary_v4_ws["meta_dir"]),
                "--data-dir", str(boundary_v4_ws["chapters_dir"]),
                "--config", str(boundary_v4_ws["config_path"]),
                "--all",
                "--no-state",
            ],
        )
        assert (res_bad_kp.returncode != 0) or ("99.9.9" in res_bad_kp.stdout and "未匹配到任何章节的 kp_id" in res_bad_kp.stdout), (
            f"Unknown cross-chapter related_kp '99.9.9' must be flagged!\nSTDOUT:\n{res_bad_kp.stdout}"
        )
    finally:
        ch02_path.write_text(orig_ch02, encoding="utf-8")


def test_atomic_build_state_write(val_mod, tmp_path: Path):
    meta_dir = tmp_path / "_meta"
    meta_dir.mkdir()
    val_mod.update_build_state(meta_dir, {"1": {"ok": True, "errors": 0, "warnings": 0}})
    state_path = meta_dir / "build_state.json"
    assert state_path.is_file()
    data = json.loads(state_path.read_text(encoding="utf-8"))
    assert "1" in json.dumps(data)
    # No leftover temporary files
    leftovers = [p for p in meta_dir.iterdir() if p.name != "build_state.json"]
    assert not leftovers, f"Atomic write left temp files behind: {leftovers}"
