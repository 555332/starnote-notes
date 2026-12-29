"""Unit and CLI integration tests for NotebookLM / Gemini Markdown export (--notebooklm)."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from conftest import SCRIPTS_DIR, run_cli

COMPILER_SCRIPT = SCRIPTS_DIR / "doc_compiler.py"


def _ensure_core_importable() -> None:
    sp = str(SCRIPTS_DIR)
    if sp not in sys.path:
        sys.path.insert(0, sp)


def test_clean_inline_md_preserves_math_and_code_spans():
    _ensure_core_importable()
    from _core.notebooklm_export import clean_inline_md

    raw = (
        "掌握 ++前置自增++ 与 ==期末必考==，保留 `$a==b$ 和 ++i` 以及行内公式 "
        "$E = mc^2 + a_{++}$ 和块公式 $$\\sum_{i=1}^{n} x_i$$，"
        "同时转换 <code>vec</code>、H<sub>2</sub>O、2<sup>3</sup><br/>下一行。"
    )
    cleaned = clean_inline_md(raw)
    assert "**前置自增**" in cleaned
    assert "**【重点】期末必考**" in cleaned
    assert "`$a==b$ 和 ++i`" in cleaned
    assert "$E = mc^2 + a_{++}$" in cleaned
    assert "$$\\sum_{i=1}^{n} x_i$$" in cleaned
    assert "`vec`" in cleaned
    assert "H_2O" in cleaned
    assert "2^3\n下一行。" in cleaned


def test_export_notebooklm_markdown_and_verify(boundary_v4_ws: dict[str, Any], tmp_path: Path):
    _ensure_core_importable()
    from _core.notebooklm_export import export_notebooklm_markdown, verify_notebooklm_output

    cfg = json.loads(boundary_v4_ws["config_path"].read_text(encoding="utf-8"))
    ch01 = json.loads(boundary_v4_ws["ch01_path"].read_text(encoding="utf-8"))
    ch02 = json.loads(boundary_v4_ws["ch02_path"].read_text(encoding="utf-8"))

    out_dir = tmp_path / "notebooklm_out"
    res = export_notebooklm_markdown(
        chapters=[ch01, ch02],
        cfg=cfg,
        out_dir=out_dir,
        include_index=True,
        include_appendix=True,
    )

    assert res["chapters"] == 2
    assert res["kps"] == 5
    assert res["orig_exercises"] == 2
    assert res["mock_exercises"] == 1
    assert verify_notebooklm_output(res["files"]) == []

    names = [p.name for p in res["files"]]
    assert names[0] == "00_全书学习导览.md"
    assert "第01章_基础概念与边界表达式.md" in names
    assert "第02章_跨章综合与调度.md" in names
    assert "99_复习大纲与专题附录.md" in names

    idx_text = (out_dir / "00_全书学习导览.md").read_text(encoding="utf-8")
    assert "测试课程：数据结构与系统原理" in idx_text
    assert "待确认与补充说明" in idx_text
    assert "页脚公式字号模糊" in idx_text

    ch01_text = (out_dir / "第01章_基础概念与边界表达式.md").read_text(encoding="utf-8")
    assert "```\n# include <stdio.h>" in ch01_text
    assert "关键字段与参数" in ch01_text
    assert "原课件图示：图1.1 核心架构示意" in ch01_text
    assert "辅助图解：非原图 · 执行流程梳理" in ch01_text
    assert "教材/习题自查" in ch01_text

    ap_text = (out_dir / "99_复习大纲与专题附录.md").read_text(encoding="utf-8")
    assert "指针与自增边界" in ap_text
    assert "时间片轮转调度策略" in ap_text


def test_verify_notebooklm_output_catches_invalid_files(tmp_path: Path):
    _ensure_core_importable()
    from _core.notebooklm_export import verify_notebooklm_output

    assert verify_notebooklm_output([])
    missing = tmp_path / "missing.md"
    short_no_h1 = tmp_path / "bad.md"
    short_no_h1.write_text("plain text without heading", encoding="utf-8")

    errs = verify_notebooklm_output([missing, short_no_h1])
    assert any("文件不存在" in e for e in errs)
    assert any("文件内容过短" in e for e in errs)
    assert any("缺少一级标题" in e for e in errs)


def test_doc_compiler_cli_notebooklm_only_chapter(boundary_v4_ws: dict[str, Any]):
    ws: Path = boundary_v4_ws["workspace"]
    proc = run_cli(
        COMPILER_SCRIPT,
        [
            "--workspace",
            str(ws),
            "--data-dir",
            str(boundary_v4_ws["chapters_dir"]),
            "--meta-dir",
            str(boundary_v4_ws["meta_dir"]),
            "--only-chapter",
            "1",
            "--notebooklm",
            "--verify",
        ],
        cwd=ws,
        extra_pythonpath=SCRIPTS_DIR,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "[NOTEBOOKLM]" in proc.stdout
    assert "[VERIFY PASS]" in proc.stdout
    assert "NotebookLM=1 份" in proc.stdout

    nb_dir = ws / "_meta" / "preview_ch01_notebooklm"
    md_files = list(nb_dir.glob("*.md"))
    assert len(md_files) == 1
    assert md_files[0].read_text(encoding="utf-8").startswith("# 第 1 章")
