#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generic NotebookLM / Gemini Notebook per-chapter Markdown exporter for course ppt v6.5."""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

_MATH_TOKEN_RE = re.compile(r"(\$\$[\s\S]*?\$\$|\$[^$\n]+?\$)")
_CODE_SPAN_RE = re.compile(r"(`[^`\n]+?`)")


def _safe_stem(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', "_", str(name or "").strip())
    return re.sub(r"\s+", " ", cleaned).strip(" ._") or "chapter"


def _clean_chapter_title(title: str) -> str:
    return re.sub(r"^第\s*[0-9一二三四五六七八九十百]+\s*章[\s:：\-—]*", "", str(title or "").strip()).strip() or str(title or "").strip()


def clean_inline_md(text: Any) -> str:
    """Convert StarNote inline markup (++ul++, ==red==, whitelist HTML) into clean Markdown while preserving LaTeX and code spans."""
    if text is None:
        return ""
    s = str(text)
    if not s.strip():
        return ""
    parts = _MATH_TOKEN_RE.split(s)
    out: List[str] = []
    for i, part in enumerate(parts):
        if i % 2 == 1:
            out.append(part)
            continue
        subparts = _CODE_SPAN_RE.split(part)
        sub_out: List[str] = []
        for j, sp in enumerate(subparts):
            if j % 2 == 1:
                sub_out.append(sp)
                continue
            t = sp
            t = re.sub(r"\+\+([^\+\n]+?)\+\+", r"**\1**", t)
            t = re.sub(r"==([^=\n]+?)==", r"**【重点】\1**", t)
            t = re.sub(r"</?(?:strong|b)>", "**", t, flags=re.I)
            t = re.sub(r"<span[^>]*>(.*?)</span>", r"**\1**", t, flags=re.I | re.S)
            t = re.sub(r"<code>(.*?)</code>", r"`\1`", t, flags=re.I | re.S)
            t = re.sub(r"<br\s*/?>", "\n", t, flags=re.I)
            t = re.sub(r"<sub>(.*?)</sub>", r"_\1", t, flags=re.I | re.S)
            t = re.sub(r"<sup>(.*?)</sup>", r"^\1", t, flags=re.I | re.S)
            sub_out.append(t)
        out.append("".join(sub_out))
    return "".join(out).strip()


def _render_code_item(item: Any, out: List[str]) -> None:
    if not item:
        return
    if isinstance(item, str):
        out.append(f"```\n{item.strip()}\n```\n")
        return
    if isinstance(item, dict):
        title = str(item.get("title") or "").strip()
        code = str(item.get("code") or "").strip()
        notes = item.get("notes")
        lang = str(item.get("lang") or item.get("language") or "").strip()
        if not lang and code:
            if any(k in code for k in ("def ", "import ", "np.", "plt.", "sklearn", "print(")):
                lang = "python"
            elif any(k in code for k in ("#include", "std::", "printf(")):
                lang = "cpp"
            elif any(k in code for k in ("public class", "System.out")):
                lang = "java"
        if title:
            out.append(f"**代码实战：{clean_inline_md(title)}**\n")
        if code:
            out.append(f"```{lang}\n{code}\n```\n")
        if notes:
            if isinstance(notes, list):
                for n in notes:
                    if str(n).strip():
                        out.append(f"- 代码解析：{clean_inline_md(n)}")
                out.append("")
            else:
                out.append(f"> 代码解析：{clean_inline_md(notes)}\n")


def _render_table(tbl: Dict[str, Any], out: List[str]) -> None:
    title = str(tbl.get("title") or "").strip()
    headers = tbl.get("headers") or []
    rows = tbl.get("rows") or []
    if title:
        out.append(f"**表格：{clean_inline_md(title)}**\n")
    if headers:
        h = [clean_inline_md(c).replace("|", "\\|").replace("\n", " ") for c in headers]
        out.append("| " + " | ".join(h) + " |")
        out.append("| " + " | ".join(["---"] * len(h)) + " |")
    for r in rows:
        cells = [clean_inline_md(c).replace("|", "\\|").replace("\n", " ") for c in r]
        if headers and len(cells) < len(headers):
            cells += [""] * (len(headers) - len(cells))
        out.append("| " + " | ".join(cells) + " |")
    out.append("")


def _render_exercise_ref(ref: Any, out: List[str]) -> None:
    if isinstance(ref, str):
        out.append(f"- **教材/习题自查**：{clean_inline_md(ref)}")
    elif isinstance(ref, dict):
        title = clean_inline_md(ref.get("title") or ref.get("number") or "教材习题")
        src = clean_inline_md(ref.get("source") or ref.get("ppt_source") or "")
        sn = clean_inline_md(ref.get("syllabus_note") or "")
        note = clean_inline_md(ref.get("note") or "")
        extra = "｜".join(x for x in (src, sn, note) if x)
        out.append(f"- **教材/习题自查**：{title}" + (f"（{extra}）" if extra else ""))


def _render_exercise(ex: Dict[str, Any], out: List[str]) -> None:
    if ex.get("ref_only"):
        _render_exercise_ref(ex, out)
        out.append("")
        return
    etype = str(ex.get("type") or "练习题").strip()
    num = str(ex.get("number") or ex.get("id") or "").strip()
    src = str(ex.get("ppt_source") or "").strip()
    syl = "★ 大纲点名" if ex.get("syllabus_named") else ""
    rel = ex.get("related_kp")
    rel_str = ""
    if rel:
        rel_str = "关联考点：" + (", ".join(str(x) for x in rel) if isinstance(rel, list) else str(rel))
    meta = "｜".join(x for x in (syl, src, rel_str) if x)
    header = f"#### {etype} {num}".strip()
    if meta:
        header += f"（{meta}）"
    out.append(header + "\n")

    stem = clean_inline_md(ex.get("stem") or "")
    if stem:
        out.append(f"**题干**：{stem}\n")
    opts = ex.get("options") or []
    if opts:
        for o in opts:
            out.append(f"- {clean_inline_md(o)}")
        out.append("")
    ans = clean_inline_md(ex.get("answer") or "")
    if ans:
        out.append(f"**参考答案**：{ans}\n")
    for k, lbl in (
        ("ppt_explanation", "原课件解析"),
        ("explanation", "详细解析"),
        ("supplement_explanation", "补充解析"),
        ("teacher_hint", "课堂提示"),
    ):
        val = ex.get(k)
        if val:
            txt = "\n".join(clean_inline_md(x) for x in val) if isinstance(val, list) else clean_inline_md(val)
            if txt:
                out.append(f"**{lbl}**：{txt}\n")


def _render_kp(kp: Dict[str, Any], out: List[str]) -> None:
    kp_id = str(kp.get("kp_id") or "").strip()
    kp_title = str(kp.get("kp_title") or "").strip()
    src = str(kp.get("ppt_source") or "").strip()
    lv = str(kp.get("exam_level") or "").strip().lower()
    lv_tag = " [核心考点]" if lv == "core" else (" [考查考点]" if lv == "exam" else "")
    src_part = f"（来源：{src}）" if src else ""
    out.append(f"### {kp_id} {kp_title}{lv_tag}{src_part}\n")

    anchored_code: Dict[str, List[Any]] = defaultdict(list)
    unanchored_code: List[Any] = []
    raw_code = kp.get("code")
    if raw_code:
        items = raw_code if isinstance(raw_code, list) else [raw_code]
        for c in items:
            if isinstance(c, dict) and c.get("after"):
                anchored_code[str(c["after"])].append(c)
            else:
                unanchored_code.append(c)

    defn = kp.get("definition")
    if defn:
        for p in (defn if isinstance(defn, list) else [defn]):
            if str(p).strip():
                out.append(clean_inline_md(p) + "\n")
        for c in anchored_code.pop("definition", []):
            _render_code_item(c, out)

    mech = kp.get("mechanism")
    if mech:
        mtitle = str(kp.get("mechanism_title") or "核心原理与解析").strip()
        out.append(f"**{mtitle}**\n")
        if isinstance(mech, str):
            out.append(clean_inline_md(mech) + "\n")
        elif isinstance(mech, list):
            for idx, m in enumerate(mech):
                if isinstance(m, dict):
                    t = clean_inline_md(m.get("title") or "")
                    txt = clean_inline_md(m.get("text") or m.get("desc") or "")
                    out.append(f"- **{t}**：{txt}\n" if t else f"- {txt}\n")
                    if m.get("code"):
                        _render_code_item(m["code"], out)
                else:
                    out.append(f"- {clean_inline_md(m)}\n")
                for c in anchored_code.pop(f"mechanism:{idx}", []):
                    _render_code_item(c, out)
        for c in anchored_code.pop("mechanism", []):
            _render_code_item(c, out)

    steps = kp.get("steps")
    if steps:
        stitle = str(kp.get("steps_title") or "执行步骤").strip()
        out.append(f"**{stitle}**\n")
        for idx, st in enumerate(steps, 1):
            if isinstance(st, dict):
                t = clean_inline_md(st.get("title") or "")
                d = clean_inline_md(st.get("desc") or st.get("text") or "")
                out.append(f"{idx}. **{t}**：{d}\n" if t else f"{idx}. {d}\n")
                if st.get("code"):
                    _render_code_item(st["code"], out)
            else:
                out.append(f"{idx}. {clean_inline_md(st)}\n")
            for c in anchored_code.pop(f"steps:{idx - 1}", []):
                _render_code_item(c, out)
        for c in anchored_code.pop("steps", []):
            _render_code_item(c, out)

    for blk in kp.get("blocks") or []:
        if not isinstance(blk, dict):
            continue
        btype = blk.get("type")
        if btype == "heading":
            out.append(f"#### {clean_inline_md(blk.get('text') or '')}\n")
        elif btype == "text":
            out.append(clean_inline_md(blk.get("text") or "") + "\n")
        elif btype == "code":
            _render_code_item(blk, out)
        elif btype == "table":
            _render_table(blk, out)
        elif btype == "formula":
            f = str(blk.get("formula") or blk.get("text") or "").strip()
            if f:
                out.append((f if f.startswith("$") else f"$$\n{f}\n$$") + "\n")
        elif btype == "callout":
            out.append(f"> **{clean_inline_md(blk.get('heading') or '要点点拨')}**：{clean_inline_md(blk.get('content') or blk.get('text') or '')}\n")
        elif btype == "pitfall":
            out.append(f"> **易错避坑**：{clean_inline_md(blk.get('text') or '')}\n")

    formulas = kp.get("formulas") or []
    if formulas:
        out.append("**核心公式**\n")
        for f in formulas:
            out.append(clean_inline_md(f) + "\n")
        for c in anchored_code.pop("formulas", []):
            _render_code_item(c, out)

    fields = kp.get("fields") or []
    if fields:
        _render_table(
            {
                "title": "关键字段与参数",
                "headers": ["名称", "规格 / 类型", "含义与作用"],
                "rows": [[f.get("name", ""), f.get("size_or_type", ""), f.get("meaning", "")] for f in fields if isinstance(f, dict)],
            },
            out,
        )

    for idx, tbl in enumerate(kp.get("tables") or []):
        if isinstance(tbl, dict):
            _render_table(tbl, out)
        for c in anchored_code.pop(f"tables:{idx}", []):
            _render_code_item(c, out)
    for c in anchored_code.pop("tables", []):
        _render_code_item(c, out)

    for c in unanchored_code:
        _render_code_item(c, out)
    for rem in anchored_code.values():
        for c in rem:
            _render_code_item(c, out)

    examples = kp.get("examples") or []
    if examples:
        out.append("**直观案例与演示**\n")
        for ex_s in examples:
            out.append(f"- {clean_inline_md(ex_s)}\n")

    for img in kp.get("original_images") or []:
        if isinstance(img, dict):
            cap = clean_inline_md(img.get("caption") or "")
            isrc = str(img.get("source") or src).strip()
            if cap:
                out.append(f"> [原课件图示：{cap}" + (f"（{isrc}）" if isrc else "") + "，配图见总合集 PDF]\n")
    for fig in kp.get("aux_figures") or []:
        if isinstance(fig, dict):
            cap = clean_inline_md(fig.get("caption") or "")
            if cap:
                out.append(f"> [辅助图解：{cap}，矢量图见总合集 PDF]\n")

    pitfalls = kp.get("pitfalls") or []
    if pitfalls:
        out.append("**易错避坑**\n")
        for p in pitfalls:
            out.append(f"- {clean_inline_md(p)}")
        out.append("")

    for co in kp.get("callouts") or []:
        if not isinstance(co, dict):
            continue
        heading = clean_inline_md(co.get("heading") or "要点点拨")
        content = co.get("content")
        body = "\n> ".join(clean_inline_md(x) for x in content) if isinstance(content, list) else clean_inline_md(content or "")
        if body:
            out.append(f"> **{heading}**：{body}\n")

    tn = kp.get("teacher_notes")
    if tn:
        body = "；".join(clean_inline_md(x) for x in tn if str(x).strip()) if isinstance(tn, list) else clean_inline_md(tn)
        if body:
            out.append(f"> **讲师备注 / 课堂提示**：{body}\n")

    for ex in kp.get("exercises") or []:
        if isinstance(ex, dict):
            _render_exercise(ex, out)
    ex_refs = kp.get("exercise_refs") or []
    if ex_refs:
        for r in ex_refs:
            _render_exercise_ref(r, out)
        out.append("")


def _count_exercises(ex_list: Sequence[Dict[str, Any]]) -> tuple[int, int]:
    orig = mock = 0
    for e in ex_list:
        if not isinstance(e, dict) or e.get("ref_only"):
            continue
        t = str(e.get("type") or "")
        o = str(e.get("origin") or "")
        if "原题" in t or o in ("ppt_original", "bank_original", "teacher_qa"):
            orig += 1
        else:
            mock += 1
    return orig, mock


def export_notebooklm_markdown(
    chapters: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
    out_dir: Path,
    include_index: bool = True,
    include_appendix: bool = True,
) -> Dict[str, Any]:
    """Export merged chapters into NotebookLM / Gemini Notebook friendly Markdown files."""
    out_dir.mkdir(parents=True, exist_ok=True)
    course_name = str(cfg.get("course_name") or "课程学习笔记").strip()
    subtitle = str(cfg.get("subtitle") or "").strip()
    written: List[Path] = []
    index_rows: List[str] = []
    total_kps = total_orig = total_mock = 0
    all_uncertainties: List[str] = []

    for ch in chapters:
        ch_num = int(ch["chapter_num"])
        ch_title = _clean_chapter_title(ch.get("chapter_title") or f"第{ch_num}章")
        ppt_range = str(ch.get("ppt_range") or "").strip()
        out: List[str] = [
            f"# 第 {ch_num} 章 {ch_title}\n",
            "## 章节元信息（NotebookLM / Gemini 检索索引头）\n",
            f"- **课程**：{course_name}",
            f"- **课件范围**：{ppt_range or '见各知识点页码标注'}",
            "- **题源区分约定**：`【原题·PPT】`/`【原题·作业】`/`【原题·题库】` 为课程真实原题；`【模拟题·加强理解】`/`【模拟题·章末巩固】` 为配套巩固练习题。\n",
        ]

        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and any(sc.get(k) for k in ("core", "exam", "named")):
            out.append(f"### {clean_inline_md(sc.get('title') or '本章考纲重点')}\n")
            for k, lbl in (("core", "核心掌握"), ("exam", "一般考查"), ("named", "大纲点名原题")):
                vals = sc.get(k) or []
                if vals:
                    out.append(f"- **{lbl}**：{'；'.join(clean_inline_md(v) for v in vals)}")
            out.append("")

        out.append("---\n")

        ch_kps = ch_orig = ch_mock = 0
        for sec in ch.get("sections") or []:
            sec_id = str(sec.get("sec_id") or "").strip()
            sec_title = str(sec.get("sec_title") or "").strip()
            out.append(f"## {sec_id} {sec_title}\n")
            if sec.get("summary"):
                out.append(clean_inline_md(sec["summary"]) + "\n")
            for kp in sec.get("knowledge_points") or []:
                ch_kps += 1
                o, m = _count_exercises(kp.get("exercises") or [])
                ch_orig += o
                ch_mock += m
                _render_kp(kp, out)
            sec_ex = sec.get("exercises") or []
            if sec_ex:
                o, m = _count_exercises(sec_ex)
                ch_orig += o
                ch_mock += m
                out.append(f"### 本节随堂巩固练习（{sec_id}）\n")
                for ex in sec_ex:
                    if isinstance(ex, dict):
                        _render_exercise(ex, out)
            sec_refs = sec.get("exercise_refs") or []
            if sec_refs:
                for r in sec_refs:
                    _render_exercise_ref(r, out)
                out.append("")

        ch_refs = ch.get("exercise_refs") or []
        if ch_refs:
            out.append("## 本章教材习题自查清单\n")
            for r in ch_refs:
                _render_exercise_ref(r, out)
            out.append("")

        mock_all = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        if mock_all:
            o, m = _count_exercises(mock_all)
            ch_orig += o
            ch_mock += m
            ex_title = str(ch.get("exercises_title") or "本章原题与综合巩固题库").strip()
            out.append(f"## {ex_title}\n")
            for ex in mock_all:
                if isinstance(ex, dict):
                    _render_exercise(ex, out)

        for u in ch.get("uncertainties") or []:
            if isinstance(u, dict) and u.get("issue"):
                loc = str(u.get("location") or f"第{ch_num}章").strip()
                all_uncertainties.append(f"- **第 {ch_num} 章（{loc}）**：{clean_inline_md(u['issue'])}")
            elif isinstance(u, str) and u.strip():
                all_uncertainties.append(f"- **第 {ch_num} 章**：{clean_inline_md(u)}")

        fname = f"第{ch_num:02d}章_{_safe_stem(ch_title)}.md"
        fpath = out_dir / fname
        fpath.write_text("\n".join(out), encoding="utf-8")
        written.append(fpath)
        total_kps += ch_kps
        total_orig += ch_orig
        total_mock += ch_mock
        index_rows.append(
            f"| 第 {ch_num} 章 {ch_title} | `{fname}` | {ppt_range or '-'} | {ch_kps} | {ch_orig + ch_mock}（{ch_orig} 原题 / {ch_mock} 模拟） |"
        )

    appendix = cfg.get("appendix") or {}
    if include_appendix and isinstance(appendix, dict) and any(
        appendix.get(k) for k in ("syllabus_outline", "comparisons", "commands", "terms")
    ):
        a_out: List[str] = [f"# {clean_inline_md(appendix.get('title') or '复习大纲与专题附录')}\n"]
        if appendix.get("intro"):
            a_out.append(clean_inline_md(appendix["intro"]) + "\n")
        for grp in appendix.get("syllabus_outline") or []:
            a_out.append(f"## {clean_inline_md(grp.get('chapter') or '')}\n")
            for it in grp.get("items") or []:
                num = str(it.get("num") or "").strip()
                txt = clean_inline_md(it.get("text") or "")
                tgs = ", ".join(str(t.get("label") or t.get("ref") or "") for t in (it.get("targets") or []))
                a_out.append(f"- {num}. {txt}" + (f"（定位：{tgs}）" if tgs else ""))
            a_out.append("")
        if appendix.get("comparisons"):
            a_out.append("## 横向对比专题\n")
            for tbl in appendix["comparisons"]:
                if isinstance(tbl, dict):
                    _render_table(tbl, a_out)
        if appendix.get("commands"):
            a_out.append("## 核心命令与用法汇总\n")
            cmds = appendix["commands"]
            if isinstance(cmds, dict):
                _render_table(cmds, a_out)
            elif isinstance(cmds, list):
                _render_table(
                    {
                        "headers": ["分类", "命令 / 接口", "用途说明"],
                        "rows": [[c.get("category", ""), c.get("command", ""), c.get("usage", "")] for c in cmds if isinstance(c, dict)],
                    },
                    a_out,
                )
        if appendix.get("terms"):
            a_out.append("## 核心术语速查表\n")
            _render_table(
                {
                    "headers": ["术语", "全称", "释义"],
                    "rows": [[t.get("term", ""), t.get("full_name", ""), t.get("meaning", "")] for t in appendix["terms"] if isinstance(t, dict)],
                },
                a_out,
            )
        ap_path = out_dir / "99_复习大纲与专题附录.md"
        ap_path.write_text("\n".join(a_out), encoding="utf-8")
        written.append(ap_path)

    if include_index:
        idx_lines = [
            f"# 《{course_name}》学习知识库总览（NotebookLM / Gemini 专用）\n",
            (f"> {subtitle}\n" if subtitle else ""),
            "> **导入说明**：将本文件夹内全部 `.md` 文件一次性导入 NotebookLM（或在 Gemini 中挂载该笔记本）。全部文件保留原生 `$LaTeX$` 数学公式、标准代码块与显式原题/模拟题标签，无需重复导入分章 PDF。\n",
            "## 章节清单与内容统计\n",
            "| 章节 | 源文件 | 课件范围 | 知识点数 | 习题数（原题 / 模拟题） |",
            "| :--- | :--- | :--- | :---: | :---: |",
            *index_rows,
            "",
            f"**合计**：共 **{len(chapters)}** 章、**{total_kps}** 个知识点、**{total_orig + total_mock}** 道习题（真实原题 **{total_orig}** 道，配套模拟题 **{total_mock}** 道）。\n",
        ]
        if all_uncertainties:
            idx_lines.append("## 待确认与补充说明\n")
            idx_lines.extend(all_uncertainties)
            idx_lines.append("")
        idx_path = out_dir / "00_全书学习导览.md"
        idx_path.write_text("\n".join(x for x in idx_lines if x is not None), encoding="utf-8")
        written.insert(0, idx_path)

    return {
        "out_dir": out_dir,
        "files": written,
        "chapters": len(chapters),
        "kps": total_kps,
        "orig_exercises": total_orig,
        "mock_exercises": total_mock,
    }


def verify_notebooklm_output(md_paths: Sequence[Path]) -> List[str]:
    """Verify exported NotebookLM Markdown files exist, are non-empty, and start with a clean Markdown heading."""
    errs: List[str] = []
    if not md_paths:
        return ["NotebookLM 导出结果为空（未生成任何 .md 文件）"]
    for p in md_paths:
        if not p.is_file():
            errs.append(f"{p.name}: 文件不存在")
            continue
        txt = p.read_text(encoding="utf-8", errors="replace")
        if len(txt.strip()) < 40:
            errs.append(f"{p.name}: 文件内容过短（{len(txt.strip())} chars）")
        if not txt.lstrip().startswith("# "):
            errs.append(f"{p.name}: 缺少一级标题 '# '")
    return errs
