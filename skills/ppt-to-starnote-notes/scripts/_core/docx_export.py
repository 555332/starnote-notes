#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pure-Python OOXML (.docx) notes & uncertainties exporter + integrity verifier
for ppt-to-starnote-notes v4.5.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape
import zipfile

from PIL import Image

from .rich_text import _clean_chapter_title, format_chapter_heading, strip_rich_markup
from .schema_spec import FORBIDDEN_PATTERNS, MARKDOWN_FORBIDDEN_PATTERNS, compact_orig_caption, is_dir_or_cover_slide
from .state_io import safe_workspace_relpath


def _format_exam_suffix(exam_level: Any, named_exercises: Any) -> str:
    lvl = str(exam_level or "").strip().lower()
    parts: List[str] = []
    if lvl == "core":
        parts.append("[★ 大纲核心重点]")
    elif lvl == "exam":
        parts.append("[大纲考点]")
    for ex in (named_exercises or []):
        s = str(ex).strip()
        if s:
            parts.append(f"[{s}]")
    return (" " + " ".join(parts)) if parts else ""


def _docx_styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:cs="Microsoft YaHei"/>
        <w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="1F2937"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="80" w:line="280" w:lineRule="auto"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="160"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="48"/><w:szCs w:val="48"/><w:color w:val="14532D"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="220" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="14532D"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:color w:val="1E293B"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="4338CA"/></w:rPr>
  </w:style>
</w:styles>"""


def _docx_footer_xml(title: str) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">{xml_escape(title)}  |  第 </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t> 页</w:t></w:r>
  </w:p>
</w:ftr>"""


def write_docx_notes(
    out_path: Path,
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    workspace: Path,
    title: str,
    subtitle: str,
    include_audit_tables: bool = False,
    appendix: Optional[Dict[str, Any]] = None,
) -> Path:
    media_files: List[Tuple[str, Path]] = []
    media_map: Dict[str, Tuple[str, int, int]] = {}
    rid_counter = 3  # rId1 styles, rId2 footer
    docpr_counter = 1

    def register_image(rel_path: str) -> Optional[Tuple[str, int, int]]:
        nonlocal rid_counter
        norm = str(rel_path).replace("\\", "/")
        if norm in media_map:
            return media_map[norm]
        fp, err = safe_workspace_relpath(workspace, norm)
        if err or fp is None or not fp.exists():
            return None
        with Image.open(fp) as im:
            w_px, h_px = im.size
        ext = fp.suffix.lower().lstrip(".") or "png"
        if ext not in ("png", "jpg", "jpeg"):
            ext = "png"
        rid = f"rId{rid_counter}"
        rid_counter += 1
        media_name = f"media/img_{len(media_files) + 1:04d}.{ext}"
        media_files.append((media_name, fp))
        max_cx = 5472000
        max_cy = 4140000
        cx = w_px * 9525
        cy = h_px * 9525
        scale = min(1.0, max_cx / max(1, cx), max_cy / max(1, cy))
        cx = max(95250, int(cx * scale))
        cy = max(95250, int(cy * scale))
        info = (rid, cx, cy)
        media_map[norm] = info
        return info

    def run_xml(text: str, bold: bool = False, size_hp: int = 20, color: str = "1F2937", code: bool = False) -> str:
        font_face = "Consolas" if code else "Microsoft YaHei"
        b_tag = "<w:b/>" if bold else ""
        clean_t = str(text) if code else strip_rich_markup(text)
        return (
            f'<w:r><w:rPr><w:rFonts w:ascii="{font_face}" w:eastAsia="Microsoft YaHei" w:hAnsi="{font_face}"/>'
            f'{b_tag}<w:sz w:val="{size_hp}"/><w:szCs w:val="{size_hp}"/><w:color w:val="{color}"/></w:rPr>'
            f'<w:t xml:space="preserve">{xml_escape(clean_t)}</w:t></w:r>'
        )

    def para_xml(
        content: str | List[str],
        style: Optional[str] = None,
        space_before: int = 40,
        space_after: int = 70,
        align: Optional[str] = None,
        keep_next: bool = False,
        page_break: bool = False,
        bold: bool = False,
        size_hp: int = 20,
        color: str = "1F2937",
    ) -> str:
        ppr = []
        if style:
            ppr.append(f'<w:pStyle w:val="{style}"/>')
        if keep_next:
            ppr.append("<w:keepNext/>")
        if page_break:
            ppr.append("<w:pageBreakBefore/>")
        if align:
            ppr.append(f'<w:jc w:val="{align}"/>')
        ppr.append(f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="276" w:lineRule="auto"/>')
        ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>"
        if isinstance(content, list):
            runs = "".join(content)
        else:
            lines = str(content).split("\n")
            runs_parts = []
            for idx, ln in enumerate(lines):
                if idx > 0:
                    runs_parts.append("<w:r><w:br/></w:r>")
                runs_parts.append(run_xml(ln, bold=bold, size_hp=size_hp, color=color))
            runs = "".join(runs_parts)
        return f"<w:p>{ppr_xml}{runs}</w:p>"

    def _as_text_block(val: Any) -> str:
        if isinstance(val, list):
            return "\n".join(str(x).strip() for x in val if str(x if x is not None else "").strip())
        return str(val if val is not None else "")

    def labeled_para(label: str, text: Any) -> str:
        body_txt = _as_text_block(text)
        if not body_txt.strip():
            return ""
        lbl_xml = para_xml(
            [run_xml(label, bold=True, size_hp=20, color="14532D")],
            space_before=70,
            space_after=20,
            keep_next=True,
        )
        body_xml = para_xml(body_txt, space_before=0, space_after=65, size_hp=20, color="1F2937")
        return lbl_xml + body_xml

    def card_box(lines: List[Tuple[str, bool, str]], bg_hex: str = "ECFDF5", accent_hex: str = "14532D") -> str:
        inner = []
        for text, is_b, col in lines:
            inner.append(para_xml(text, space_before=20, space_after=40, bold=is_b, size_hp=19, color=col))
        return (
            '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>'
            '<w:tblBorders><w:left w:val="single" w:sz="24" w:space="0" w:color="' + accent_hex + '"/>'
            '<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tblBorders></w:tblPr>'
            '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc>'
            '<w:tcPr><w:tcW w:w="9026" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="' + bg_hex + '"/>'
            '<w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/>'
            '<w:left w:w="180" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar></w:tcPr>'
            + "".join(inner)
            + "</w:tc></w:tr></w:tbl>"
        )

    def word_table(headers: Sequence[str], rows: Sequence[Sequence[Any]], header_hex: str = "14532D") -> str:
        n_cols = max(1, len(headers))
        col_w = int(9026 / n_cols)
        grid = "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(n_cols))
        hdr_cells = []
        for h in headers:
            hdr_cells.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>'
                f'<w:shd w:val="clear" w:color="auto" w:fill="{header_hex}"/></w:tcPr>'
                + para_xml(str(h), space_before=20, space_after=20, bold=True, size_hp=18, color="FFFFFF")
                + "</w:tc>"
            )
        tr_hdr = f'<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{"".join(hdr_cells)}</w:tr>'
        trs = [tr_hdr]
        for r_idx, row in enumerate(rows):
            fill = "FFFFFF" if r_idx % 2 == 0 else "F8FAFC"
            cells = []
            for ci in range(n_cols):
                val = str(row[ci]) if ci < len(row) else ""
                cells.append(
                    f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>'
                    f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>'
                    + para_xml(val, space_before=20, space_after=20, size_hp=18, color="1F2937")
                    + "</w:tc>"
                )
            trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{"".join(cells)}</w:tr>')
        return (
            '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>'
            '<w:tblBorders>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            '</w:tblBorders></w:tblPr>'
            f'<w:tblGrid>{grid}</w:tblGrid>{"".join(trs)}</w:tbl>'
        )

    def img_para(rel_path: str, caption: str) -> str:
        nonlocal docpr_counter
        info = register_image(rel_path)
        if not info:
            return para_xml(f"[图片缺失: {rel_path}] {caption}", color="DC2626", size_hp=18)
        rid, cx, cy = info
        doc_id = docpr_counter
        docpr_counter += 1
        pic_xml = (
            f'<w:p><w:pPr><w:jc w:val="center"/><w:keepNext/><w:spacing w:before="60" w:after="20"/></w:pPr>'
            f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" '
            f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:docPr id="{doc_id}" name="Img{doc_id}"/>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:nvPicPr><pic:cNvPr id="{doc_id}" name="Img{doc_id}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
            f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
        )
        cap_xml = para_xml(caption, space_before=10, space_after=80, align="center", size_hp=17, color="475569")
        return pic_xml + cap_xml

    body: List[str] = []
    body.append(para_xml(title, style="Title", space_before=900, space_after=120, align="center"))
    body.append(para_xml(subtitle, space_before=40, space_after=240, align="center", size_hp=24, color="475569"))
    st = summaries["stats"]
    body.append(
        card_box(
            [
                (f"整理范围：共 {st['chapters']} 章，{st['kps']} 个知识点", True, "14532D"),
                (f"配图规模：原课件图 {st['original_images']} 张 + 自绘辅助图 {st['aux_figures']} 张（均明确标注“非原图”）", False, "1F2937"),
                ("适用场景：Word 深度精读 + StarNote / 平板分屏高亮批注", False, "475569"),
            ]
        )
    )
    body.append(para_xml("总目录概览", style="Heading1", page_break=True))
    toc_rows = [
        [
            f"第 {ch['chapter_num']} 章",
            _clean_chapter_title(ch["chapter_title"]),
            ch.get("ppt_range", ""),
            str(sum(len(s.get("knowledge_points", [])) for s in ch.get("sections", []))),
        ]
        for ch in chapters
    ]
    body.append(word_table(["章节", "章节标题", "覆盖课件范围", "知识点数"], toc_rows))

    def _append_docx_exercise_card(
        ex: Dict[str, Any],
        default_num: str,
        default_type: str,
        accent_hex: str,
        title_hex: str,
    ) -> None:
        if ex.get("ref_only"):
            _append_docx_exercise_refs([ex], "大纲点名 · 书本自查题（原题见教材，自行翻书）")
            return
        q_num = str(ex.get("number") or default_num)
        syl_tag = " [★ 大纲点名]" if ex.get("syllabus_named") else ""
        q_lines: List[Tuple[str, bool, str]] = [
            (f"{q_num}（{ex.get('type', default_type)}）{syl_tag}", True, title_hex),
            (str(ex.get("stem") or ex.get("question") or ""), False, "111827"),
        ]
        for opt in ex.get("options", []) or []:
            q_lines.append((f"  {opt}", False, "334155"))
        q_lines.append((f"【参考答案】{ex.get('answer', '')}", True, "14532D"))
        expl = str(ex.get("ppt_explanation") or ex.get("explanation") or "").strip()
        supp = str(ex.get("supplement_explanation") or "").strip()
        if expl:
            tag = "【AI补充解析】" if ex.get("ai_supplemented") and not ex.get("ppt_explanation") else "【解析】"
            q_lines.append((f"{tag}{expl}", False, "1F2937"))
        if supp:
            q_lines.append((f"【补充解析】{supp}", False, "1F2937"))
        body.append(card_box(q_lines, bg_hex="F8FAFC", accent_hex=accent_hex))
        for fig in ex.get("figures", []) or []:
            if isinstance(fig, dict) and fig.get("file"):
                body.append(img_para(fig["file"], str(fig.get("caption", "题干配图") or "题干配图")))

    def _append_docx_exercise_refs(refs: Any, heading: str) -> None:
        if not refs:
            return
        lines: List[Tuple[str, bool, str]] = [(f"📖 {heading}", True, "B45309")]
        for item in refs:
            if isinstance(item, str):
                t = item.strip()
                if t:
                    lines.append((f"• {t}", False, "1F2937"))
            elif isinstance(item, dict):
                t = str(item.get("title") or item.get("number") or "").strip()
                if not t:
                    continue
                src = str(item.get("source") or "").strip()
                note = str(item.get("syllabus_note") or item.get("note") or "").strip()
                line = f"• {t}" + (f" [{src}]" if src else "") + (f" — {note}" if note else "")
                lines.append((line, False, "1F2937"))
        if len(lines) > 1:
            body.append(card_box(lines, bg_hex="FFFBEB", accent_hex="D97706"))

    for ch in chapters:
        body.append(para_xml(format_chapter_heading(ch["chapter_num"], ch["chapter_title"]), style="Heading1", page_break=True))
        if ch.get("ppt_range"):
            body.append(labeled_para("课件范围", ch["ppt_range"]))
        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named")):
            sc_title = str(sc.get("title") or f"第{ch['chapter_num']}章 复习大纲高频考点")
            sc_lines: List[Tuple[str, bool, str]] = [(f"★ {sc_title}", True, "92400E")]
            for item in (sc.get("core") or []):
                sc_lines.append((f"• {item}", False, "1F2937"))
            if sc.get("exam"):
                sc_lines.append((f"一般考点：{'；'.join(sc['exam'])}", False, "475569"))
            if sc.get("named"):
                sc_lines.append((f"点名习题 / 实验 / 图表：{' ｜ '.join(sc['named'])}", True, "B45309"))
            body.append(card_box(sc_lines, bg_hex="FFFBEB", accent_hex="D97706"))
        _append_docx_exercise_refs(ch.get("exercise_refs"), "本章大纲点名 · 书本自查题（原题见教材，自行翻书）")
        if include_audit_tables or not (isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named"))):
            if ch.get("knowledge_framework"):
                body.append(card_box([("知识框架总览", True, "14532D"), (ch["knowledge_framework"], False, "1F2937")]))
            if ch.get("learning_objectives"):
                objs = [("学习目标与能力要求", True, "4338CA")] + [(f"• {o}", False, "1F2937") for o in ch["learning_objectives"]]
                body.append(card_box(objs, bg_hex="EEF2FF", accent_hex="4338CA"))
            if ch.get("key_points_and_pitfalls"):
                kpp = [("本章重点与高频易错点", True, "B45309")] + [(f"• {p}", False, "1F2937") for p in ch["key_points_and_pitfalls"]]
                body.append(card_box(kpp, bg_hex="FFFBEB", accent_hex="B45309"))

        for sec in ch.get("sections", []) or []:
            sec_sfx = _format_exam_suffix(sec.get("exam_level"), sec.get("named_exercises"))
            body.append(para_xml(f"{sec['sec_id']} {sec['sec_title']}{sec_sfx}", style="Heading2"))
            if sec.get("summary"):
                sum_txt = _as_text_block(sec["summary"])
                if sum_txt.strip():
                    body.append(para_xml(sum_txt, size_hp=20, color="334155"))
            for kp in sec.get("knowledge_points", []) or []:
                kp_sfx = _format_exam_suffix(kp.get("exam_level"), kp.get("named_exercises"))
                src_p = f"（{kp.get('ppt_source', '')}）" if kp.get("ppt_source") else ""
                body.append(para_xml(f"{kp['kp_id']} {kp['kp_title']}{src_p}{kp_sfx}", style="Heading3"))

                d_img_buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
                for oimg in kp.get("original_images", []) or []:
                    if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
                        continue
                    ak = str(oimg.get("after") or oimg.get("anchor") or oimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    d_img_buckets.setdefault(ak, ([], []))[0].append(oimg)
                for aimg in kp.get("aux_figures", []) or []:
                    if not isinstance(aimg, dict):
                        continue
                    ak = str(aimg.get("after") or aimg.get("anchor") or aimg.get("position") or "").strip().lower()
                    ak = "_default" if (not ak or ak in ("default", "auto", "inline")) else ak
                    d_img_buckets.setdefault(ak, ([], []))[1].append(aimg)

                def _emit_docx_imgs(anchor_key: str) -> None:
                    o_l, a_l = d_img_buckets.pop(anchor_key, ([], []))
                    for oimg in o_l:
                        body.append(img_para(oimg.get("file", ""), compact_orig_caption(oimg)))
                    for aimg in a_l:
                        cap = str(aimg.get("caption", "非原图") or "").strip()
                        if aimg.get("legend"):
                            cap += f"（{aimg['legend']}）"
                        rel_f = str(aimg.get("file", "") or "").replace("\\", "/").strip()
                        if not rel_f:
                            if isinstance(aimg.get("svg_spec"), dict):
                                body.append(para_xml(f"[内联矢量图（请查阅 PDF/网页版查看高清矢量）] {cap}", color="14532D", size_hp=18))
                            continue
                        body.append(img_para(rel_f, cap))

                has_def = bool(kp.get("definition"))
                if has_def:
                    def_txt = _as_text_block(kp["definition"])
                    if def_txt.strip():
                        body.append(para_xml(def_txt, size_hp=20, color="1F2937"))
                    _emit_docx_imgs("definition")
                mech_val = kp.get("mechanism")
                if mech_val:
                    mech_t = str(kp.get("mechanism_title") or "").strip()
                    if isinstance(mech_val, list) and any(k.startswith("mechanism:") for k in d_img_buckets):
                        if has_def or mech_t:
                            body.append(para_xml(mech_t or "原理与要点", bold=True, size_hp=20, color="14532D", keep_next=True))
                        for m_i, m_item in enumerate(mech_val):
                            mt = _as_text_block(m_item)
                            if mt.strip():
                                body.append(para_xml(mt, size_hp=20, color="1F2937"))
                            _emit_docx_imgs(f"mechanism:{m_i}")
                        _emit_docx_imgs("mechanism")
                    else:
                        if has_def or mech_t:
                            body.append(labeled_para(mech_t or "原理与要点", mech_val))
                        else:
                            mt = _as_text_block(mech_val)
                            if mt.strip():
                                body.append(para_xml(mt, size_hp=20, color="1F2937"))
                        _emit_docx_imgs("mechanism")
                if kp.get("steps"):
                    st_title = str(kp.get("steps_title") or "").strip() or "执行步骤"
                    st_lines: List[Tuple[str, bool, str]] = [(st_title, True, "14532D")]
                    for st_i, st_item in enumerate(kp["steps"], 1):
                        if isinstance(st_item, dict):
                            t_s = str(st_item.get("title", "") or "").strip()
                            d_s = str(st_item.get("desc", "") or "").strip()
                            st_lines.append((f"{st_i}. {t_s}" + (f"：{d_s}" if d_s else ""), False, "1F2937"))
                        else:
                            st_lines.append((f"{st_i}. {st_item}", False, "1F2937"))
                    body.append(card_box(st_lines, bg_hex="F8FAFC", accent_hex="14532D"))
                    _emit_docx_imgs("steps")
                _emit_docx_imgs("_default")
                if kp.get("formulas"):
                    f_lines = [("公式与定量关系", True, "14532D")] + [(str(f), False, "1F2937") for f in kp["formulas"]]
                    body.append(card_box(f_lines))
                    _emit_docx_imgs("formulas")
                if kp.get("code"):
                    c_blk = kp["code"]
                    if isinstance(c_blk, dict):
                        c_raw = str(c_blk.get("code", ""))
                        c_note = str(c_blk.get("notes", "") or "")
                        c_title = str(c_blk.get("title") or "代码与配置")
                    else:
                        c_raw, c_note, c_title = str(c_blk), "", "代码与配置"
                    if c_raw.strip():
                        c_lines: List[Tuple[str, bool, str]] = [(c_title, True, "334155"), (c_raw, False, "0F172A")]
                        if c_note.strip():
                            c_lines.append((f"说明：{c_note}", False, "475569"))
                        body.append(card_box(c_lines, bg_hex="F1F5F9", accent_hex="334155"))
                    _emit_docx_imgs("code")
                if kp.get("fields"):
                    f_rows = [[x.get("name", ""), x.get("size_or_type", x.get("size", "")), x.get("meaning", "")] for x in kp["fields"]]
                    body.append(word_table(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows))
                    _emit_docx_imgs("fields")
                for t_idx, tbl in enumerate(kp.get("tables", []) or []):
                    if tbl.get("title"):
                        body.append(para_xml(f"表：{tbl['title']}", bold=True, size_hp=19, color="14532D", keep_next=True))
                    if tbl.get("headers"):
                        body.append(word_table(tbl["headers"], tbl.get("rows", [])))
                    _emit_docx_imgs(f"tables:{t_idx}")
                if kp.get("tables"):
                    _emit_docx_imgs("tables")
                ex_valid = [ex for ex in (kp.get("examples", []) or []) if _as_text_block(ex).strip()]
                for ex_idx, ex in enumerate(ex_valid, 1):
                    ex_lbl = "实例说明" if len(ex_valid) == 1 else f"实例说明 {ex_idx}"
                    body.append(labeled_para(ex_lbl, ex))
                if ex_valid:
                    _emit_docx_imgs("examples")
                for rem_k in list(d_img_buckets.keys()):
                    _emit_docx_imgs(rem_k)
                if kp.get("pitfalls"):
                    pf_lines = [("易错点提醒", True, "DC2626")] + [(f"• {p}", False, "1F2937") for p in kp["pitfalls"]]
                    body.append(card_box(pf_lines, bg_hex="FEF2F2", accent_hex="DC2626"))
                for co in kp.get("callouts", []) or []:
                    if not isinstance(co, dict):
                        continue
                    raw_style = co.get("style")
                    co_style = "exam" if (raw_style is None or str(raw_style).strip() == "") else (
                        str(raw_style).strip().lower() if str(raw_style).strip().lower() in ("exam", "tip", "warn", "note") else "tip"
                    )
                    co_txt = _as_text_block(co.get("content"))
                    if not co_txt.strip():
                        continue
                    co_map = {
                        "exam": ("FFFBEB", "D97706", "B45309"),
                        "tip": ("ECFDF5", "14532D", "14532D"),
                        "warn": ("FEF2F2", "DC2626", "B91C1C"),
                        "note": ("EFF6FF", "1D4ED8", "1E40AF"),
                    }
                    bg_h, acc_h, hd_h = co_map[co_style]
                    co_lines: List[Tuple[str, bool, str]] = []
                    if str(co.get("heading") or "").strip():
                        co_lines.append((str(co["heading"]).strip(), True, hd_h))
                    for ln in co_txt.split("\n"):
                        if ln.strip():
                            co_lines.append((ln, False, "1F2937"))
                    if co_lines:
                        body.append(card_box(co_lines, bg_hex=bg_h, accent_hex=acc_h))
                if kp.get("teacher_notes"):
                    tn_raw = kp["teacher_notes"]
                    tn_list = [tn_raw] if isinstance(tn_raw, str) else list(tn_raw)
                    tn_lines = [("讲师备注与课堂提示", True, "0F766E")] + [
                        (str(x), False, "1F2937") for x in tn_list if str(x or "").strip()
                    ]
                    if len(tn_lines) > 1:
                        body.append(card_box(tn_lines, bg_hex="F0FDFA", accent_hex="0F766E"))
                for iex_idx, iex in enumerate(kp.get("exercises", []) or [], 1):
                    if isinstance(iex, dict):
                        _append_docx_exercise_card(iex, f"随堂练习 {iex_idx}", "随堂练习", "0284C7", "0369A1")
                _append_docx_exercise_refs(kp.get("exercise_refs"), "大纲点名 · 书本自查题（原题见教材，自行翻书）")

            for sex_idx, sex in enumerate(sec.get("exercises", []) or [], 1):
                if isinstance(sex, dict):
                    _append_docx_exercise_card(sex, f"随堂练习 {sex_idx}", "随堂练习", "0284C7", "0369A1")
            _append_docx_exercise_refs(sec.get("exercise_refs"), "本节大纲点名 · 书本自查题（原题见教材，自行翻书）")

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        if ch_mock_exs:
            ex_title = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            body.append(para_xml(ex_title, style="Heading2"))
            for ex_idx, ex in enumerate(ch_mock_exs, 1):
                if isinstance(ex, dict):
                    _append_docx_exercise_card(ex, f"模拟练习 {ex_idx}", "模拟练习", "14532D", "1D4ED8")

        if include_audit_tables and ch.get("coverage_table"):
            body.append(para_xml(f"第{ch['chapter_num']}章 课件逐页覆盖对照表", style="Heading2"))
            rows = [[x.get("source", ""), x.get("topic", ""), x.get("target_sec", ""), x.get("status", "已覆盖")] for x in ch["coverage_table"]]
            body.append(word_table(["课件来源", "覆盖主题", "对应章节", "状态"], rows))

    if len(chapters) > 1 or summaries["terms"] or summaries["formulas"] or summaries["protocols"] or summaries["comparisons"]:
        body.append(para_xml("全书核心汇总", style="Heading1", page_break=True))
        if summaries["terms"]:
            body.append(para_xml("核心术语表", style="Heading2"))
            t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
            body.append(word_table(["所属章节", "术语", "缩写", "精确释义"], t_rows))
        if summaries["formulas"]:
            body.append(para_xml("核心公式与计算汇总", style="Heading2"))
            f_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()] for x in summaries["formulas"]]
            body.append(word_table(["所属章节", "公式名称", "表达式", "参数与适用条件"], f_rows))
        if summaries["protocols"]:
            body.append(para_xml("核心机制与方案总览", style="Heading2"))
            p_rows = [[x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")] for x in summaries["protocols"]]
            body.append(word_table(["所属章节", "名称", "层次/范围", "核心要点"], p_rows))
        if summaries["comparisons"]:
            body.append(para_xml("重点对比辨析汇总", style="Heading2"))
            for comp in summaries["comparisons"]:
                if comp.get("title"):
                    body.append(para_xml(f"[{comp.get('chapter', '')}] {comp['title']}", bold=True, size_hp=19, color="4338CA", keep_next=True))
                if comp.get("headers"):
                    body.append(word_table(comp["headers"], comp.get("rows", [])))
        if include_audit_tables and summaries["six_dim"]:
            body.append(para_xml("考前六维复习索引", style="Heading2"))
            s_rows = [[d["label"], str(d["count"]), "；".join(d["items"][:12]) + (" 等" if len(d["items"]) > 12 else "")] for d in summaries["six_dim"]]
            body.append(word_table(["复习维度", "命中数", "关联知识点示例"], s_rows))

    if isinstance(appendix, dict) and any(appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms")):
        app_title = str(appendix.get("title") or "复习大纲考前速查专题")
        body.append(para_xml(f"★ {app_title}", style="Heading1", page_break=True))
        if appendix.get("intro"):
            body.append(para_xml(str(appendix["intro"]), size_hp=19, color="334155"))
        if appendix.get("syllabus_outline"):
            body.append(para_xml("复习大纲正文与索引", style="Heading2"))
            for ch_idx_s, ch_grp in enumerate(appendix["syllabus_outline"], 1):
                if not isinstance(ch_grp, dict):
                    continue
                items = ch_grp.get("items") or []
                if not items:
                    continue
                ch_head = str(ch_grp.get("chapter") or f"第 {ch_idx_s} 章").strip()
                if ch_head:
                    body.append(para_xml(ch_head, style="Heading3"))
                s_rows = []
                for it in items:
                    if not isinstance(it, dict):
                        continue
                    tgts = " / ".join(
                        str(t.get("label") or t.get("ref") or "").strip()
                        for t in (it.get("targets") or [])
                        if isinstance(t, dict) and (t.get("label") or t.get("ref"))
                    ) or "—"
                    s_rows.append([str(it.get("num", "") or ""), str(it.get("text", "") or ""), tgts])
                if s_rows:
                    body.append(word_table(["序号", "大纲考点内容", "关联章节 / 知识点"], s_rows))
        if appendix.get("checklist"):
            body.append(para_xml("考前点名习题与实验打卡表", style="Heading2"))
            c_rows = [
                [x.get("chapter", ""), x.get("item", x.get("label", "")), x.get("points", x.get("desc", "")), x.get("target_sec", "")]
                for x in appendix["checklist"]
                if isinstance(x, dict)
            ]
            body.append(word_table(["所属章节", "点名习题 / 实验 / 图表", "核心考点与答题关键", "对应小节"], c_rows))
        if appendix.get("comparisons"):
            body.append(para_xml("横向归纳比较详解", style="Heading2"))
            for comp in appendix["comparisons"]:
                if not isinstance(comp, dict):
                    continue
                if comp.get("title"):
                    body.append(para_xml(str(comp["title"]), style="Heading3"))
                if comp.get("headers"):
                    body.append(word_table(comp["headers"], comp.get("rows", [])))
        if appendix.get("commands"):
            body.append(para_xml("核心命令 / 工具速查", style="Heading2"))
            cmds = appendix["commands"]
            if isinstance(cmds, dict) and cmds.get("headers"):
                body.append(word_table(cmds["headers"], cmds.get("rows", [])))
            else:
                cmd_rows = [
                    [c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))]
                    for c in cmds
                    if isinstance(c, dict)
                ]
                body.append(word_table(["类别", "命令 / 工具", "常用法与考点说明"], cmd_rows))
        if appendix.get("terms"):
            body.append(para_xml("必知核心术语速记", style="Heading2"))
            t_rows = [
                [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))]
                for t in appendix["terms"]
                if isinstance(t, dict)
            ]
            body.append(word_table(["术语", "全称 / 缩写", "核心释义与考点"], t_rows))

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<w:body>"
        + "".join(body)
        + '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/>'
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:footer="680"/></w:sectPr>'
        "</w:body></w:document>"
    )

    rels_extra = "".join(
        f'<Relationship Id="rId{idx + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{name}"/>'
        for idx, (name, _) in enumerate(media_files)
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        + rels_extra
        + "</Relationships>"
    )
    pkg_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", pkg_rels_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", _docx_styles_xml())
        zf.writestr("word/footer1.xml", _docx_footer_xml(title))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        for media_name, src_fp in media_files:
            zf.write(src_fp, f"word/{media_name}")
    return out_path


def write_uncertainties_docx(out_path: Path, uncertainties: Sequence[Dict[str, Any]], title: str) -> Path:
    rows_xml = []
    headers = ["所属章节", "位置 / 课件出处", "待确认问题", "核查说明"]
    col_w = [1800, 2200, 2600, 2426]
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_w)
    hdr_cells = "".join(
        f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="14532D"/></w:tcPr>'
        f'<w:p><w:r><w:rPr><w:b/><w:sz w:val="19"/><w:color w:val="FFFFFF"/></w:rPr><w:t>{xml_escape(h)}</w:t></w:r></w:p></w:tc>'
        for h, w in zip(headers, col_w)
    )
    rows_xml.append(f'<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{hdr_cells}</w:tr>')
    data_list = list(uncertainties) or [{"chapter": "全书", "location": "全部章节", "issue": "无未决遗漏项", "note": "全部分片校验通过"}]
    for idx, u in enumerate(data_list):
        fill = "FFFFFF" if idx % 2 == 0 else "F8FAFC"
        vals = [u.get("chapter", ""), u.get("location", ""), u.get("issue", ""), u.get("note", "")]
        cells = "".join(
            f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>'
            f'<w:p><w:r><w:rPr><w:sz w:val="18"/><w:color w:val="1F2937"/></w:rPr><w:t xml:space="preserve">{xml_escape(str(v))}</w:t></w:r></w:p></w:tc>'
            for v, w in zip(vals, col_w)
        )
        rows_xml.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells}</w:tr>')

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>'
        f'<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>{xml_escape(title)} — 待确认与遗漏清单</w:t></w:r></w:p>'
        f'<w:p><w:r><w:t>共记录 {len(uncertainties)} 条待确认项。</w:t></w:r></w:p>'
        f'<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders>'
        '<w:top w:val="single" w:sz="6" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/>'
        '<w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>'
        f'</w:tblBorders></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{"".join(rows_xml)}</w:tbl>'
        '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/>'
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>'
        '</w:body></w:document>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        '</Relationships>'
    )
    pkg_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    cts = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '</Types>'
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", cts)
        zf.writestr("_rels/.rels", pkg_rels)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", _docx_styles_xml())
        zf.writestr("word/footer1.xml", _docx_footer_xml(f"{title} 待确认清单"))
        zf.writestr("word/_rels/document.xml.rels", rels)
    return out_path


def verify_docx_file(docx_path: Path) -> List[str]:
    errs: List[str] = []
    if not docx_path.exists():
        return [f"{docx_path.name}: 文件不存在"]
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    ET.fromstring(zf.read(name))
                except Exception as exc:
                    errs.append(f"{docx_path.name} -> {name} XML解析错误: {exc}")

        if "word/_rels/document.xml.rels" in names and "word/document.xml" in names:
            rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            rel_targets = {el.attrib.get("Id"): el.attrib.get("Target") for el in rels_root}
            doc_bytes = zf.read("word/document.xml")
            doc_root = ET.fromstring(doc_bytes)
            r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
            wp_ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
            docpr_ids = set()
            for el in doc_root.iter():
                if el.tag == wp_ns:
                    did = el.attrib.get("id")
                    if did in docpr_ids:
                        errs.append(f"{docx_path.name}: 存在重复 wp:docPr id={did}")
                    docpr_ids.add(did)
                emb = el.attrib.get(r_ns)
                if emb:
                    tgt = rel_targets.get(emb)
                    if not tgt or f"word/{tgt}" not in names:
                        errs.append(f"{docx_path.name}: r:embed={emb} 指向缺失媒体 {tgt}")

            plain_text = "".join(doc_root.itertext())
            pats = MARKDOWN_FORBIDDEN_PATTERNS if "待确认" in docx_path.name else FORBIDDEN_PATTERNS
            for label, pat in pats:
                if pat.search(plain_text):
                    errs.append(f"{docx_path.name}: 正文命中禁用模式 [{label}]")
    return errs
