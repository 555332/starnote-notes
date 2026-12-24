#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pure-Python OOXML (.docx) notes & uncertainties exporter + verifier for course ppt v6.
Supports interleaved knowledge-code layouts (mechanism[i].code, steps[i].code, kp.code list, kp.blocks).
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

_STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:cs="Microsoft YaHei"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="1F2937"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="80" w:line="280" w:lineRule="auto"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="160"/></w:pPr><w:rPr><w:b/><w:sz w:val="48"/><w:szCs w:val="48"/><w:color w:val="14532D"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="220" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="14532D"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:color w:val="1E293B"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="4338CA"/></w:rPr></w:style>
</w:styles>"""

_PKG_RELS_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
_CONTENT_TYPES_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'


def _format_exam_suffix(exam_level: Any, named_exercises: Any) -> str:
    lvl = str(exam_level or "").strip().lower()
    parts = (["[★ 大纲核心重点]"] if lvl == "core" else (["[大纲考点]"] if lvl == "exam" else [])) + [f"[{str(x).strip()}]" for x in (named_exercises or []) if str(x).strip()]
    return (" " + " ".join(parts)) if parts else ""


def _footer_xml(title: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        f'<w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">{xml_escape(title)}  |  第 </w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t> 页</w:t></w:r></w:p></w:ftr>'
    )


def _run_xml(text: str, bold: bool = False, size_hp: int = 20, color: str = "1F2937", code: bool = False) -> str:
    face = "Consolas" if code else "Microsoft YaHei"
    clean = str(text) if code else strip_rich_markup(text)
    return f'<w:r><w:rPr><w:rFonts w:ascii="{face}" w:eastAsia="Microsoft YaHei" w:hAnsi="{face}"/>{"<w:b/>" if bold else ""}<w:sz w:val="{size_hp}"/><w:szCs w:val="{size_hp}"/><w:color w:val="{color}"/></w:rPr><w:t xml:space="preserve">{xml_escape(clean)}</w:t></w:r>'


def _para_xml(content: str | List[str], style: Optional[str] = None, sb: int = 40, sa: int = 70, align: Optional[str] = None, keep_next: bool = False, page_break: bool = False, bold: bool = False, size_hp: int = 20, color: str = "1F2937", code: bool = False) -> str:
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else "") + ("<w:keepNext/>" if keep_next else "") + ("<w:pageBreakBefore/>" if page_break else "") + (f'<w:jc w:val="{align}"/>' if align else "") + f'<w:spacing w:before="{sb}" w:after="{sa}" w:line="276" w:lineRule="auto"/>'
    if isinstance(content, list):
        runs = "".join(content)
    else:
        runs = "<w:r><w:br/></w:r>".join(_run_xml(ln, bold=bold, size_hp=size_hp, color=color, code=code) for ln in str(content).split("\n"))
    return f"<w:p><w:pPr>{ppr}</w:pPr>{runs}</w:p>"


def _card_box(lines: List[Tuple[str, bool, str]], bg_hex: str = "ECFDF5", accent_hex: str = "14532D", code_body: bool = False) -> str:
    inner = "".join(_para_xml(t, sb=20, sa=40, bold=b, size_hp=19, color=c, code=(code_body and not b)) for t, b, c in lines)
    return f'<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders><w:left w:val="single" w:sz="24" w:space="0" w:color="{accent_hex}"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tblBorders></w:tblPr><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9026" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{bg_hex}"/><w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/><w:left w:w="180" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar></w:tcPr>{inner}</w:tc></w:tr></w:tbl>'


def _word_table(headers: Sequence[str], rows: Sequence[Sequence[Any]], header_hex: str = "14532D") -> str:
    n_cols = max(1, len(headers))
    cw = int(9026 / n_cols)
    grid = "".join(f'<w:gridCol w:w="{cw}"/>' for _ in range(n_cols))
    hdr = "".join(f'<w:tc><w:tcPr><w:tcW w:w="{cw}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{header_hex}"/></w:tcPr>{_para_xml(str(h), sb=20, sa=20, bold=True, size_hp=18, color="FFFFFF")}</w:tc>' for h in headers)
    trs = [f'<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{hdr}</w:tr>']
    for ri, row in enumerate(rows):
        fill = "FFFFFF" if ri % 2 == 0 else "F8FAFC"
        cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="{cw}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>{_para_xml(str(row[ci]) if ci < len(row) else "", sb=20, sa=20, size_hp=18)}</w:tc>' for ci in range(n_cols))
        trs.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells}</w:tr>')
    return f'<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="6" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/></w:tblBorders></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{"".join(trs)}</w:tbl>'


def _as_text(val: Any) -> str:
    if isinstance(val, list):
        return "\n".join(str(x).strip() for x in val if str(x if x is not None else "").strip())
    return str(val if val is not None else "")


def _write_docx_zip(out_path: Path, body_xml: str, title: str, media_files: Sequence[Tuple[str, Path]] = ()) -> Path:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>'
        + body_xml
        + '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:footer="680"/></w:sectPr></w:body></w:document>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        + "".join(f'<Relationship Id="rId{idx + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{name}"/>' for idx, (name, _) in enumerate(media_files))
        + "</Relationships>"
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", _PKG_RELS_XML)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", _STYLES_XML)
        zf.writestr("word/footer1.xml", _footer_xml(title))
        zf.writestr("word/_rels/document.xml.rels", rels)
        for name, fp in media_files:
            zf.write(fp, f"word/{name}")
    return out_path


def write_docx_notes(
    out_path: Path, chapters: Sequence[Dict[str, Any]], summaries: Dict[str, Any], workspace: Path,
    title: str, subtitle: str, include_audit_tables: bool = False, appendix: Optional[Dict[str, Any]] = None,
) -> Path:
    media_files: List[Tuple[str, Path]] = []
    media_map: Dict[str, Tuple[str, int, int]] = {}
    rid_counter, docpr_counter = 3, 1

    def reg_img(rel_path: str) -> Optional[Tuple[str, int, int]]:
        nonlocal rid_counter
        norm = str(rel_path).replace("\\", "/")
        if norm in media_map:
            return media_map[norm]
        fp, err = safe_workspace_relpath(workspace, norm)
        if err or fp is None or not fp.is_file():
            return None
        with Image.open(fp) as im:
            w_px, h_px = im.size
        ext = fp.suffix.lower().lstrip(".")
        ext = ext if ext in ("png", "jpg", "jpeg") else "png"
        rid = f"rId{rid_counter}"; rid_counter += 1
        media_name = f"media/img_{len(media_files) + 1:04d}.{ext}"
        media_files.append((media_name, fp))
        cx, cy = w_px * 9525, h_px * 9525
        sc = min(1.0, 5472000 / max(1, cx), 4140000 / max(1, cy))
        media_map[norm] = (rid, max(95250, int(cx * sc)), max(95250, int(cy * sc)))
        return media_map[norm]

    def img_para(rel_path: str, caption: str) -> str:
        nonlocal docpr_counter
        info = reg_img(rel_path)
        if not info:
            return _para_xml(f"[图片缺失: {rel_path}] {caption}", color="DC2626", size_hp=18)
        rid, cx, cy = info
        did = docpr_counter; docpr_counter += 1
        return (
            f'<w:p><w:pPr><w:jc w:val="center"/><w:keepNext/><w:spacing w:before="60" w:after="20"/></w:pPr><w:r><w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{did}" name="Img{did}"/>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="{did}" name="Img{did}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            + _para_xml(caption, sb=10, sa=80, align="center", size_hp=17, color="475569")
        )

    body: List[str] = [
        _para_xml(title, style="Title", sb=900, sa=120, align="center"),
        _para_xml(subtitle, sb=40, sa=240, align="center", size_hp=24, color="475569"),
        _card_box([
            (f"整理范围：共 {summaries['stats']['chapters']} 章，{summaries['stats']['kps']} 个知识点", True, "14532D"),
            (f"配图规模：原课件图 {summaries['stats']['original_images']} 张 + 辅助图 {summaries['stats']['aux_figures']} 张", False, "1F2937"),
        ]),
        _para_xml("总目录概览", style="Heading1", page_break=True),
        _word_table(["章节", "章节标题", "覆盖课件范围", "知识点数"], [[f"第 {c['chapter_num']} 章", _clean_chapter_title(c["chapter_title"]), c.get("ppt_range", ""), str(sum(len(s.get("knowledge_points", [])) for s in c.get("sections", [])))] for c in chapters]),
    ]

    def _emit_code(c_val: Any) -> None:
        if not c_val:
            return
        for item in (c_val if isinstance(c_val, list) else [c_val]):
            if isinstance(item, dict):
                raw, note, ct = str(item.get("code", "")), str(item.get("notes", "") or ""), str(item.get("title") or "代码与配置")
            else:
                raw, note, ct = str(item), "", "代码与配置"
            if raw.strip():
                lines = [(ct, True, "334155"), (raw, False, "0F172A")] + ([(f"说明：{note}", False, "475569")] if note.strip() else [])
                body.append(_card_box(lines, bg_hex="F1F5F9", accent_hex="334155", code_body=True))

    def _emit_refs(refs: Any, heading: str) -> None:
        if not refs:
            return
        lines = [(f"📖 {heading}", True, "B45309")]
        for it in refs:
            if isinstance(it, str) and it.strip():
                lines.append((f"• {it.strip()}", False, "1F2937"))
            elif isinstance(it, dict) and str(it.get("title") or it.get("number") or "").strip():
                t = str(it.get("title") or it.get("number")).strip()
                s = str(it.get("source") or "").strip()
                n = str(it.get("syllabus_note") or it.get("note") or "").strip()
                lines.append((f"• {t}" + (f" [{s}]" if s else "") + (f" — {n}" if n else ""), False, "1F2937"))
        if len(lines) > 1:
            body.append(_card_box(lines, bg_hex="FFFBEB", accent_hex="D97706"))

    def _emit_ex(ex: Dict[str, Any], default_num: str, default_type: str, accent: str, title_hex: str) -> None:
        if ex.get("ref_only"):
            _emit_refs([ex], "大纲点名 · 书本自查题")
            return
        lines = [(f"{ex.get('number') or default_num}（{ex.get('type', default_type)}）" + (" [★ 大纲点名]" if ex.get("syllabus_named") else ""), True, title_hex), (str(ex.get("stem") or ex.get("question") or ""), False, "111827")]
        lines.extend((f"  {o}", False, "334155") for o in (ex.get("options") or []))
        lines.append((f"【参考答案】{ex.get('answer', '')}", True, "14532D"))
        if expl := str(ex.get("ppt_explanation") or ex.get("explanation") or "").strip():
            lines.append((f"{'【AI补充解析】' if (ex.get('ai_supplemented') and not ex.get('ppt_explanation')) else '【解析】'}{expl}", False, "1F2937"))
        if supp := str(ex.get("supplement_explanation") or "").strip():
            lines.append((f"【补充解析】{supp}", False, "1F2937"))
        body.append(_card_box(lines, bg_hex="F8FAFC", accent_hex=accent))
        for fig in ex.get("figures", []) or []:
            if isinstance(fig, dict) and fig.get("file"):
                body.append(img_para(fig["file"], str(fig.get("caption") or "题干配图")))

    for ch in chapters:
        body.append(_para_xml(format_chapter_heading(ch["chapter_num"], ch["chapter_title"]), style="Heading1", page_break=True))
        if ch.get("ppt_range"):
            body.append(_para_xml(f"课件范围：{ch['ppt_range']}", size_hp=19, color="475569"))
        _emit_refs(ch.get("exercise_refs"), "本章大纲点名 · 书本自查题")
        for sec in ch.get("sections", []) or []:
            body.append(_para_xml(f"{sec['sec_id']} {sec['sec_title']}{_format_exam_suffix(sec.get('exam_level'), sec.get('named_exercises'))}", style="Heading2"))
            for kp in sec.get("knowledge_points", []) or []:
                src_p = f"（{kp['ppt_source']}）" if kp.get("ppt_source") else ""
                body.append(_para_xml(f"{kp['kp_id']} {kp['kp_title']}{src_p}{_format_exam_suffix(kp.get('exam_level'), kp.get('named_exercises'))}", style="Heading3"))
                if kp.get("definition"):
                    body.append(_para_xml(_as_text(kp["definition"])))
                if mech := kp.get("mechanism"):
                    if isinstance(mech, list) and any(isinstance(x, dict) for x in mech):
                        for mi in mech:
                            if isinstance(mi, dict):
                                if mi.get("title"):
                                    body.append(_para_xml(str(mi["title"]), bold=True, color="14532D", keep_next=True))
                                if mi.get("text") or mi.get("content"):
                                    body.append(_para_xml(_as_text(mi.get("text") or mi.get("content"))))
                                _emit_code(mi.get("code"))
                            else:
                                body.append(_para_xml(_as_text(mi)))
                    else:
                        body.append(_para_xml(_as_text(mech)))
                for st_i, st in enumerate(kp.get("steps") or [], 1):
                    if isinstance(st, dict):
                        body.append(_para_xml(f"{st_i}. {st.get('title', '')}" + (f"：{st['desc']}" if st.get("desc") else "")))
                        _emit_code(st.get("code"))
                    else:
                        body.append(_para_xml(f"{st_i}. {st}"))
                for blk in kp.get("blocks") or []:
                    if not isinstance(blk, dict):
                        continue
                    bt = str(blk.get("type") or "").lower()
                    if bt == "code":
                        _emit_code(blk)
                    elif bt in ("text", "heading"):
                        body.append(_para_xml(_as_text(blk.get("content") or blk.get("text") or blk.get("title")), bold=(bt == "heading")))
                    elif bt == "table" and blk.get("headers"):
                        body.append(_word_table(blk["headers"], blk.get("rows", [])))
                _emit_code(kp.get("code"))
                if kp.get("formulas"):
                    body.append(_card_box([("公式与定量关系", True, "14532D")] + [(str(f), False, "1F2937") for f in kp["formulas"]]))
                if kp.get("fields"):
                    body.append(_word_table(["字段 / 参数", "位宽 / 类型", "精确含义"], [[x.get("name", ""), x.get("size_or_type", x.get("size", "")), x.get("meaning", "")] for x in kp["fields"]]))
                for tbl in kp.get("tables", []) or []:
                    if tbl.get("headers"):
                        body.append(_word_table(tbl["headers"], tbl.get("rows", [])))
                for oimg in kp.get("original_images", []) or []:
                    if isinstance(oimg, dict) and not is_dir_or_cover_slide(oimg) and oimg.get("file"):
                        body.append(img_para(oimg["file"], compact_orig_caption(oimg)))
                for aimg in kp.get("aux_figures", []) or []:
                    if isinstance(aimg, dict) and aimg.get("file"):
                        body.append(img_para(aimg["file"], str(aimg.get("caption") or "非原图")))
                if kp.get("pitfalls"):
                    body.append(_card_box([("易错点提醒", True, "DC2626")] + [(f"• {p}", False, "1F2937") for p in kp["pitfalls"]], bg_hex="FEF2F2", accent_hex="DC2626"))
                for i, iex in enumerate(kp.get("exercises", []) or [], 1):
                    if isinstance(iex, dict):
                        _emit_ex(iex, f"随堂练习 {i}", "随堂练习", "0284C7", "0369A1")
                _emit_refs(kp.get("exercise_refs"), "大纲点名 · 书本自查题")
            for i, sex in enumerate(sec.get("exercises", []) or [], 1):
                if isinstance(sex, dict):
                    _emit_ex(sex, f"随堂练习 {i}", "随堂练习", "0284C7", "0369A1")
        for i, ex in enumerate(list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or []), 1):
            if isinstance(ex, dict):
                _emit_ex(ex, f"模拟练习 {i}", "模拟练习", "14532D", "1D4ED8")

    return _write_docx_zip(out_path, "".join(body), title, media_files)


def write_uncertainties_docx(out_path: Path, uncertainties: Sequence[Dict[str, Any]], title: str) -> Path:
    rows = [[u.get("chapter", ""), u.get("location", ""), u.get("issue", ""), u.get("note", "")] for u in uncertainties] or [["全书", "全部章节", "无未决遗漏项", "全部分片校验通过"]]
    body = _para_xml(f"{title} — 待确认与遗漏清单", style="Title") + _para_xml(f"共记录 {len(uncertainties)} 条待确认项。") + _word_table(["所属章节", "位置 / 课件出处", "待确认问题", "核查说明"], rows)
    return _write_docx_zip(out_path, body, f"{title} 待确认清单")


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
            rels = {el.attrib.get("Id"): el.attrib.get("Target") for el in ET.fromstring(zf.read("word/_rels/document.xml.rels"))}
            doc_root = ET.fromstring(zf.read("word/document.xml"))
            r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
            wp_ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
            seen_ids: set[str] = set()
            for el in doc_root.iter():
                if el.tag == wp_ns and (did := el.attrib.get("id")):
                    if did in seen_ids:
                        errs.append(f"{docx_path.name}: 存在重复 wp:docPr id={did}")
                    seen_ids.add(did)
                if (emb := el.attrib.get(r_ns)) and (not rels.get(emb) or f"word/{rels[emb]}" not in names):
                    errs.append(f"{docx_path.name}: r:embed={emb} 指向缺失媒体")
            plain = "".join(doc_root.itertext())
            for label, pat in (MARKDOWN_FORBIDDEN_PATTERNS if "待确认" in docx_path.name else FORBIDDEN_PATTERNS):
                if pat.search(plain):
                    errs.append(f"{docx_path.name}: 正文命中禁用模式 [{label}]")
    return errs
