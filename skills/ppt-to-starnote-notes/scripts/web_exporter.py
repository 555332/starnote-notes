#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified HTML/CSS renderer for ppt-to-starnote-notes (v4 · PDF-First + Interactive Web).

Serves two synchronized roles with one cohesive, high-readability academic stylesheet:
7. 1. PDF-First Print Engine source (build_pdf_html):
   - Compact, breathable Portrait A4 layout (@page 16mm 14mm, study_guide academic forest-green style).
   - Rich inline emphasis: **bold**, ++amber underline++, ==red highlight==.
   - Teaching-rhythm exercises: inline kp.exercises right after a KP + consolidated
     chapter.exercises with automatic bidirectional KP <-> exercise internal links.
   - Full answer & explanation auto-expanded in PDF (distinguishing original PPT explanation
     + supplement vs AI-supplemented explanation).
   - Curated original images paired 2-up side-by-side; aux_figures & wide figures full-width.
   - Invisible [[TOC:token]] anchors for exact PyMuPDF native 2-level or 3-level /Outlines.
2. Offline Interactive Web Reader (export_web_reader):
   - Default standalone single-file Base64 WebP/JPEG HTML, or opt-in --external-assets external asset folder.
   - Left 2/3-level collapsible outline + ScrollSpy, '★ 只看重点', '📝 只看习题',
     '展开/隐藏全部答案', single-question toggle, '/' / 'Ctrl+K' live search,
     light/sepia/dark themes, A-/A+ font sizing, lightbox zoom, and localStorage state.
"""

from __future__ import annotations

import base64
import hashlib
import html
import io
import json
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from urllib.parse import quote, unquote

from PIL import Image

DIR_SLIDE_PAT = re.compile(
    r"(?:本章目录|章节目录|课程目录|内容目录|本节目录|PPT目录|课件目录|目录页|封面页|章封面|章节封面|标题页|课程封面|本章知识框架图?$)"
)
DIR_SLIDE_EXACT = {"目录", "封面", "提纲", "大纲", "本章提纲", "学习目录", "章节目录", "本章目录"}

_SAFE_INLINE_TAG_RE = re.compile(
    r"&lt;(/?(?:span(?:\s+class=(?:&quot;|&#x27;)(?:hl-red|hl-underline)(?:&quot;|&#x27;))?|strong|em|u|sub|sup|code))&gt;",
    re.I,
)
_RE_HL_RED = re.compile(r"(?<!=)==(?!\s)((?:(?!==)[^\n])+?)(?<!\s)==(?!=)")
_RE_HL_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+)")
_RE_BOLD = re.compile(r"(?<!\*)\*\*(?!\s)((?:(?!\*\*)[^\n])+?)(?<!\s)\*\*(?!\*)")
_RE_ANY_TAG = re.compile(r"<[^>]+>")

_RE_CODE_LANG_PLUS = re.compile(
    r"(?<![A-Za-z0-9_])(?:dev-c|vc|clang|notepad|c|g)\+\+(?!\+)",
    re.IGNORECASE,
)
_RE_PLUS_PAIR = re.compile(r"(?<!\+)\+\+(?!\+)")
_RE_POSTFIX_IDENT = re.compile(r"(?<![A-Za-z0-9_+])([A-Za-z_][A-Za-z0-9_]*)$")
_RE_POSTFIX_AFTER = re.compile(r"^(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_PREFIX_AFTER = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_UPPER_ACRONYM = re.compile(r"[A-Z]{2,}")
_RE_INC_PAIR_SEP = re.compile(r"^\s*(?:与|和|及|跟|或|vs\.?|/|、|,|，|\s)\s*$", re.IGNORECASE)


def _is_plausible_inc_var(ident: str) -> bool:
    return bool(ident) and not _RE_UPPER_ACRONYM.search(ident)


def _protect_code_plus_tokens(s: str) -> Tuple[str, List[str]]:
    tokens: List[str] = []

    def _stash(val: str) -> str:
        idx = len(tokens)
        tokens.append(val)
        return f"\uE000P{idx}\uE001"

    def _sub_lang_plus(m: re.Match[str]) -> str:
        start, end = m.start(), m.end()
        if start >= 2 and s[start - 2 : start] == "++" and (start == 2 or s[start - 3] != "+"):
            nl = s.find("\n", end)
            rest_line = s[end : (nl if nl != -1 else len(s))]
            if re.match(r"^[，。、；：！？,.;:!?）)\]》」]\s*\+\+\S", rest_line):
                return m.group(0)
            if not re.match(r"^(?!\s*\+\+)(?:(?!\+\+)[^\n])*?(?<!\s)\+\+(?!\+)", rest_line):
                return m.group(0)
        return _stash(m.group(0))

    s = _RE_CODE_LANG_PLUS.sub(_sub_lang_plus, s)

    out_lines: List[str] = []
    for line in s.split("\n"):
        if "++" not in line:
            out_lines.append(line)
            continue
        matches = list(_RE_PLUS_PAIR.finditer(line))
        if not matches:
            out_lines.append(line)
            continue

        def _postfix_ident(pos: int, end: int) -> Optional[str]:
            if not _RE_POSTFIX_AFTER.match(line[end:]):
                return None
            m_id = _RE_POSTFIX_IDENT.search(line[:pos])
            if not m_id:
                return None
            ident = m_id.group(1)
            return ident if _is_plausible_inc_var(ident) else None

        def _has_unambiguous_close(after_idx: int, pre_end_in_line: int) -> bool:
            for k in range(after_idx + 1, len(matches)):
                mp, me = matches[k].start(), matches[k].end()
                if mp > 0 and not line[mp - 1].isspace():
                    post_id = _postfix_ident(mp, me)
                    if not post_id:
                        return True
                    mid = line[pre_end_in_line : mp - len(post_id)]
                    if not _RE_INC_PAIR_SEP.match(mid):
                        return True
            return False

        def _has_any_close(after_idx: int) -> bool:
            for k in range(after_idx + 1, len(matches)):
                mp = matches[k].start()
                if mp > 0 and not line[mp - 1].isspace():
                    return True
            return False

        buf: List[str] = []
        last = 0
        in_ul = False
        for idx_m, m in enumerate(matches):
            pos, end = m.start(), m.end()
            before = line[:pos]
            after = line[end:]
            if in_ul:
                if pos > 0 and not line[pos - 1].isspace():
                    in_ul = False
                continue
            if _postfix_ident(pos, end):
                buf.append(line[last:pos])
                buf.append(_stash("++"))
                last = end
                continue
            is_pre_ctx = (pos == 0) or not (before[-1].isalnum() or before[-1] in "_+")
            m_pre = _RE_PREFIX_AFTER.match(after) if is_pre_ctx else None
            if m_pre and _is_plausible_inc_var(m_pre.group(1)) and not _has_unambiguous_close(idx_m, end + len(m_pre.group(1))):
                buf.append(line[last:pos])
                buf.append(_stash("++"))
                last = end
                continue
            if after and not after[0].isspace() and _has_any_close(idx_m):
                in_ul = True
        buf.append(line[last:])
        out_lines.append("".join(buf))
    return "\n".join(out_lines), tokens


def _restore_code_plus_tokens(s: str, tokens: List[str]) -> str:
    for idx, tok in enumerate(tokens):
        s = s.replace(f"\uE000P{idx}\uE001", tok)
    return s


def esc(text: Any) -> str:
    return html.escape(str(text if text is not None else ""), quote=True)


_RE_CODE_LAB_RED = re.compile(r"\[\[RED\]\](.*?)\[\[/RED\]\]", re.DOTALL)


def render_code_with_lab_highlights(c_raw: str, text_markers: Optional[bool] = None) -> Tuple[str, bool]:
    """Render code block text, escaping HTML and highlighting [[RED]]...[[/RED]] spans.

    When text_markers is True (or env STARNOTE_LAB_TEXT_MARKERS=1), also emits explicit
    plain-text boundary markers so AI tools like NotebookLM that strip PDF font colors
    can unambiguously identify student fill-in-the-blank code spans.
    """
    if text_markers is None:
        text_markers = os.environ.get("STARNOTE_LAB_TEXT_MARKERS", "").strip() == "1"
    parts: List[str] = []
    last = 0
    has_red = False
    for m in _RE_CODE_LAB_RED.finditer(c_raw):
        if m.start() > last:
            parts.append(esc(c_raw[last : m.start()].replace("[[RED]]", "").replace("[[/RED]]", "")))
        inner = m.group(1).replace("[[RED]]", "").replace("[[/RED]]", "")
        if text_markers:
            # Determine whether span is inline (surrounded by code on the same line) or full-line/multi-line
            line_start = c_raw.rfind("\n", 0, m.start()) + 1
            line_end = c_raw.find("\n", m.end())
            if line_end == -1:
                line_end = len(c_raw)
            before_on_line = c_raw[line_start : m.start()]
            after_on_line = c_raw[m.end() : line_end]
            is_inline = ("\n" not in inner) and (bool(before_on_line.strip()) or bool(after_on_line.strip()))
            if is_inline:
                parts.append(
                    f'<span class="code-lab-marker">【实验必填→</span>'
                    f'<span class="code-lab-fill">{esc(inner)}</span>'
                    f'<span class="code-lab-marker">←必填结束】</span>'
                )
            else:
                if before_on_line:
                    # Indentation sits before [[RED]]
                    indent = before_on_line
                    parts.append(
                        f'<span class="code-lab-marker">【实验必填-开始】</span>\n'
                        f'{esc(indent)}<span class="code-lab-fill">{esc(inner)}</span>\n'
                        f'{esc(indent)}<span class="code-lab-marker">【实验必填-结束】</span>'
                    )
                else:
                    # Indentation sits inside [[RED]] (or 0 indent)
                    m_lead = re.match(r"[ \t]*", inner)
                    indent = m_lead.group(0) if m_lead else ""
                    parts.append(
                        f'{esc(indent)}<span class="code-lab-marker">【实验必填-开始】</span>\n'
                        f'<span class="code-lab-fill">{esc(inner)}</span>\n'
                        f'{esc(indent)}<span class="code-lab-marker">【实验必填-结束】</span>'
                    )
        else:
            parts.append(f'<span class="code-lab-fill">{esc(inner)}</span>')
        has_red = True
        last = m.end()
    if last < len(c_raw):
        parts.append(esc(c_raw[last:].replace("[[RED]]", "").replace("[[/RED]]", "")))
    return "".join(parts), has_red


def strip_rich_markup(text: Any) -> str:
    """Strip inline emphasis markers and safe HTML tags for plain-text titles/outlines."""
    s = str(text if text is not None else "")
    s = _RE_ANY_TAG.sub("", s)
    s, plus_tokens = _protect_code_plus_tokens(s)
    for _ in range(3):
        ns = _RE_HL_RED.sub(r"\1", s)
        ns = _RE_HL_UL.sub(r"\1", ns)
        ns = _RE_BOLD.sub(r"\1", ns)
        if ns == s:
            break
        s = ns
    s = _restore_code_plus_tokens(s, plus_tokens)
    return s.strip()


_RE_CHAPTER_PREFIX = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\s*[:：\-—·.\s]*",
    re.IGNORECASE,
)


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    """Format '第X章 标题' while stripping any redundant leading chapter prefix."""
    orig_clean = strip_rich_markup(chapter_title)
    stripped = _RE_CHAPTER_PREFIX.sub("", orig_clean).strip()
    clean = stripped or orig_clean
    return f"第{chapter_num}章 {clean}"


def render_rich_inline(text: Any, preserve_br: bool = True) -> str:
    """Escape text, restore whitelisted inline tags, and render **bold**, ++underline++, ==red==."""
    s = esc(text)

    def _restore(m: re.Match[str]) -> str:
        inner = m.group(1).replace("&quot;", '"').replace("&#x27;", "'")
        if inner.lower() == "u":
            return '<span class="hl-underline">'
        if inner.lower() == "/u":
            return "</span>"
        return f"<{inner}>"

    s = _SAFE_INLINE_TAG_RE.sub(_restore, s)
    s, plus_tokens = _protect_code_plus_tokens(s)
    # Apply in order so nested emphasis like **++核心++** or ==**重点**== renders cleanly
    s = _RE_HL_RED.sub(r'<span class="hl-red">\1</span>', s)
    s = _RE_HL_UL.sub(r'<span class="hl-underline">\1</span>', s)
    s = _RE_BOLD.sub(r"<strong>\1</strong>", s)
    s = _restore_code_plus_tokens(s, plus_tokens)
    if preserve_br:
        s = s.replace("\n", "<br>")
    return s


def esc_br(text: Any) -> str:
    return render_rich_inline(text, preserve_br=True)


_RE_BLOCK_BULLET = re.compile(r"^\s*(?:[-•·]|(?<!\*)\*(?!\*))\s+(.+)$")
_RE_BLOCK_NUM = re.compile(r"^\s*(\d+)[\.、]\s+(.+)$")
_RE_BLOCK_SUBNUM = re.compile(r"^\s*([（(]\d+[)）]|[①②③④⑤⑥⑦⑧⑨⑩])\s*(.+)$")


def render_rich_block(value: Any) -> str:
    """Render str or list[str] into structured HTML paragraphs and lists."""
    if value is None:
        return ""
    if isinstance(value, list):
        items = [str(x) for x in value if str(x if x is not None else "").strip()]
        if not items:
            return ""
        if len(items) == 1 and "\n" not in items[0]:
            return f'<p class="body-p">{render_rich_inline(items[0].strip())}</p>'
        lis = []
        for it in items:
            cleaned = re.sub(r"^\s*(?:[-•·]|(?<!\*)\*(?!\*))\s+", "", it.strip())
            lis.append(f"<li>{render_rich_inline(cleaned)}</li>")
        return f'<ul class="kp-list">{"".join(lis)}</ul>'

    raw = str(value).replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return ""

    lines = raw.split("\n")
    out: List[str] = []
    i = 0
    n = len(lines)
    has_prev_block = False

    while i < n:
        ln = lines[i]
        if not ln.strip():
            i += 1
            continue

        m_bul = _RE_BLOCK_BULLET.match(ln)
        if m_bul:
            lis: List[str] = []
            while i < n:
                mb = _RE_BLOCK_BULLET.match(lines[i])
                if not mb:
                    break
                lis.append(f"<li>{render_rich_inline(mb.group(1).strip())}</li>")
                i += 1
            out.append(f'<ul class="kp-list">{"".join(lis)}</ul>')
            has_prev_block = True
            continue

        m_num = _RE_BLOCK_NUM.match(ln)
        if m_num:
            j = i
            num_items: List[Tuple[int, str]] = []
            while j < n:
                mn = _RE_BLOCK_NUM.match(lines[j])
                if not mn:
                    break
                num_items.append((int(mn.group(1)), mn.group(2).strip()))
                j += 1
            if len(num_items) >= 2 or has_prev_block:
                start_num = num_items[0][0]
                start_attr = f' start="{start_num}"' if start_num != 1 else ""
                lis = [f"<li>{render_rich_inline(txt)}</li>" for _, txt in num_items]
                out.append(f'<ol class="kp-olist"{start_attr}>{"".join(lis)}</ol>')
                i = j
                has_prev_block = True
                continue
            else:
                out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
                i += 1
                has_prev_block = True
                continue

        m_sub = _RE_BLOCK_SUBNUM.match(ln)
        if m_sub:
            j = i
            sub_items: List[Tuple[str, str]] = []
            while j < n:
                ms = _RE_BLOCK_SUBNUM.match(lines[j])
                if not ms:
                    break
                sub_items.append((ms.group(1), ms.group(2).strip()))
                j += 1
            if len(sub_items) >= 2:
                lis = [
                    f'<li><span class="sub-idx">{esc(marker)}</span> {render_rich_inline(txt)}</li>'
                    for marker, txt in sub_items
                ]
                out.append(f'<ul class="kp-plain-list">{"".join(lis)}</ul>')
                i = j
                has_prev_block = True
                continue
            else:
                out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
                i += 1
                has_prev_block = True
                continue

        out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
        i += 1
        has_prev_block = True

    return "".join(out)


def slug(text: str) -> str:
    s = re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "-", str(text)).strip("-")
    return s or "sec"


def anchor_div(token: str) -> str:
    return f'<div class="pdf-anchor" aria-hidden="true">[[TOC:{esc(token)}]]</div>'


def is_dir_or_cover_slide(oimg: Dict[str, Any]) -> bool:
    if bool(oimg.get("is_dir_slide")):
        return True
    cap = str(oimg.get("caption", "") or "").strip()
    if not cap:
        return False
    if cap in DIR_SLIDE_EXACT:
        return True
    return bool(DIR_SLIDE_PAT.search(cap))


def compact_orig_caption(oimg: Dict[str, Any]) -> str:
    cap = strip_rich_markup(oimg.get("caption", "") or "")
    src = str(oimg.get("source", "") or "").strip()
    if cap and src and src not in cap:
        return f"原图：{cap}（{src}）"
    return f"原图：{cap or src or '课件图示'}"


def format_slides_pill(slides: Any) -> str:
    if not slides or not isinstance(slides, list):
        return ""
    nums = sorted({int(x) for x in slides if isinstance(x, int) and x > 0})
    if not nums:
        return ""
    ranges: List[str] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"P{start}" if start == prev else f"P{start}–P{prev}")
            start = prev = n
    ranges.append(f"P{start}" if start == prev else f"P{start}–P{prev}")
    return f'<span class="badge badge-src">{", ".join(ranges)}</span>'


def format_source_pill(ppt_source: Any, slides: Any) -> str:
    """Prefer human-readable original PPT source (e.g. 'L4-2 P4–P10') over bare slide numbers."""
    src = str(ppt_source or "").strip()
    if src:
        return f'<span class="badge badge-src">{esc(src)}</span>'
    return format_slides_pill(slides)


def _supports_webp() -> bool:
    try:
        from PIL import features

        return bool(features.check("webp"))
    except Exception:
        return False


def _collect_needed_images(chapters: Sequence[Dict[str, Any]]) -> Dict[str, bool]:
    """Return map of workspace-relative image path -> is_aux across all KPs & exercises."""
    needed: Dict[str, bool] = {}

    def _scan_ex_list(ex_list: Any) -> None:
        for ex in ex_list or []:
            if not isinstance(ex, dict):
                continue
            for fig in ex.get("figures", []) or []:
                if not isinstance(fig, dict):
                    continue
                rel = str(fig.get("file", "") or "").replace("\\", "/").strip()
                if rel:
                    is_aux = bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", ""))
                    needed[rel] = needed.get(rel, False) or is_aux

    for ch in chapters:
        for sec in ch.get("sections", []) or []:
            for kp in sec.get("knowledge_points", []) or []:
                for oimg in kp.get("original_images", []) or []:
                    if is_dir_or_cover_slide(oimg):
                        continue
                    rel = str(oimg.get("file", "") or "").replace("\\", "/").strip()
                    if rel:
                        needed[rel] = needed.get(rel, False)
                for aimg in kp.get("aux_figures", []) or []:
                    rel = str(aimg.get("file", "") or "").replace("\\", "/").strip()
                    if rel:
                        needed[rel] = True
                _scan_ex_list(kp.get("exercises"))
            _scan_ex_list(sec.get("exercises"))
        _scan_ex_list(ch.get("mock_exercises"))
        _scan_ex_list(ch.get("exercises"))
    return needed


def _encode_image_bytes(
    src_full: Path,
    max_w: int,
    quality: int,
    prefer_webp: bool,
) -> Tuple[bytes, str, int, int]:
    """Return (encoded_bytes, ext_without_dot, orig_w, orig_h)."""
    with Image.open(src_full) as im:
        orig_w, orig_h = im.size
        work = im
        if work.width > max_w:
            new_h = max(1, int(round(work.height * max_w / work.width)))
            work = work.resize((max_w, new_h), Image.Resampling.LANCZOS)

        buf = io.BytesIO()
        if prefer_webp:
            try:
                if work.mode == "P":
                    work = work.convert("RGBA")
                elif work.mode not in ("RGB", "RGBA"):
                    work = work.convert("RGB")
                work.save(buf, "WEBP", quality=quality, method=4)
                return buf.getvalue(), "webp", orig_w, orig_h
            except Exception:
                buf = io.BytesIO()

        if work.mode in ("RGBA", "LA", "P"):
            rgba = work.convert("RGBA")
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[3])
            work = bg
        elif work.mode != "RGB":
            work = work.convert("RGB")
        work.save(buf, "JPEG", quality=quality, optimize=True, subsampling=0)
        return buf.getvalue(), "jpg", orig_w, orig_h


def export_web_images(
    chapters: Sequence[Dict[str, Any]],
    workspace: Path,
    res_dir: Optional[Path],
    res_folder_name: str,
    single_file: bool = False,
    for_pdf: bool = False,
    pdf_img_max_w: Optional[int] = None,
    pdf_img_quality: Optional[int] = None,
) -> Tuple[Dict[str, Dict[str, Any]], List[str]]:
    """
    Prepare images for Web or PDF HTML:
    - Web external (default): WebP/JPEG into <res_dir>/imgs/ with relative paths.
    - Web single_file=True: Base64 data URIs embedded directly in HTML.
    - for_pdf=True: High-clarity compressed JPEG into <res_dir>/imgs/ with file:// URIs
      (keeps PDF razor-sharp while slashing file size vs uncompressed PNG).
    """
    needed = _collect_needed_images(chapters)
    use_webp = (not for_pdf) and _supports_webp()
    img_meta: Dict[str, Dict[str, Any]] = {}
    missing: List[str] = []
    total_bytes = 0
    exported_new = 0

    out_img_dir: Optional[Path] = None
    if not single_file:
        assert res_dir is not None
        out_img_dir = res_dir / "imgs"
        out_img_dir.mkdir(parents=True, exist_ok=True)

    for idx, (rel_path, is_aux) in enumerate(sorted(needed.items()), 1):
        src_full = workspace / rel_path
        if not src_full.exists() or not src_full.is_file():
            missing.append(rel_path)
            continue

        if for_pdf:
            if pdf_img_max_w is not None and pdf_img_max_w > 0:
                max_w = max(pdf_img_max_w, 1200) if is_aux else pdf_img_max_w
            else:
                max_w = 1600 if is_aux else 1300
            if pdf_img_quality is not None and pdf_img_quality > 0:
                quality = max(pdf_img_quality, 80) if is_aux else pdf_img_quality
            else:
                quality = 88 if is_aux else 84
        else:
            max_w = 1500 if is_aux else 1100
            quality = 85 if is_aux else 80

        if single_file:
            data, ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            mime = "image/webp" if ext == "webp" else "image/jpeg"
            b64 = base64.b64encode(data).decode("ascii")
            total_bytes += len(data)
            exported_new += 1
            img_meta[rel_path] = {
                "src": f"data:{mime};base64,{b64}",
                "raw_rel": rel_path,
                "w": orig_w,
                "h": orig_h,
                "out_file": None,
            }
            continue

        assert out_img_dir is not None
        hash_src = (
            f"{rel_path}|w={max_w}|q={quality}"
            if (for_pdf and ((pdf_img_max_w is not None and pdf_img_max_w > 0) or (pdf_img_quality is not None and pdf_img_quality > 0)))
            else rel_path
        )
        short_hash = hashlib.md5(hash_src.encode("utf-8")).hexdigest()[:8]
        safe_stem = re.sub(r"[^0-9a-zA-Z_-]+", "_", src_full.stem).strip("_")[:28] or f"fig{idx:03d}"
        ext = "webp" if use_webp else "jpg"
        out_name = f"{safe_stem}_{short_hash}.{ext}"
        out_full = out_img_dir / out_name
        src_mtime = src_full.stat().st_mtime

        with Image.open(src_full) as im0:
            orig_w, orig_h = im0.size

        is_fresh = out_full.exists() and out_full.stat().st_size > 0 and out_full.stat().st_mtime >= src_mtime
        if not is_fresh:
            data, actual_ext, orig_w, orig_h = _encode_image_bytes(src_full, max_w, quality, prefer_webp=use_webp)
            if actual_ext != ext:
                use_webp = False
                ext = actual_ext
                out_name = f"{safe_stem}_{short_hash}.{ext}"
                out_full = out_img_dir / out_name
            out_full.write_bytes(data)
            exported_new += 1

        total_bytes += out_full.stat().st_size
        web_src = (
            out_full.resolve().as_uri()
            if for_pdf
            else f"./{quote(res_folder_name, safe='')}/imgs/{quote(out_name, safe='')}"
        )
        img_meta[rel_path] = {
            "src": web_src,
            "raw_rel": f"{res_folder_name}/imgs/{out_name}",
            "w": orig_w,
            "h": orig_h,
            "out_file": out_full,
        }

    mode_lbl = "PDF-IMG" if for_pdf else ("WEB-SINGLE" if single_file else "WEB-IMG")
    fmt_lbl = "WEBP" if use_webp else "JPEG"
    print(
        f"[{mode_lbl}] 已就绪 {len(img_meta)} 张图片（格式={fmt_lbl}，新转换={exported_new}，"
        f"总计={total_bytes / 1024 / 1024:.2f} MB）"
    )
    return img_meta, missing


def render_table_html(headers: Sequence[Any], rows: Sequence[Sequence[Any]]) -> str:
    if not headers and not rows:
        return ""
    parts = ['<div class="table-wrap"><table>']
    if headers:
        parts.append("<thead><tr>" + "".join(f"<th>{render_rich_inline(h, preserve_br=False)}</th>" for h in headers) + "</tr></thead>")
    parts.append("<tbody>")
    n_cols = len(headers) if headers else (max((len(r) for r in rows), default=0))
    for r in rows:
        cells = []
        for ci in range(n_cols):
            val = r[ci] if ci < len(r) else ""
            cells.append(f"<td>{render_rich_inline(val)}</td>")
        parts.append("<tr>" + "".join(cells) + "</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def render_figure_card(
    web_src: str,
    caption: str,
    is_aux: bool = False,
    cls_extra: str = "",
) -> str:
    aux_lbl = "辅助理解图" if is_aux else ""
    aux_badge = '<span class="aux-tag">辅助理解图</span>' if is_aux else ""
    cap_plain = strip_rich_markup(caption)
    cap_e = esc(cap_plain)
    cls = "fig-card" + (f" {cls_extra}" if cls_extra else "")
    return (
        f'<figure class="{cls}">'
        f'<img src="{esc(web_src)}" alt="{cap_e}" loading="lazy" decoding="async" '
        f'data-cap="{cap_e}" data-aux="{esc(aux_lbl)}">'
        f'<figcaption class="fig-cap">{aux_badge}{cap_e}</figcaption>'
        f"</figure>"
    )


def render_image_list_html(
    orig_imgs: Sequence[Dict[str, Any]],
    aux_imgs: Sequence[Dict[str, Any]],
    img_meta: Dict[str, Dict[str, Any]],
) -> str:
    parts: List[str] = []
    normal_buf: List[Tuple[str, str, float]] = []

    def flush_normal() -> None:
        nonlocal normal_buf
        if not normal_buf:
            return
        idx = 0
        while idx + 1 < len(normal_buf):
            s1, c1, _ = normal_buf[idx]
            s2, c2, _ = normal_buf[idx + 1]
            parts.append(
                '<div class="fig-row fig-grid-2">'
                + render_figure_card(s1, c1, is_aux=False)
                + render_figure_card(s2, c2, is_aux=False)
                + "</div>"
            )
            idx += 2
        if idx < len(normal_buf):
            s1, c1, r1 = normal_buf[idx]
            cls_single = "fig-single-compact" if r1 <= 1.35 else "fig-single-normal"
            parts.append(
                '<div class="fig-row">'
                + render_figure_card(s1, c1, is_aux=False, cls_extra=cls_single)
                + "</div>"
            )
        normal_buf = []

    for oimg in orig_imgs or []:
        if is_dir_or_cover_slide(oimg):
            continue
        rel = str(oimg.get("file", "") or "").replace("\\", "/").strip()
        meta = img_meta.get(rel)
        if not meta:
            continue
        cap = compact_orig_caption(oimg)
        ratio = meta["w"] / max(1.0, float(meta["h"]))
        force_full = str(oimg.get("layout", "") or "").strip().lower() == "full"
        if ratio > 2.3 or force_full:
            flush_normal()
            parts.append(
                '<div class="fig-row">'
                + render_figure_card(meta["src"], cap, is_aux=False, cls_extra="fig-full")
                + "</div>"
            )
        else:
            normal_buf.append((meta["src"], cap, ratio))

    flush_normal()

    for aimg in aux_imgs or []:
        rel = str(aimg.get("file", "") or "").replace("\\", "/").strip()
        meta = img_meta.get(rel)
        if not meta:
            continue
        cap = strip_rich_markup(aimg.get("caption", "非原图｜辅助理解图") or "")
        if aimg.get("legend") and len(str(aimg["legend"])) <= 60:
            cap = f"{cap}（{strip_rich_markup(aimg['legend'])}）"
        parts.append(
            '<div class="fig-row">'
            + render_figure_card(meta["src"], cap, is_aux=True, cls_extra="fig-full is-aux")
            + "</div>"
        )

    return "\n".join(parts)


def render_kp_images_html(
    kp: Dict[str, Any],
    img_meta: Dict[str, Dict[str, Any]],
) -> str:
    return render_image_list_html(
        kp.get("original_images", []) or [],
        kp.get("aux_figures", []) or [],
        img_meta,
    )


def _norm_img_anchor(img: Dict[str, Any], kp: Dict[str, Any]) -> str:
    raw = str(img.get("after") or img.get("anchor") or img.get("position") or "").strip().lower()
    if not raw or raw in ("default", "auto", "inline"):
        return "_default"
    return raw


def _bucket_kp_images(
    kp: Dict[str, Any],
) -> Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]]:
    """Group KP original_images and aux_figures by their normalized `after` anchor."""
    buckets: Dict[str, Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
    for oimg in kp.get("original_images", []) or []:
        if not isinstance(oimg, dict) or is_dir_or_cover_slide(oimg):
            continue
        key = _norm_img_anchor(oimg, kp)
        buckets.setdefault(key, ([], []))[0].append(oimg)
    for aimg in kp.get("aux_figures", []) or []:
        if not isinstance(aimg, dict):
            continue
        key = _norm_img_anchor(aimg, kp)
        buckets.setdefault(key, ([], []))[1].append(aimg)
    return buckets


def render_exercise_refs_html(
    refs: Sequence[Any],
    heading: str = "大纲点名 · 书本自查题（原题见教材，自行翻书）",
    is_chapter: bool = False,
    crumb: str = "",
) -> str:
    items_html: List[str] = []
    for item in refs or []:
        if isinstance(item, str):
            title = item.strip()
            source = ""
            note = ""
        elif isinstance(item, dict):
            title = str(item.get("title") or item.get("number") or "").strip()
            source = str(item.get("source") or "").strip()
            note = str(item.get("syllabus_note") or item.get("note") or "").strip()
        else:
            continue
        if not title:
            continue
        src_html = f'<span class="ex-ref-src">{esc(source)}</span>' if source else ""
        note_html = f'<span class="ex-ref-note">{render_rich_inline(note, preserve_br=False)}</span>' if note else ""
        items_html.append(
            f'<li class="ex-ref-item">'
            f'<span class="ex-ref-title">{render_rich_inline(title, preserve_br=False)}</span>'
            f"{src_html}{note_html}"
            f"</li>"
        )
    if not items_html:
        return ""
    cls = "ex-ref-box ex-ref-chapter" if is_chapter else "ex-ref-box"
    if crumb:
        cls += " search-unit"
    search_attrs = f' data-title="{esc(heading)}" data-crumb="{esc(crumb)}"' if crumb else ""
    return (
        f'<div class="{cls}"{search_attrs}>'
        f'<div class="ex-ref-head">📖 {esc(heading)}</div>'
        f'<ul class="ex-ref-list">{"".join(items_html)}</ul>'
        f"</div>"
    )


def render_exercise_card_html(
    ex: Dict[str, Any],
    dom_id: str,
    default_num: str,
    img_meta: Dict[str, Dict[str, Any]],
    kp_link_badges: str = "",
    is_inline: bool = False,
    crumb: str = "",
) -> str:
    if ex.get("ref_only"):
        return render_exercise_refs_html(
            [ex],
            heading="大纲点名 · 书本自查题（原题见教材，自行翻书）",
            is_chapter=False,
            crumb=crumb,
        )
    num_lbl = str(ex.get("number") or default_num).strip()
    q_type = str(ex.get("type") or ("随堂练习" if is_inline else "模拟练习")).strip()
    syl_badge = '<span class="badge badge-core">★ 大纲点名</span>' if ex.get("syllabus_named") else ""
    slides_pill = format_source_pill(ex.get("ppt_source"), ex.get("source_slides"))

    stem_txt = ex.get("stem") or ex.get("question") or ""
    stem_html = render_rich_inline(stem_txt)

    opts = ex.get("options") or []
    opts_html = (
        '<ul class="q-options">'
        + "".join(f"<li>{render_rich_inline(o)}</li>" for o in opts)
        + "</ul>"
    ) if opts else ""

    # Only embed figures when the exercise actually has visual figures
    orig_figs = []
    aux_figs = []
    for fig in ex.get("figures", []) or []:
        if not isinstance(fig, dict):
            continue
        if bool(fig.get("is_aux")) or "非原图" in str(fig.get("caption", "")):
            aux_figs.append(fig)
        else:
            orig_figs.append(fig)

    # Single compact figure sits beside MCQ stem/options when options exist;
    # Q&A/calculation stems without options or multi/wide figures render centered below
    side_fig_html = ""
    below_figs_html = ""
    all_valid_figs = [
        (f, False) for f in orig_figs if str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta
    ] + [
        (f, True) for f in aux_figs if str(f.get("file", "") or "").replace("\\", "/").strip() in img_meta
    ]
    if opts and len(all_valid_figs) == 1:
        f_obj, f_is_aux = all_valid_figs[0]
        f_rel = str(f_obj.get("file", "") or "").replace("\\", "/").strip()
        f_meta = img_meta[f_rel]
        f_ratio = f_meta["w"] / max(1.0, float(f_meta["h"]))
        if f_ratio <= 1.75:
            f_cap = strip_rich_markup(f_obj.get("caption", "") or "题干配图")
            side_fig_html = '<div class="q-side-fig">' + render_figure_card(f_meta["src"], f_cap, is_aux=f_is_aux, cls_extra="q-fig-card") + "</div>"
        else:
            below_figs_html = render_image_list_html(orig_figs, aux_figs, img_meta)
    elif all_valid_figs:
        below_figs_html = render_image_list_html(orig_figs, aux_figs, img_meta)

    ans_html = render_rich_inline(ex.get("answer", ""))
    ppt_expl = str(ex.get("ppt_explanation", "") or "").strip()
    base_expl = str(ex.get("explanation", "") or "").strip()
    supp_expl = str(ex.get("supplement_explanation", "") or "").strip()
    is_ai = bool(ex.get("ai_supplemented"))

    expl_rows: List[str] = []
    if ppt_expl:
        expl_rows.append(
            f'<div class="ans-row"><span class="ans-label">【原课件解析】</span>{render_rich_inline(ppt_expl)}</div>'
        )
        if supp_expl:
            expl_rows.append(
                f'<div class="ans-row"><span class="sup-badge">【补充解析】</span>{render_rich_inline(supp_expl)}</div>'
            )
    elif base_expl:
        badge = '<span class="ai-badge">【AI补充解析】</span>' if is_ai else ""
        expl_rows.append(
            f'<div class="ans-row"><span class="ans-label">【解析】</span>{badge}{render_rich_inline(base_expl)}</div>'
        )
        if supp_expl:
            expl_rows.append(
                f'<div class="ans-row"><span class="sup-badge">【补充解析】</span>{render_rich_inline(supp_expl)}</div>'
            )
    elif supp_expl:
        badge = '<span class="ai-badge">【AI补充解析】</span>' if is_ai else '<span class="sup-badge">【补充解析】</span>'
        expl_rows.append(f'<div class="ans-row">{badge}{render_rich_inline(supp_expl)}</div>')

    inline_cls = " q-inline" if is_inline else ""
    title_plain = f"{num_lbl} {strip_rich_markup(stem_txt)[:36]}"
    q_body_inner = f'<div class="q-stem">{stem_html}</div>{opts_html}'
    if side_fig_html:
        q_body_html = f'<div class="q-body-split"><div class="q-body-main">{q_body_inner}</div>{side_fig_html}</div>'
    else:
        q_body_html = f"{q_body_inner}{below_figs_html}"
    return (
        f'<div class="question-card{inline_cls} search-unit" id="{esc(dom_id)}" '
        f'data-title="{esc(title_plain)}" data-crumb="{esc(crumb)}">'
        f'<div class="question-head">'
        f'<div class="q-badges">'
        f'<span class="q-num">{esc(num_lbl)}</span>'
        f'<span class="q-type">{esc(q_type)}</span>'
        f"{syl_badge}{slides_pill}{kp_link_badges}"
        f"</div>"
        f'<button type="button" class="toggle-answer-btn no-print">查看参考答案与解析</button>'
        f"</div>"
        f"{q_body_html}"
        f'<div class="answer-panel">'
        f'<div class="ans-row"><span class="ans-label">【参考答案】</span>{ans_html}</div>'
        f'{"".join(expl_rows)}'
        f"</div></div>"
    )


def _build_appendix_html(
    appendix: Dict[str, Any],
    sec_id_map: Dict[str, str],
    outline_spec: List[Dict[str, Any]],
    outline_depth: str,
    kp_id_flat_map: Optional[Dict[str, str]] = None,
    for_pdf: bool = False,
    page_map: Optional[Dict[str, int]] = None,
) -> Tuple[str, Optional[Dict[str, Any]], int]:
    if not isinstance(appendix, dict):
        return "", None, 0
    has_any = any(appendix.get(k) for k in ("syllabus_outline", "checklist", "comparisons", "commands", "terms"))
    if not has_any:
        return "", None, 0

    kp_map = kp_id_flat_map or {}
    app_title = strip_rich_markup(appendix.get("title") or "复习大纲考前速查专题")
    toc_node: Dict[str, Any] = {"id": "sec-appendix", "title": f"★ {app_title}", "core": True, "children": []}
    outline_spec.append({"level": 1, "title": f"★ {app_title}", "token": "sec-appendix", "match": app_title})

    parts: List[str] = [
        '<section id="sec-appendix" class="chapter-block" data-toc-id="sec-appendix" data-has-ex="0">',
        anchor_div("sec-appendix"),
        f'<h1 class="ch-title">★ {esc(app_title)}</h1>',
    ]
    if appendix.get("intro"):
        parts.append(f'<div class="syl-intro">{render_rich_inline(appendix["intro"])}</div>')

    syllabus_outline = appendix.get("syllabus_outline") or []
    if syllabus_outline:
        outline_spec.append({
            "level": 2,
            "title": "★ 复习大纲正文与页码索引",
            "token": "app-syllabus",
            "match": "复习大纲正文与页码索引",
        })
        parts.append(
            '<div class="sec-block" id="app-syllabus" data-toc-id="app-syllabus" data-core="1" data-has-core-kp="1">'
            + anchor_div("app-syllabus")
            + '<h2 class="sum-sec">复习大纲正文与页码索引</h2>'
        )
        for ch_idx_s, ch_grp in enumerate(syllabus_outline, 1):
            if not isinstance(ch_grp, dict):
                continue
            ch_head = strip_rich_markup(ch_grp.get("chapter") or f"第 {ch_idx_s} 章")
            items = ch_grp.get("items") or []
            if not items:
                continue
            row_htmls: List[str] = []
            for it in items:
                if not isinstance(it, dict):
                    continue
                num_str = str(it.get("num", "") or "").strip()
                txt_str = str(it.get("text", "") or "").strip()
                targets = it.get("targets") or []
                chips: List[str] = []
                for tgt in targets:
                    if not isinstance(tgt, dict):
                        continue
                    ref = str(tgt.get("ref", "") or "").strip()
                    lbl = str(tgt.get("label", ref) or ref).strip()
                    dom_id = kp_map.get(ref) or sec_id_map.get(ref) or ""
                    if not dom_id:
                        chips.append(f'<span class="syl-pg-missing">{esc(lbl)}</span>')
                        continue
                    if for_pdf:
                        pg_lbl = f"P.[[PG:{dom_id}]] {lbl}"
                    elif page_map and dom_id in page_map:
                        pg_lbl = f"P.{page_map[dom_id]} {lbl}"
                    else:
                        pg_lbl = f"{lbl}"
                    chips.append(
                        f'<a class="jump-link syl-pg-link" href="#{esc(dom_id)}">{esc(pg_lbl)} →</a>'
                    )
                jump_cell = '<div class="syl-links">' + "".join(chips) + "</div>" if chips else "—"
                row_htmls.append(
                    f"<tr>"
                    f'<td class="syl-col-num">{esc(num_str)}</td>'
                    f'<td class="syl-col-txt">{render_rich_inline(txt_str)}</td>'
                    f'<td class="syl-col-jump">{jump_cell}</td>'
                    f"</tr>"
                )
            if row_htmls:
                parts.append(
                    f'<div class="search-unit" data-title="{esc(ch_head)}" data-crumb="{esc(app_title)}">'
                    + f'<h3 class="sub-title">{esc(ch_head)}</h3>'
                    + '<div class="table-wrap syl-outline-wrap"><table class="syl-outline-tbl">'
                    + '<thead><tr><th class="syl-th-num">序号</th><th>大纲考点内容</th><th class="syl-th-jump">页码与快速跳转</th></tr></thead>'
                    + "<tbody>"
                    + "".join(row_htmls)
                    + "</tbody></table></div></div>"
                )
        parts.append("</div>")
        toc_node["children"].append({
            "id": "app-syllabus",
            "title": "★ 复习大纲正文与页码索引",
            "core": True,
            "children": [],
        })

    chk_count = 0
    checklist = appendix.get("checklist") or []
    if checklist:
        chk_rows: List[str] = []
        for idx, it in enumerate(checklist, 1):
            if not isinstance(it, dict):
                continue
            chk_id = str(it.get("id") or f"chk-{idx:02d}")
            ch_lbl = str(it.get("chapter", "") or "")
            item_lbl = str(it.get("item", it.get("label", "")) or "")
            pts = str(it.get("points", it.get("desc", "")) or "")
            tsec = str(it.get("target_sec", "") or "").strip()
            dom_sid = sec_id_map.get(tsec, "")
            jump_html = (
                f'<a class="jump-link" href="#{esc(dom_sid)}">定位 {esc(tsec)} →</a>'
                if dom_sid
                else (esc(tsec) if tsec else "—")
            )
            chk_rows.append(
                f'<tr class="chk-row" data-chk-id="{esc(chk_id)}">'
                f'<td class="no-print" style="text-align:center;"><input type="checkbox" class="ex-chk" data-chk-id="{esc(chk_id)}"></td>'
                f'<td class="print-only" style="text-align:center;">□</td>'
                f"<td>{esc(ch_lbl)}</td>"
                f'<td><span class="ex">{esc(item_lbl)}</span></td>'
                f"<td>{render_rich_inline(pts)}</td>"
                f"<td>{jump_html}</td>"
                f"</tr>"
            )
            chk_count += 1
        if chk_rows:
            outline_spec.append({"level": 2, "title": "★ 考前点名习题打卡表", "token": "app-checklist", "match": "考前点名习题与实验打卡表"})
            parts.append(
                '<div class="sec-block" id="app-checklist" data-toc-id="app-checklist" data-core="1" data-has-core-kp="1">'
                + anchor_div("app-checklist")
                + '<div class="sum-head-bar"><h2 class="sum-sec" style="margin:0;">考前点名习题与实验打卡表</h2>'
                + f'<span class="chk-progress no-print" id="chkProgress">已打卡 0 / {chk_count}</span></div>'
                + '<div class="search-unit" data-title="考前点名习题与实验打卡表" data-crumb="' + esc(app_title) + '">'
                + '<div class="table-wrap"><table>'
                + '<thead><tr><th class="no-print" style="width:46px;text-align:center;">打卡</th><th class="print-only" style="width:38px;text-align:center;">打卡</th><th style="width:68px;">章节</th><th style="width:140px;">点名习题 / 实验</th><th>核心考点与答题关键</th><th style="width:92px;">跳转</th></tr></thead>'
                + "<tbody>"
                + "".join(chk_rows)
                + "</tbody></table></div></div></div>"
            )
            toc_node["children"].append({"id": "app-checklist", "title": "★ 考前点名习题打卡表", "core": True, "children": []})

    comparisons = appendix.get("comparisons") or []
    if comparisons:
        cmp_kids: List[Dict[str, Any]] = []
        outline_spec.append({"level": 2, "title": "★ 横向归纳比较", "token": "app-comparisons", "match": "横向归纳比较详解"})
        parts.append('<div class="sec-block" id="app-comparisons" data-toc-id="app-comparisons" data-core="1" data-has-core-kp="1">')
        parts.append(anchor_div("app-comparisons"))
        parts.append('<h2 class="sum-sec">横向归纳比较详解</h2>')
        for idx, comp in enumerate(comparisons, 1):
            if not isinstance(comp, dict):
                continue
            ctitle = strip_rich_markup(comp.get("title") or f"横向对比 {idx}")
            cid = f"app-cmp-{idx}"
            cmp_kids.append({"id": cid, "title": ctitle, "core": True})
            if outline_depth != "2":
                outline_spec.append({"level": 3, "title": ctitle, "token": cid, "match": ctitle})
            parts.append(
                f'<div class="search-unit" id="{cid}" data-toc-id="{cid}" data-title="{esc(ctitle)}" data-crumb="{esc(app_title)}">'
                + (anchor_div(cid) if outline_depth != "2" else "")
                + f'<h3 class="sub-title">{esc(ctitle)}</h3>'
                + render_table_html(comp.get("headers") or [], comp.get("rows") or [])
                + "</div>"
            )
        parts.append("</div>")
        toc_node["children"].append({"id": "app-comparisons", "title": "★ 横向归纳比较", "core": True, "children": cmp_kids})

    commands = appendix.get("commands")
    if commands:
        outline_spec.append({"level": 2, "title": "★ 核心命令速查", "token": "app-commands", "match": "核心命令"})
        if isinstance(commands, dict) and commands.get("headers"):
            tbl_html = render_table_html(commands["headers"], commands.get("rows") or [])
        else:
            c_rows = [
                [c.get("category", c.get("group", "")), c.get("command", c.get("name", "")), c.get("usage", c.get("desc", ""))]
                for c in (commands if isinstance(commands, list) else [])
                if isinstance(c, dict)
            ]
            tbl_html = render_table_html(["类别", "命令 / 工具", "常用法与考点说明"], c_rows)
        parts.append(
            '<div class="sec-block" id="app-commands" data-toc-id="app-commands" data-core="1" data-has-core-kp="1">'
            + anchor_div("app-commands")
            + '<h2 class="sum-sec">核心命令 / 工具速查</h2>'
            + '<div class="search-unit" data-title="核心命令与工具速查" data-crumb="' + esc(app_title) + '">'
            + tbl_html
            + "</div></div>"
        )
        toc_node["children"].append({"id": "app-commands", "title": "★ 核心命令速查", "core": True, "children": []})

    terms = appendix.get("terms") or []
    if terms:
        outline_spec.append({"level": 2, "title": "★ 必知术语速记", "token": "app-terms", "match": "必知核心术语速记"})
        t_rows = [
            [t.get("term", ""), t.get("full_name", t.get("abbr", "")), t.get("meaning", t.get("desc", ""))]
            for t in terms
            if isinstance(t, dict)
        ]
        parts.append(
            '<div class="sec-block" id="app-terms" data-toc-id="app-terms" data-core="1" data-has-core-kp="1">'
            + anchor_div("app-terms")
            + '<h2 class="sum-sec">必知核心术语速记</h2>'
            + '<div class="search-unit" data-title="必知核心术语速记" data-crumb="' + esc(app_title) + '">'
            + render_table_html(["术语", "全称 / 缩写", "核心释义与考点"], t_rows)
            + "</div></div>"
        )
        toc_node["children"].append({"id": "app-terms", "title": "★ 必知术语速记", "core": True, "children": []})

    parts.append("</section>")
    return "\n".join(parts), toc_node, chk_count


def build_html_document(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    cfg: Dict[str, Any],
    workspace: Path,
    out_prefix: str,
    res_dir: Optional[Path] = None,
    res_folder_name: str = "",
    for_pdf: bool = False,
    single_file: bool = False,
    outline_depth: str = "auto",
    include_cover: bool = True,
    include_globals: bool = True,
    include_appendix: bool = True,
    page_map: Optional[Dict[str, int]] = None,
    pdf_img_max_w: Optional[int] = None,
    pdf_img_quality: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Build unified HTML document + outline_spec for either PDF printing (for_pdf=True)
    or interactive offline web reader (for_pdf=False).
    """
    workspace = Path(workspace).resolve()
    img_meta, missing_imgs = export_web_images(
        chapters=chapters,
        workspace=workspace,
        res_dir=res_dir,
        res_folder_name=res_folder_name,
        single_file=single_file,
        for_pdf=for_pdf,
        pdf_img_max_w=pdf_img_max_w,
        pdf_img_quality=pdf_img_quality,
    )

    course_name = str(cfg.get("course_name") or out_prefix)
    subtitle = str(cfg.get("subtitle") or "精选配图 · 重点高亮 · 教练合一复习笔记")
    st = summaries.get("stats", {})

    outline_spec: List[Dict[str, Any]] = []
    toc_tree: List[Dict[str, Any]] = []
    main_parts: List[str] = []
    sec_id_map: Dict[str, str] = {}

    # Pre-assign deterministic DOM IDs for sections, KPs, and chapter-end exercises
    sec_dom_ids: Dict[Tuple[int, int], str] = {}
    kp_dom_ids: Dict[Tuple[int, str], str] = {}
    kp_id_flat_map: Dict[str, str] = {}
    kp_index_dom: Dict[Tuple[int, int, int], str] = {}
    ch_ex_dom_ids: Dict[Tuple[int, int], Tuple[str, str]] = {}
    kp_to_related_exs: Dict[Tuple[int, str], List[Tuple[str, str]]] = {}

    used_dom_ids: set[str] = set()

    def _alloc_id(base: str) -> str:
        cand = base
        n = 2
        while cand in used_dom_ids:
            cand = f"{base}-{n}"
            n += 1
        used_dom_ids.add(cand)
        return cand

    kp_seq = 0
    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sec_id = str(sec.get("sec_id", "")).strip()
            dom_sid = _alloc_id(f"sec-{cnum}-{slug(raw_sec_id)}")
            sec_dom_ids[(ch_idx, sec_idx)] = dom_sid
            if raw_sec_id and raw_sec_id not in sec_id_map:
                sec_id_map[raw_sec_id] = dom_sid
            for kp_idx, kp in enumerate(sec.get("knowledge_points", []) or []):
                kp_seq += 1
                kid = _alloc_id(f"kp-{kp_seq}")
                kp_index_dom[(ch_idx, sec_idx, kp_idx)] = kid
                raw_kp_id = str(kp.get("kp_id", "")).strip()
                if raw_kp_id:
                    kp_dom_ids[(cnum, raw_kp_id)] = kid
                    if raw_kp_id not in kp_id_flat_map:
                        kp_id_flat_map[raw_kp_id] = kid

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        for ex_idx, ex in enumerate(ch_mock_exs):
            if not isinstance(ex, dict):
                continue
            ex_dom = _alloc_id(str(ex.get("id") or f"ex-ch{cnum}-{ex_idx + 1}"))
            ex_lbl = str(ex.get("number") or f"模拟练习 {ex_idx + 1}").strip()
            ch_ex_dom_ids[(ch_idx, ex_idx)] = (ex_dom, ex_lbl)
            rkp = ex.get("related_kp")
            rkp_list = [rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])
            for rk in rkp_list:
                rk_s = str(rk).strip()
                if rk_s:
                    kp_to_related_exs.setdefault((cnum, rk_s), []).append((ex_dom, ex_lbl))

    # Counts
    total_secs = sum(len(ch.get("sections", []) or []) for ch in chapters)
    total_kps = st.get("kps", kp_seq)
    total_orig = sum(
        sum(
            1
            for oimg in (kp.get("original_images", []) or [])
            if not is_dir_or_cover_slide(oimg) and str(oimg.get("file", "")).replace("\\", "/").strip() in img_meta
        )
        for ch in chapters
        for sec in (ch.get("sections", []) or [])
        for kp in (sec.get("knowledge_points", []) or [])
    )
    total_aux = sum(
        sum(
            1
            for aimg in (kp.get("aux_figures", []) or [])
            if str(aimg.get("file", "")).replace("\\", "/").strip() in img_meta
        )
        for ch in chapters
        for sec in (ch.get("sections", []) or [])
        for kp in (sec.get("knowledge_points", []) or [])
    )
    total_exercises = sum(
        len(ch.get("mock_exercises", []) or [])
        + len(ch.get("exercises", []) or [])
        + sum(
            len(sec.get("exercises", []) or [])
            + sum(
                len(kp.get("exercises", []) or [])
                for kp in (sec.get("knowledge_points", []) or [])
            )
            for sec in (ch.get("sections", []) or [])
        )
        for ch in chapters
    )
    has_any_ex_refs = any(
        bool(ch.get("exercise_refs"))
        or any(
            bool(sec.get("exercise_refs"))
            or any(bool(kp.get("exercise_refs")) for kp in (sec.get("knowledge_points", []) or []))
            for sec in (ch.get("sections", []) or [])
        )
        for ch in chapters
    )

    appendix_cfg = cfg.get("appendix") or {} if include_appendix else {}
    chk_preview_cnt = len(appendix_cfg.get("checklist") or []) if isinstance(appendix_cfg, dict) else 0

    # 1. Cover / Overview Banner
    if include_cover:
        outline_spec.append({"level": 1, "title": "封面与概览", "token": "sec-cover", "match": out_prefix})
        toc_tree.append({"id": "sec-cover", "title": "封面 · 概览", "core": False, "children": []})
        stat_3_v = (
            f"{total_exercises} 道随堂与模拟练习题"
            if total_exercises
            else (
                f"{len(summaries.get('terms', []))} 术语 · {len(summaries.get('formulas', []))} 公式"
                if (summaries.get("terms") or summaries.get("formulas"))
                else "大纲书本自查清单"
            )
        )
        stat_3_d = "PPT 随堂题就地精讲 · 模拟题按需互跳" if total_exercises else "内置重点高亮与大纲索引"
        web_guide_html = ""
        if not for_pdf:
            res_hint = (
                "本文件已单文件内嵌全部图片，可直接单发传阅。"
                if single_file
                else f"跨设备拷贝时请将本 HTML 与同级 <code>{esc(res_folder_name)}/</code> 一同复制。"
            )
            web_guide_html = f"""
      <div class="cover-guide no-print">
        <div class="cover-guide-title">高效复习与刷题指引</div>
        <ul>
          <li><strong>重点与刷题双模式</strong>：点击顶部 <code>★ 只看重点</code> 聚焦大纲核心；点击 <code>📝 只看习题</code> 一键串刷全书练习；按 <code>/</code> 或 <code>Ctrl+K</code> 秒搜全文。</li>
          <li><strong>三层克制高亮</strong>：<strong>加粗</strong>为关键术语/定义（适度点缀），<span class="hl-underline">琥珀下划线</span>为完整踩分句/易考机制（主力高亮），<span class="hl-red">标红高亮</span>仅用于极少数核心结论/数字陷阱。</li>
          <li><strong>多端离线阅读</strong>：支持清爽 / 护眼 / 暗黑三档主题与图片全屏灯箱缩放；{res_hint}</li>
        </ul>
      </div>"""

        cover_html = f"""
    <section id="sec-cover" class="cover-hero chapter-block" data-toc-id="sec-cover">
      {anchor_div("sec-cover")}
      <div class="cover-eyebrow">{esc(course_name)} · STARNOTE 精选复习全书</div>
      <h1 class="cover-title">{esc(out_prefix)}</h1>
      <div class="cover-sub">{esc(subtitle)}</div>
      <div class="cover-stats">
        <div class="stat-card"><div class="stat-k">知识架构</div><div class="stat-v">共 {len(chapters)} 章（{total_secs} 节）</div><div class="stat-d">{total_kps} 个结构化知识点</div></div>
        <div class="stat-card"><div class="stat-k">精选图解</div><div class="stat-v">{total_orig} 精选原图 + {total_aux} 自绘辅助图</div><div class="stat-d">拒绝整页塞图 · 关键图示高清直达</div></div>
        <div class="stat-card"><div class="stat-k">实战演练</div><div class="stat-v">{esc(stat_3_v)}</div><div class="stat-d">{esc(stat_3_d)}</div></div>
      </div>{web_guide_html}
    </section>
    """
        main_parts.append(cover_html)

    # 2. Chapters
    has_any_core = False
    inline_ex_seq = 0

    for ch_idx, ch in enumerate(chapters):
        cnum = ch["chapter_num"]
        cid = f"ch-{cnum}"
        ch_title = format_chapter_heading(cnum, ch["chapter_title"])
        outline_spec.append({"level": 1, "title": ch_title, "token": cid, "match": ch_title})
        ch_toc: Dict[str, Any] = {"id": cid, "title": ch_title, "core": False, "children": []}

        ch_mock_exs = list(ch.get("mock_exercises") or []) + list(ch.get("exercises") or [])
        ch_refs = ch.get("exercise_refs") or []
        ch_has_ex = bool(ch_mock_exs) or bool(ch_refs) or any(
            bool(sec.get("exercises"))
            or bool(sec.get("exercise_refs"))
            or any(
                bool(kp.get("exercises")) or bool(kp.get("exercise_refs"))
                for kp in (sec.get("knowledge_points", []) or [])
            )
            for sec in (ch.get("sections", []) or [])
        )

        first_cls = " is-first-block" if (ch_idx == 0 and not include_cover) else ""
        ch_html: List[str] = [
            f'<section id="{cid}" class="chapter-block{first_cls}" data-toc-id="{cid}" data-has-ex="{"1" if ch_has_ex else "0"}">',
            anchor_div(cid),
            f'<h1 class="ch-title">{esc(ch_title)}</h1>',
        ]
        if ch.get("ppt_range"):
            ch_html.append(f'<div class="ppt-range-line">课件范围：{esc(ch["ppt_range"])}</div>')

        sc = ch.get("syllabus_card")
        if isinstance(sc, dict) and (sc.get("core") or sc.get("exam") or sc.get("named")):
            sc_title = strip_rich_markup(sc.get("title") or f"第{cnum}章 复习大纲高频考点")
            core_lis = "".join(f"<li>{render_rich_inline(x)}</li>" for x in (sc.get("core") or []))
            exam_list = sc.get("exam") or []
            named_list = sc.get("named") or []
            ch_html.append(
                f'<div class="ch-syllabus-card search-unit" data-title="{esc(sc_title)}" data-crumb="{esc(ch_title)}">'
                f'  <div class="ch-syl-head">★ {esc(sc_title)}</div>'
                + (f'  <ul class="ch-syl-ul">{core_lis}</ul>' if core_lis else "")
                + (f'  <div class="ch-syl-exam"><strong>一般考点：</strong>{render_rich_inline("；".join(exam_list))}</div>' if exam_list else "")
                + (
                    '  <div class="ch-syl-named"><span class="named-lbl">点名习题 / 实验 / 图表：</span>'
                    + "".join(f'<span class="badge badge-ex">{esc(x)}</span>' for x in named_list)
                    + "</div>"
                    if named_list
                    else ""
                )
                + "</div>"
            )
        # Note: Do NOT emit chapter-opening summary prose (knowledge_framework) by default — go straight into sections.
        if ch_refs:
            ch_refs_html = render_exercise_refs_html(
                ch_refs,
                heading="本章大纲点名 · 书本自查题（原题见教材，自行翻书）",
                is_chapter=True,
                crumb=ch_title,
            )
            if ch_refs_html:
                ch_html.append(ch_refs_html)
                ch_has_ex = True

        for sec_idx, sec in enumerate(ch.get("sections", []) or []):
            raw_sec_id = str(sec.get("sec_id", "")).strip()
            sid = sec_dom_ids[(ch_idx, sec_idx)]
            sec_title_clean = strip_rich_markup(sec["sec_title"])
            sec_title_full = f"{raw_sec_id} {sec_title_clean}".strip()
            s_lvl = str(sec.get("exam_level", "") or "").strip().lower()
            s_core = s_lvl == "core"
            s_named = sec.get("named_exercises") or []
            if s_core or s_named:
                has_any_core = True

            s_badges = ""
            if s_core:
                s_badges += '<span class="badge badge-core">★ 考纲考点</span>'
            elif s_lvl == "exam":
                s_badges += '<span class="badge badge-exam">考纲考点</span>'
            for ex_lbl in s_named:
                if str(ex_lbl).strip():
                    s_badges += f'<span class="badge badge-ex">{esc(ex_lbl)}</span>'
            sec_sp = format_source_pill(sec.get("ppt_source"), sec.get("source_slides"))
            if sec_sp:
                s_badges += sec_sp

            outline_spec.append({
                "level": 2,
                "title": ("★ " if s_core else "") + sec_title_full,
                "token": sid,
                "match": sec_title_full,
            })

            sec_toc: Dict[str, Any] = {
                "id": sid,
                "title": ("★ " if s_core else "") + sec_title_full,
                "core": s_core,
                "children": [],
            }
            sec_units_html: List[str] = []

            sec_has_core_child = False
            sec_has_ex = False
            kps_list = sec.get("knowledge_points", []) or []

            for kp_idx, kp in enumerate(kps_list):
                kid = kp_index_dom[(ch_idx, sec_idx, kp_idx)]
                raw_kp_id = str(kp.get("kp_id", "")).strip()
                kp_title_clean = strip_rich_markup(kp["kp_title"])
                kp_title_base = f"{raw_kp_id} {kp_title_clean}".strip()
                k_lvl = str(kp.get("exam_level", "") or "").strip().lower()
                k_core = k_lvl == "core"
                k_named = kp.get("named_exercises") or []
                is_kp_highlight = k_core or bool(k_named)
                if is_kp_highlight:
                    sec_has_core_child = True
                    has_any_core = True

                # Decide whether to emit level-3 PDF bookmark for this KP
                emit_l3 = (outline_depth == "3") or (
                    outline_depth == "auto"
                    and (len(kps_list) > 1 or kp_title_clean != sec_title_clean)
                )
                if emit_l3:
                    outline_spec.append({
                        "level": 3,
                        "title": ("★ " if k_core else "") + kp_title_base,
                        "token": kid,
                        "match": kp_title_base,
                    })

                k_badges = ""
                if k_core:
                    k_badges += '<span class="badge badge-core">★ 考纲核心重点</span>'
                elif k_lvl == "exam":
                    k_badges += '<span class="badge badge-exam">考纲考点</span>'
                for ex_lbl in k_named:
                    if str(ex_lbl).strip():
                        k_badges += f'<span class="badge badge-ex">{esc(ex_lbl)}</span>'
                sp = format_source_pill(kp.get("ppt_source"), kp.get("source_slides"))
                if sp:
                    k_badges += sp

                kp_body: List[str] = []
                img_buckets = _bucket_kp_images(kp)

                def _pop_imgs(key: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
                    return img_buckets.pop(key, ([], []))

                def _emit_with_anchor(block_html: str, anchor_key: str) -> None:
                    o_list, a_list = _pop_imgs(anchor_key)
                    kp_body.append(block_html)
                    if o_list or a_list:
                        imgs_html = render_image_list_html(o_list, a_list, img_meta)
                        if imgs_html:
                            kp_body.append(imgs_html)

                # 1. Lead concept / definition (no rigid "核心定义" label)
                def_html = render_rich_block(kp.get("definition"))
                if def_html:
                    _emit_with_anchor(f'<div class="kp-lead">{def_html}</div>', "definition")

                # 2. Mechanism / core points (omit redundant subhead when standalone; support per-item image anchors)
                mech_val = kp.get("mechanism")
                mech_title_custom = strip_rich_markup(kp.get("mechanism_title") or "").strip()
                has_mech_idx_anchors = isinstance(mech_val, list) and any(
                    k.startswith("mechanism:") for k in img_buckets
                )
                if has_mech_idx_anchors:
                    mech_items = [x for x in mech_val if str(x if x is not None else "").strip()]
                    if mech_items:
                        if def_html or mech_title_custom:
                            kp_body.append(
                                f'<div class="kp-block"><div class="kp-subhead">{esc(mech_title_custom or "原理与要点")}</div></div>'
                            )
                        for m_idx, m_item in enumerate(mech_items):
                            m_html = render_rich_block(m_item)
                            if not m_html:
                                continue
                            _emit_with_anchor(f'<div class="kp-block-body">{m_html}</div>', f"mechanism:{m_idx}")
                        o_m, a_m = _pop_imgs("mechanism")
                        m_tail_imgs = render_image_list_html(o_m, a_m, img_meta)
                        if m_tail_imgs:
                            kp_body.append(m_tail_imgs)
                else:
                    mech_html = render_rich_block(mech_val)
                    if mech_html:
                        if def_html or mech_title_custom:
                            mech_head = f'<div class="kp-subhead">{esc(mech_title_custom or "原理与要点")}</div>'
                            mech_block = f'<div class="kp-block">{mech_head}<div class="kp-block-body">{mech_html}</div></div>'
                        else:
                            mech_block = f'<div class="kp-block"><div class="kp-block-body">{mech_html}</div></div>'
                        _emit_with_anchor(mech_block, "mechanism")

                # 3. Structured numbered steps block (opt-in for ordered flows; supports custom steps_title)
                steps_list = kp.get("steps") or []
                if steps_list:
                    st_lis = []
                    for st_i, st_item in enumerate(steps_list, 1):
                        if isinstance(st_item, dict):
                            st_t = render_rich_inline(st_item.get("title", ""), preserve_br=False)
                            st_d = render_rich_inline(st_item.get("desc", "")) if st_item.get("desc") else ""
                            st_txt = f"<strong>{st_t}</strong>" + (f"：{st_d}" if st_d else "")
                        else:
                            st_txt = render_rich_inline(st_item)
                        st_lis.append(f'<li><span class="step-num">{st_i}</span><div class="step-txt">{st_txt}</div></li>')
                    st_title = strip_rich_markup(kp.get("steps_title") or "").strip() or "执行步骤"
                    steps_block = (
                        f'<div class="kp-block"><div class="kp-subhead">{esc(st_title)}</div>'
                        f'<div class="steps-box"><ul class="steps-list">{"".join(st_lis)}</ul></div></div>'
                    )
                    _emit_with_anchor(steps_block, "steps")

                # Default images (when `after` is omitted) sit right after core explanation & steps, NOT dumped at end
                def_o, def_a = _pop_imgs("_default")
                def_imgs_html = render_image_list_html(def_o, def_a, img_meta)
                if def_imgs_html:
                    kp_body.append(def_imgs_html)

                # 4. Quantitative & structured blocks: formulas -> code -> fields -> tables
                if kp.get("formulas"):
                    flis = "".join(f"<li>{render_rich_inline(f, preserve_br=False)}</li>" for f in kp["formulas"])
                    _emit_with_anchor(
                        f'<div class="formula-box"><div class="formula-lbl">公式与定量关系</div><ul>{flis}</ul></div>',
                        "formulas",
                    )

                code_blk = kp.get("code")
                if code_blk:
                    if isinstance(code_blk, dict):
                        c_raw = str(code_blk.get("code", ""))
                        c_note = str(code_blk.get("notes", "") or "")
                        c_title = strip_rich_markup(code_blk.get("title") or "代码与配置") or "代码与配置"
                    else:
                        c_raw = str(code_blk)
                        c_note = ""
                        c_title = "代码与配置"
                    if c_raw.strip():
                        c_html, has_red = render_code_with_lab_highlights(c_raw)
                        legend_txt = (
                            "红字 + 【实验必填】标记 = 实验要求填写的代码"
                            if os.environ.get("STARNOTE_LAB_TEXT_MARKERS", "").strip() == "1"
                            else "红字 = 实验要求填写的代码"
                        )
                        legend_html = (
                            f'<span class="code-lab-legend">{legend_txt}</span>'
                            if has_red
                            else ""
                        )
                        note_html = f'<div class="code-notes">{render_rich_inline(c_note)}</div>' if c_note else ""
                        _emit_with_anchor(
                            f'<div class="kp-block"><div class="kp-subhead">{esc(c_title)}{legend_html}</div>'
                            f'<div class="code-block"><pre><code>{c_html}</code></pre></div>{note_html}</div>',
                            "code",
                        )

                if kp.get("fields"):
                    f_rows = [
                        [f.get("name", ""), f.get("size_or_type", f.get("size", "")), f.get("meaning", "")]
                        for f in kp["fields"]
                    ]
                    _emit_with_anchor(render_table_html(["字段 / 参数", "位宽 / 类型", "精确含义"], f_rows), "fields")

                tbl_list = kp.get("tables", []) or []
                for t_idx, tbl in enumerate(tbl_list):
                    t_parts: List[str] = []
                    if tbl.get("title"):
                        t_parts.append(f'<div class="tbl-title">表：{render_rich_inline(tbl["title"], preserve_br=False)}</div>')
                    if tbl.get("headers"):
                        t_parts.append(render_table_html(tbl["headers"], tbl.get("rows", [])))
                    if t_parts:
                        _emit_with_anchor("".join(t_parts), f"tables:{t_idx}")
                if tbl_list:
                    t_o, t_a = _pop_imgs("tables")
                    t_imgs = render_image_list_html(t_o, t_a, img_meta)
                    if t_imgs:
                        kp_body.append(t_imgs)

                # 5. Narrative illustrations / examples (after formulas/tables/figures; PPT Q&A exercises go in `exercises`)
                ex_list_valid = [
                    ex_body for ex_txt in (kp.get("examples", []) or [])
                    if (ex_body := render_rich_block(ex_txt))
                ]
                for ex_i, ex_body in enumerate(ex_list_valid, 1):
                    ex_lbl = "实例说明" if len(ex_list_valid) == 1 else f"实例说明 {ex_i}"
                    kp_body.append(
                        f'<div class="ex-box"><div class="ex-title">{ex_lbl}</div>'
                        f'<div class="ex-body">{ex_body}</div></div>'
                    )
                if ex_list_valid:
                    ex_o, ex_a = _pop_imgs("examples")
                    ex_imgs = render_image_list_html(ex_o, ex_a, img_meta)
                    if ex_imgs:
                        kp_body.append(ex_imgs)

                # Flush any remaining unmatched image anchors before pitfalls (zero-loss guarantee)
                if img_buckets:
                    rem_o_all: List[Dict[str, Any]] = []
                    rem_a_all: List[Dict[str, Any]] = []
                    for _k, (bo, ba) in img_buckets.items():
                        rem_o_all.extend(bo)
                        rem_a_all.extend(ba)
                    img_buckets.clear()
                    rem_all_html = render_image_list_html(rem_o_all, rem_a_all, img_meta)
                    if rem_all_html:
                        kp_body.append(rem_all_html)

                # 6. Pitfalls & Exam Callouts
                if kp.get("pitfalls"):
                    plis = "".join(f"<li>{render_rich_inline(p)}</li>" for p in kp["pitfalls"])
                    kp_body.append(f'<div class="warn-box"><div class="warn-lbl">易错点提醒</div><ul class="warn-ul">{plis}</ul></div>')

                for co in kp.get("callouts", []) or []:
                    if not isinstance(co, dict):
                        continue
                    raw_style = co.get("style")
                    if raw_style is None or str(raw_style).strip() == "":
                        co_style = "exam"
                    else:
                        s_cand = str(raw_style).strip().lower()
                        co_style = s_cand if s_cand in ("exam", "tip", "warn", "note") else "tip"
                    co_body = render_rich_block(co.get("content"))
                    if not co_body:
                        continue
                    co_head = str(co.get("heading") or "").strip()
                    head_html = f'<div class="callout-head">{render_rich_inline(co_head, preserve_br=False)}</div>' if co_head else ""
                    kp_body.append(
                        f'<div class="callout-box callout-{co_style}">{head_html}'
                        f'<div class="kp-block-body">{co_body}</div></div>'
                    )

                # Inline exercises tightly coupled right after this KP
                kp_exs = kp.get("exercises") or []
                kp_refs = kp.get("exercise_refs") or []
                kp_has_ex = bool(kp_exs or kp_refs)
                if kp_has_ex:
                    sec_has_ex = True
                    inline_cards = []
                    for iex_idx, iex in enumerate(kp_exs, 1):
                        if not isinstance(iex, dict):
                            continue
                        inline_ex_seq += 1
                        ex_dom = _alloc_id(str(iex.get("id") or f"ex-in-{inline_ex_seq}"))
                        inline_cards.append(
                            render_exercise_card_html(
                                iex,
                                dom_id=ex_dom,
                                default_num=f"随堂练习 {iex_idx}",
                                img_meta=img_meta,
                                is_inline=True,
                                crumb=f"{ch_title} / {kp_title_base}",
                            )
                        )
                    kp_refs_html = (
                        render_exercise_refs_html(
                            kp_refs,
                            heading="大纲点名 · 书本自查题（原题见教材，自行翻书）",
                            is_chapter=False,
                            crumb=f"{ch_title} / {kp_title_base}",
                        )
                        if kp_refs
                        else ""
                    )
                    if inline_cards or kp_refs_html:
                        kp_ex_head = "随堂练习与解析" if inline_cards else "随堂练习与书本自查"
                        kp_body.append(
                            '<div class="inline-ex-block">'
                            f'<div class="inline-ex-head">{kp_ex_head}</div>'
                            + "".join(inline_cards)
                            + kp_refs_html
                            + "</div>"
                        )

                # Automatic cross-link cue to end-of-chapter optional mock exercises
                rel_exs = kp_to_related_exs.get((cnum, raw_kp_id), [])
                if rel_exs:
                    links_html = " ".join(
                        f'<a class="rel-ex-chip jump-link" href="#{esc(edom)}">{esc(elbl)}</a>'
                        for edom, elbl in rel_exs
                    )
                    kp_body.append(
                        f'<div class="rel-ex-bar"><span class="rel-ex-lbl">📎 对应模拟练习：</span>{links_html}</div>'
                    )

                w_cls = "kp-wrap search-unit"
                sec_units_html.append(
                    f'<div class="{w_cls}" id="{kid}" data-toc-id="{kid}" '
                    f'data-core="{"1" if is_kp_highlight else "0"}" '
                    f'data-has-ex="{"1" if kp_has_ex else "0"}" '
                    f'data-title="{esc(kp_title_base)}" data-crumb="{esc(ch_title + " / " + sec_title_full)}">'
                    + (anchor_div(kid) if (emit_l3 or for_pdf) else "")
                    + f'<h3 class="kp-title"><span>{esc(kp_title_base)}</span>{k_badges}</h3>'
                    + "\n".join(kp_body)
                    + "</div>"
                )
                if emit_l3:
                    sec_toc["children"].append({
                        "id": kid,
                        "title": ("★ " if k_core else "") + kp_title_base,
                        "core": is_kp_highlight,
                    })

            sec_exs = sec.get("exercises") or []
            sec_refs = sec.get("exercise_refs") or []
            if sec_exs or sec_refs:
                sec_inline_cards = []
                for sex_idx, sex in enumerate(sec_exs, 1):
                    if not isinstance(sex, dict):
                        continue
                    inline_ex_seq += 1
                    ex_dom = _alloc_id(str(sex.get("id") or f"ex-in-{inline_ex_seq}"))
                    sec_inline_cards.append(
                        render_exercise_card_html(
                            sex,
                            dom_id=ex_dom,
                            default_num=f"随堂练习 {sex_idx}",
                            img_meta=img_meta,
                            is_inline=True,
                            crumb=f"{ch_title} / {sec_title_full}",
                        )
                    )
                sec_refs_html = (
                    render_exercise_refs_html(
                        sec_refs,
                        heading="本节大纲点名 · 书本自查题（原题见教材，自行翻书）",
                        is_chapter=False,
                        crumb=f"{ch_title} / {sec_title_full}",
                    )
                    if sec_refs
                    else ""
                )
                if sec_inline_cards or sec_refs_html:
                    sec_has_ex = True
                    ch_has_ex = True
                    sec_ex_head = "本节随堂练习与解析" if sec_inline_cards else "本节随堂练习与书本自查"
                    sec_units_html.append(
                        '<div class="inline-ex-block">'
                        f'<div class="inline-ex-head">{sec_ex_head}</div>'
                        + "".join(sec_inline_cards)
                        + sec_refs_html
                        + "</div>"
                    )

            keep_in_core = s_core or sec_has_core_child or bool(s_named)
            sec_toc["core"] = keep_in_core
            sec_toc["has_core_kp"] = sec_has_core_child
            sec_cls = "sec-block" + (" sec-is-core" if s_core else "")
            h2_cls = "sec-title" + (" is-core" if s_core else "")
            sec_sum_html = render_rich_block(sec.get("summary"))
            sec_sum_div = f'<div class="sec-summary">{sec_sum_html}</div>' if sec_sum_html else ""
            ch_html.append(
                f'<div class="{sec_cls}" id="{sid}" data-toc-id="{sid}" '
                f'data-core="{"1" if keep_in_core else "0"}" '
                f'data-has-core-kp="{"1" if sec_has_core_child else "0"}" '
                f'data-has-ex="{"1" if sec_has_ex else "0"}">'
                + anchor_div(sid)
                + f'<h2 class="{h2_cls}"><span>{esc(sec_title_full)}</span>{s_badges}</h2>'
                + sec_sum_div
                + "\n".join(sec_units_html)
                + "</div>"
            )
            ch_toc["children"].append(sec_toc)

        # End-of-chapter optional mock exercises section (only when mock_exercises / exercises is non-empty)
        if ch_mock_exs:
            ex_sec_id = _alloc_id(f"sec-{cnum}-exercises")
            ex_sec_title = str(ch.get("exercises_title") or "").strip() or f"本章模拟练习与解析（{len(ch_mock_exs)} 题）"
            ex_sec_outline = f"本章模拟练习与解析 ({len(ch_mock_exs)}题)"
            outline_spec.append({"level": 2, "title": ex_sec_outline, "token": ex_sec_id, "match": ex_sec_title})

            ex_cards_html: List[str] = []
            for ex_idx, ex in enumerate(ch_mock_exs):
                if not isinstance(ex, dict):
                    continue
                ex_dom, ex_lbl = ch_ex_dom_ids[(ch_idx, ex_idx)]
                rkp = ex.get("related_kp")
                rkp_list = [rkp] if isinstance(rkp, str) else (rkp if isinstance(rkp, list) else [])
                kp_links = []
                for rk in rkp_list:
                    rk_s = str(rk).strip()
                    if not rk_s:
                        continue
                    target_kp_dom = kp_dom_ids.get((cnum, rk_s))
                    if target_kp_dom:
                        kp_links.append(
                            f'<a class="rel-kp-chip jump-link" href="#{esc(target_kp_dom)}">关联 {esc(rk_s)}</a>'
                        )
                    else:
                        kp_links.append(f'<span class="rel-kp-chip">关联 {esc(rk_s)}</span>')
                ex_cards_html.append(
                    render_exercise_card_html(
                        ex,
                        dom_id=ex_dom,
                        default_num=ex_lbl,
                        img_meta=img_meta,
                        kp_link_badges="".join(kp_links),
                        is_inline=False,
                        crumb=f"{ch_title} / 模拟练习",
                    )
                )

            ch_html.append(
                f'<div class="sec-block ch-exercises-sec" id="{ex_sec_id}" data-toc-id="{ex_sec_id}" '
                f'data-core="1" data-has-core-kp="1" data-has-ex="1">'
                + anchor_div(ex_sec_id)
                + f'<h2 class="sec-title sec-ex-head"><span>{esc(ex_sec_title)}</span></h2>'
                + "".join(ex_cards_html)
                + "</div>"
            )
            ch_toc["children"].append({"id": ex_sec_id, "title": ex_sec_outline, "core": True, "children": []})

        ch_html.append("</section>")
        main_parts.append("\n".join(ch_html))
        toc_tree.append(ch_toc)

    # 3. Global core summaries
    has_summaries = include_globals and any(summaries.get(k) for k in ("terms", "formulas", "protocols", "comparisons"))
    if has_summaries:
        outline_spec.append({"level": 1, "title": "全书精华汇总", "token": "sum-main", "match": "全书精华汇总"})
        sum_toc: Dict[str, Any] = {"id": "sum-main", "title": "全书精华汇总（术语·公式·机制·对比）", "core": True, "children": []}
        sum_html = [
            '<section id="sum-main" class="chapter-block" data-toc-id="sum-main" data-has-ex="0">',
            anchor_div("sum-main"),
            '<h1 class="ch-title">全书精华汇总（术语 · 公式 · 机制 · 对比）</h1>',
        ]
        if summaries.get("terms"):
            outline_spec.append({"level": 2, "title": "核心术语汇总", "token": "sum-terms", "match": "核心术语汇总"})
            t_rows = [[x.get("chapter", ""), x.get("term", ""), x.get("abbr", ""), x.get("meaning", "")] for x in summaries["terms"]]
            sum_html.append(
                '<div class="sec-block" id="sum-terms" data-toc-id="sum-terms" data-core="1" data-has-core-kp="1">'
                + anchor_div("sum-terms")
                + '<h2 class="sum-sec">核心术语汇总</h2>'
                + '<div class="search-unit" data-title="核心术语汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "术语", "缩写", "精确释义"], t_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": "sum-terms", "title": "核心术语汇总", "core": True, "children": []})
        if summaries.get("formulas"):
            outline_spec.append({"level": 2, "title": "核心公式汇总", "token": "sum-formulas", "match": "核心公式汇总"})
            f_rows = [
                [x.get("chapter", ""), x.get("name", ""), x.get("expr", ""), f"{x.get('variables', '')} {x.get('condition', '')}".strip()]
                for x in summaries["formulas"]
            ]
            sum_html.append(
                '<div class="sec-block" id="sum-formulas" data-toc-id="sum-formulas" data-core="1" data-has-core-kp="1">'
                + anchor_div("sum-formulas")
                + '<h2 class="sum-sec">核心公式汇总</h2>'
                + '<div class="search-unit" data-title="核心公式汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "公式", "表达式", "变量与条件"], f_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": "sum-formulas", "title": "核心公式汇总", "core": True, "children": []})
        if summaries.get("protocols"):
            outline_spec.append({"level": 2, "title": "核心机制与协议汇总", "token": "sum-proto", "match": "核心机制与协议汇总"})
            p_rows = [
                [x.get("chapter", ""), x.get("name", ""), x.get("layer_or_scope", x.get("layer", "")), x.get("summary", "")]
                for x in summaries["protocols"]
            ]
            sum_html.append(
                '<div class="sec-block" id="sum-proto" data-toc-id="sum-proto" data-core="1" data-has-core-kp="1">'
                + anchor_div("sum-proto")
                + '<h2 class="sum-sec">核心机制与协议汇总</h2>'
                + '<div class="search-unit" data-title="核心机制与协议汇总" data-crumb="全书精华汇总">'
                + render_table_html(["章节", "名称", "层次 / 范围", "要点"], p_rows)
                + "</div></div>"
            )
            sum_toc["children"].append({"id": "sum-proto", "title": "核心机制与协议汇总", "core": True, "children": []})
        if summaries.get("comparisons"):
            outline_spec.append({"level": 2, "title": "重要对比辨析汇总", "token": "sum-comp", "match": "重要对比辨析汇总"})
            cmp_kids: List[Dict[str, Any]] = []
            sum_html.append('<div class="sec-block" id="sum-comp" data-toc-id="sum-comp" data-core="1" data-has-core-kp="1">')
            sum_html.append(anchor_div("sum-comp"))
            sum_html.append('<h2 class="sum-sec">重要对比辨析汇总</h2>')
            for idx_c, comp in enumerate(summaries["comparisons"], 1):
                ctitle = strip_rich_markup(comp.get("title") or f"对比辨析 {idx_c}")
                sc_id = f"sum-comp-{idx_c}"
                cmp_kids.append({"id": sc_id, "title": ctitle, "core": True})
                if outline_depth != "2":
                    outline_spec.append({"level": 3, "title": ctitle, "token": sc_id, "match": ctitle})
                sum_html.append(
                    f'<div class="search-unit" id="{sc_id}" data-toc-id="{sc_id}" data-title="{esc(ctitle)}" data-crumb="重要对比辨析汇总">'
                    + (anchor_div(sc_id) if outline_depth != "2" else "")
                    + f'<h3 class="sub-title">[{esc(comp.get("chapter", ""))}] {esc(ctitle)}</h3>'
                    + render_table_html(comp.get("headers") or [], comp.get("rows") or [])
                    + "</div>"
                )
            sum_html.append("</div>")
            sum_toc["children"].append({"id": "sum-comp", "title": "重要对比辨析汇总", "core": True, "children": cmp_kids})
        sum_html.append("</section>")
        main_parts.append("\n".join(sum_html))
        toc_tree.append(sum_toc)

    # 4. Optional Syllabus Appendix
    app_html, app_toc, chk_count = _build_appendix_html(
        appendix_cfg,
        sec_id_map,
        outline_spec,
        outline_depth,
        kp_id_flat_map=kp_id_flat_map,
        for_pdf=for_pdf,
        page_map=page_map,
    )
    if app_html and app_toc:
        main_parts.append(app_html)
        toc_tree.append(app_toc)

    # 5. Sidebar TOC HTML
    nav_parts: List[str] = []
    for l1 in toc_tree:
        has_ch = bool(l1.get("children"))
        l1_id = l1["id"]
        tog = '<button class="toc-tog" type="button" aria-label="展开或折叠">▸</button>' if has_ch else '<span class="toc-dot">•</span>'
        nav_parts.append(f'<div class="toc-l1" data-group="{esc(l1_id)}">')
        nav_parts.append(
            f'<div class="toc-row toc-row-1">{tog}<a class="toc-link" href="#{esc(l1_id)}" data-target="{esc(l1_id)}">{esc(l1["title"])}</a></div>'
        )
        if has_ch:
            nav_parts.append('<div class="toc-l1-body">')
            for l2 in l1["children"]:
                l2_id = l2["id"]
                l2_core = "1" if l2.get("core") else "0"
                l2_has_core_kp = "1" if l2.get("has_core_kp") else "0"
                l2_kids = l2.get("children") or []
                tog2 = '<button class="toc-tog" type="button" aria-label="展开或折叠小节">▸</button>' if l2_kids else '<span class="toc-dot">·</span>'
                nav_parts.append(f'<div class="toc-l2" data-core="{l2_core}" data-has-core-kp="{l2_has_core_kp}">')
                nav_parts.append(
                    f'<div class="toc-row toc-row-2">{tog2}<a class="toc-link" href="#{esc(l2_id)}" data-target="{esc(l2_id)}">{esc(l2["title"])}</a></div>'
                )
                if l2_kids:
                    nav_parts.append('<div class="toc-l2-body">')
                    for l3 in l2_kids:
                        l3_id = l3["id"]
                        l3_core = "1" if l3.get("core") else "0"
                        nav_parts.append(
                            f'<div class="toc-row toc-row-3" data-core="{l3_core}">'
                            f'<a class="toc-link" href="#{esc(l3_id)}" data-target="{esc(l3_id)}">{esc(l3["title"])}</a>'
                            f"</div>"
                        )
                    nav_parts.append("</div>")
                nav_parts.append("</div>")
            nav_parts.append("</div>")
        nav_parts.append("</div>")

    key_hash = hashlib.md5(out_prefix.encode("utf-8")).hexdigest()[:10]
    store_key_js = json.dumps(f"starnote_web_state_{key_hash}_v3")
    chk_key_js = json.dumps(f"starnote_web_chk_{key_hash}_v3")
    core_banner_msg = (
        "★ 当前处于「考前冲刺重点模式」：已隐藏非核心重点小节与拓展知识点（保留章首导读卡、核心重点、练习与精华汇总）"
        if has_any_core
        else "★ 当前课程未标注大纲核心重点（exam_level='core'），仅保留精华汇总与练习；点击右侧恢复全书"
    )
    quiz_btns_html = ""
    if total_exercises > 0 or has_any_ex_refs:
        quiz_btns_html += '<button class="btn" id="quizOnlyBtn" type="button" title="仅显示全书随堂与模拟练习题">📝 只看习题</button>'
    if total_exercises > 0:
        quiz_btns_html += '<button class="btn" id="toggleAllAnsBtn" type="button" title="一键展开或隐藏全部参考答案">展开答案</button>'
    body_cls = ' class="pdf-export"' if for_pdf else ""

    full_html = (
        TEMPLATE_HTML
        .replace("<!--__BODY_CLASS__-->", body_cls)
        .replace("<!--__PAGE_TITLE__-->", esc(out_prefix if for_pdf else f"{out_prefix}（网页版）"))
        .replace("<!--__BRAND_TEXT__-->", esc(course_name))
        .replace("<!--__QUIZ_BTNS__-->", quiz_btns_html)
        .replace("<!--__CORE_BANNER_TEXT__-->", esc(core_banner_msg))
        .replace("<!--__TOC_NAV__-->", "\n".join(nav_parts))
        .replace("<!--__MAIN_CONTENT__-->", "\n".join(main_parts))
        .replace("__STORE_KEY_JS__", store_key_js)
        .replace("__CHK_KEY_JS__", chk_key_js)
    )

    return {
        "html": full_html,
        "outline_spec": outline_spec,
        "image_count": len(img_meta),
        "missing_images": missing_imgs,
        "checklist_count": chk_count,
        "exercise_count": total_exercises,
    }


def export_web_reader(
    chapters: Sequence[Dict[str, Any]],
    summaries: Dict[str, Any],
    cfg: Dict[str, Any],
    workspace: Path,
    out_prefix: str,
    out_dir: Optional[Path] = None,
    single_file: bool = True,
    outline_depth: str = "auto",
    include_globals: bool = False,
    page_map: Optional[Dict[str, int]] = None,
) -> Dict[str, Any]:
    """Generate <out_dir>/<out_prefix>_网页版.html (standalone single-file by default, or external WebP folder when single_file=False)."""
    workspace = Path(workspace).resolve()
    target_dir = Path(out_dir).resolve() if out_dir is not None else workspace
    target_dir.mkdir(parents=True, exist_ok=True)
    res_folder_name = f"{out_prefix}_网页版资源"
    res_dir = None if single_file else (target_dir / res_folder_name)
    out_html = target_dir / f"{out_prefix}_网页版.html"

    res = build_html_document(
        chapters=chapters,
        summaries=summaries,
        cfg=cfg,
        workspace=workspace,
        out_prefix=out_prefix,
        res_dir=res_dir,
        res_folder_name=res_folder_name,
        for_pdf=False,
        single_file=single_file,
        outline_depth=outline_depth,
        include_cover=True,
        include_globals=include_globals,
        include_appendix=True,
        page_map=page_map,
    )
    out_html.write_text(res["html"], encoding="utf-8")
    mode_tag = "单文件内嵌" if single_file else f"外置资源目录 {res_folder_name}"
    print(
        f"[WEB] 已生成：{out_html.name}（{out_html.stat().st_size / 1024:.1f} KB，{mode_tag}，"
        f"图片 {res['image_count']} 张，练习 {res['exercise_count']} 道）"
    )
    return {
        "html_path": out_html,
        "res_dir": res_dir if res_dir is not None else target_dir,
        "image_count": res["image_count"],
        "missing_images": res["missing_images"],
        "checklist_count": res["checklist_count"],
        "exercise_count": res["exercise_count"],
    }


def verify_web_output(html_path: Path) -> List[str]:
    """Validate generated HTML exists, has zero broken local image links, valid script, and unique DOM ids."""
    errs: List[str] = []
    if not html_path.exists():
        return [f"{html_path.name}: 网页版 HTML 文件不存在"]
    content = html_path.read_text(encoding="utf-8")
    if len(content) < 500:
        errs.append(f"{html_path.name}: HTML 内容异常过短")

    base_dir = html_path.parent
    img_srcs = re.findall(r'<img\b[^>]*\bsrc="([^"]+)"', content)
    broken = []
    for src in img_srcs:
        if not src or src.startswith(("http://", "https://", "data:", "file://")):
            continue
        rel = unquote(src).lstrip("./")
        p = base_dir / rel
        if not p.exists() or p.stat().st_size <= 0:
            broken.append(src)
    if broken:
        errs.append(f"{html_path.name}: 存在 {len(broken)} 处图片死链 -> {broken[:5]}")

    if "<script>" not in content or "</script>" not in content:
        errs.append(f"{html_path.name}: 缺少内嵌交互脚本 <script>")

    dom_ids = re.findall(r'(?<![\w-])id="([^"]+)"', content)
    dup_ids = sorted({i for i in dom_ids if dom_ids.count(i) > 1})
    if dup_ids:
        errs.append(f"{html_path.name}: 存在重复 DOM id -> {dup_ids[:5]}")

    return errs


TEMPLATE_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><!--__PAGE_TITLE__--></title>
<style>
  :root {
    --bg: #F6F8FA;
    --surface: #FFFFFF;
    --surface-soft: #F8FAFC;
    --surface-card: #ECFDF5;
    --text: #1E293B;
    --text-muted: #526071;
    --border: #CBD5E1;
    --border-soft: #E2E8F0;
    --accent: #14532D;
    --accent-dark: #14532D;
    --accent-soft: #DCFCE7;
    --accent-border: #A7F3D0;
    --core-bg: #FEF3C7;
    --core-fg: #92400E;
    --core-bd: #FCD34D;
    --warn-bg: #FFFBEB;
    --warn-bd: #D97706;
    --warn-fg: #B45309;
    --danger-bg: #FEF2F2;
    --danger-bd: #DC2626;
    --danger-fg: #B91C1C;
    --ex-bg: #EFF6FF;
    --ex-bd: #1D4ED8;
    --ex-fg: #1E40AF;
    --hl-red-fg: #B91C1C;
    --hl-red-bg: #FEF2F2;
    --hl-ul-col: #D97706;
    --shadow: 0 2px 10px rgba(15, 23, 42, 0.06);
    --fs: 15.5px;
    --fs-sm: 13px;
    --measure: 100%;
    --ease-out: cubic-bezier(0.22, 1, 0.36, 1);
    --sidebar-w: 300px;
    --topbar-h: 54px;
  }
  html[data-theme="sepia"] {
    --bg: #EFE8D8;
    --surface: #F7F2E7;
    --surface-soft: #EAE1CE;
    --surface-card: #ECF4EE;
    --text: #3A2E21;
    --text-muted: #786956;
    --border: #D5C8AE;
    --border-soft: #E2D8C3;
    --accent: #14532D;
    --accent-dark: #14532D;
    --accent-soft: #D7EAD9;
    --accent-border: #A7CBB1;
    --ex-bg: #EAE7DD;
    --warn-bg: #F5EBD2;
  }
  html[data-theme="dark"] {
    --bg: #0B1120;
    --surface: #111827;
    --surface-soft: #1E293B;
    --surface-card: #0F291E;
    --text: #E2E8F0;
    --text-muted: #94A3B8;
    --border: #334155;
    --border-soft: #1E293B;
    --accent: #4ADE80;
    --accent-dark: #86EFAC;
    --accent-soft: #14532D;
    --accent-border: #166534;
    --core-bg: #451A03;
    --core-fg: #FCD34D;
    --core-bd: #B45309;
    --warn-bg: #2B2110;
    --warn-bd: #F59E0B;
    --warn-fg: #FBBF24;
    --danger-bg: #3B1219;
    --danger-bd: #EF4444;
    --danger-fg: #FCA5A5;
    --ex-bg: #162032;
    --ex-bd: #60A5FA;
    --ex-fg: #93C5FD;
    --hl-red-fg: #FCA5A5;
    --hl-red-bg: #450A0A;
    --hl-ul-col: #F59E0B;
    --shadow: 0 4px 16px rgba(0, 0, 0, 0.45);
  }
  html[data-theme="dark"] img { filter: brightness(0.92) contrast(1.03); }

  * { box-sizing: border-box; }
  html { scroll-behavior: smooth; scroll-padding-top: calc(var(--topbar-h) + 14px); overflow-x: hidden; }
  body {
    margin: 0;
    font-family: "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", system-ui, sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: var(--fs);
    line-height: 1.72;
    overflow-x: hidden;
  }

  .print-only { display: none; }
  .pdf-anchor { display: none; }

  /* Controlled Inline Emphasis */
  strong { font-weight: 700; color: inherit; }
  .hl-red {
    color: var(--hl-red-fg);
    font-weight: 600;
    background: var(--hl-red-bg);
    padding: 0 3px;
    border-radius: 3px;
  }
  .hl-underline {
    text-decoration: underline;
    text-decoration-color: var(--hl-ul-col);
    text-decoration-thickness: 2px;
    text-underline-offset: 3px;
  }

  /* Topbar */
  .topbar {
    position: fixed;
    top: 0; left: 0; right: 0;
    height: var(--topbar-h);
    background: var(--surface);
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    gap: 7px;
    padding: 0 14px;
    z-index: 100;
    box-shadow: var(--shadow);
  }
  .progress-line {
    position: fixed;
    top: var(--topbar-h); left: 0;
    height: 2.5px;
    width: 0%;
    background: var(--accent);
    z-index: 101;
    transition: width 0.1s linear;
  }
  .brand {
    display: flex; align-items: center; gap: 7px;
    font-weight: 700; font-size: 14px; color: var(--accent-dark);
    white-space: nowrap; min-width: 0; overflow: hidden; text-overflow: ellipsis;
  }
  .btn {
    border: 1px solid var(--border);
    background: var(--surface);
    color: var(--text);
    padding: 5px 9px;
    border-radius: 6px;
    font-size: var(--fs-sm);
    cursor: pointer;
    display: inline-flex; align-items: center; gap: 4px;
    white-space: nowrap; font-family: inherit;
    transition: border-color 160ms var(--ease-out), color 160ms var(--ease-out), background-color 160ms var(--ease-out), transform 160ms var(--ease-out);
  }
  .btn:hover { border-color: var(--accent); color: var(--accent); }
  .btn.active { background: var(--accent); color: #FFFFFF; border-color: var(--accent); }
  html[data-theme="dark"] .btn.active { color: #0B1120; font-weight: 700; }
  .seg-group {
    display: inline-flex; align-items: center;
    border: 1px solid var(--border); border-radius: 6px;
    background: var(--surface-soft); overflow: hidden;
  }
  .seg-group .btn {
    border: none; border-radius: 0; background: transparent;
    padding: 5px 8px;
  }
  .seg-group .btn + .btn { border-left: 1px solid var(--border-soft); }
  .seg-group .btn:hover { background: var(--surface); }
  .seg-group .btn.active { background: var(--accent); color: #FFFFFF; }
  html[data-theme="dark"] .seg-group .btn.active { color: #0B1120; font-weight: 700; }
  .menu-btn { display: inline-flex; font-weight: 700; }

  .search-wrap {
    position: relative; flex: 1 1 80px; min-width: 0; max-width: 320px; margin-left: auto;
  }
  .search-input {
    width: 100%; min-width: 0; height: 33px; padding: 0 26px 0 9px;
    border: 1px solid var(--border); border-radius: 6px;
    background: var(--surface-soft); color: var(--text);
    font-size: 13px; font-family: inherit; outline: none;
  }
  .search-input:focus { border-color: var(--accent); background: var(--surface); }
  .search-clear {
    position: absolute; right: 6px; top: 50%; transform: translateY(-50%);
    border: none; background: transparent; color: var(--text-muted);
    cursor: pointer; font-size: 14px; display: none;
  }
  .search-results {
    position: absolute; top: 38px; left: 0; right: 0; max-height: 68vh;
    overflow-y: auto; background: var(--surface); border: 1px solid var(--border);
    border-radius: 8px; box-shadow: 0 12px 32px rgba(0, 0, 0, 0.18); z-index: 200; display: none;
  }
  .search-results.open { display: block; }
  .sr-head { padding: 7px 11px; font-size: 12px; color: var(--text-muted); border-bottom: 1px solid var(--border-soft); background: var(--surface-soft); }
  .sr-item { padding: 8px 11px; border-bottom: 1px solid var(--border-soft); cursor: pointer; }
  .sr-item:hover { background: var(--surface-card); }
  .sr-title { font-size: 13px; font-weight: 700; color: var(--accent-dark); }
  .sr-crumb { font-size: 11px; color: var(--text-muted); margin-top: 1px; }
  .sr-snip { font-size: 12px; color: var(--text); margin-top: 3px; opacity: 0.9; }
  mark { background: #FDE047; color: #0F172A; padding: 0 2px; border-radius: 2px; }

  .toolbar-actions { display: flex; align-items: center; gap: 5px; flex-shrink: 0; }

  /* Layout & Sidebar */
  .layout { display: flex; padding-top: var(--topbar-h); min-height: 100vh; max-width: 100%; }
  .sidebar {
    position: fixed; top: var(--topbar-h); left: 0; bottom: 0; width: var(--sidebar-w);
    background: var(--surface); border-right: 1px solid var(--border);
    display: flex; flex-direction: column; z-index: 90; transition: transform 0.22s ease;
  }
  .sidebar-head {
    padding: 9px 10px; border-bottom: 1px solid var(--border-soft);
    display: flex; align-items: center; justify-content: space-between; gap: 6px;
    font-size: 12px; background: var(--surface-soft);
  }
  .sidebar-head button {
    border: 1px solid var(--border); background: var(--surface); color: var(--text);
    padding: 2px 7px; border-radius: 4px; font-size: 11.5px; cursor: pointer;
  }
  .sidebar-nav { flex: 1; overflow-y: auto; padding: 8px 8px 36px 8px; }
  .toc-row { display: flex; align-items: flex-start; gap: 4px; border-radius: 5px; margin-bottom: 1px; }
  .toc-tog {
    border: none; background: transparent; color: var(--text-muted); cursor: pointer;
    width: 18px; height: 22px; flex-shrink: 0; font-size: 11px; padding: 0; transition: transform 0.15s;
  }
  .toc-dot { width: 18px; text-align: center; color: var(--text-muted); flex-shrink: 0; font-size: 12px; line-height: 22px; }
  .toc-link {
    display: block; flex: 1; min-width: 0; text-decoration: none; color: var(--text);
    padding: 3px 5px; border-radius: 4px; line-height: 1.35; word-break: break-word;
  }
  .toc-row-1 .toc-link { font-size: 13px; font-weight: 700; color: var(--accent-dark); }
  .toc-row-2 .toc-link { font-size: 12.2px; font-weight: 600; }
  .toc-row-3 .toc-link { font-size: 11.5px; color: var(--text-muted); padding-left: 20px; }
  .toc-link:hover { background: var(--surface-soft); color: var(--accent); }
  .toc-link.active { background: var(--accent-soft); color: var(--accent-dark); font-weight: 700; }
  .toc-l1-body, .toc-l2-body { display: none; padding-left: 8px; }
  .toc-l1.open > .toc-l1-body { display: block; }
  .toc-l1.open > .toc-row-1 > .toc-tog { transform: rotate(90deg); }
  .toc-l2.open > .toc-l2-body { display: block; }
  .toc-l2.open > .toc-row-2 > .toc-tog { transform: rotate(90deg); }

  .main-wrap {
    margin-left: var(--sidebar-w); flex: 1; min-width: 0; max-width: 100%; padding: 20px 26px 64px;
    transition: margin-left 0.22s ease;
  }
  @media (min-width: 1025px) {
    body.sidebar-collapsed .sidebar { transform: translateX(-100%); }
    body.sidebar-collapsed .main-wrap { margin-left: 0; }
  }
  .content-container {
    max-width: 960px; width: 100%; margin: 0 auto; background: var(--surface);
    border: 1px solid var(--border-soft); border-radius: 12px; padding: 26px 32px;
    box-shadow: var(--shadow); overflow-x: hidden; overflow-wrap: anywhere;
  }

  /* Filter Modes */
  .core-banner, .quiz-banner {
    display: none; border-radius: 7px; padding: 8px 14px; margin-bottom: 16px;
    font-size: 13px; font-weight: 600; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap;
  }
  .core-banner { background: var(--core-bg); color: var(--core-fg); border: 1px solid var(--core-bd); }
  .quiz-banner { background: #E0F2FE; color: #0369A1; border: 1px solid #7DD3FC; }
  body.core-only .core-banner { display: flex; }
  body.core-only .sec-block[data-core="0"] { display: none; }
  body.core-only .sec-block[data-has-core-kp="1"] .kp-wrap[data-core="0"] { display: none; }
  body.core-only .toc-l2[data-core="0"] { display: none; }
  body.core-only .toc-l2[data-has-core-kp="1"] .toc-row-3[data-core="0"] { display: none; }

  body.quiz-only .quiz-banner { display: flex; }
  body.quiz-only .cover-hero,
  body.quiz-only .ch-syllabus-card,
  body.quiz-only .ppt-range-line,
  body.quiz-only .sec-summary,
  body.quiz-only .chapter-block[data-has-ex="0"],
  body.quiz-only .sec-block[data-has-ex="0"],
  body.quiz-only .kp-wrap[data-has-ex="0"],
  body.quiz-only .kp-wrap[data-has-ex="1"] > :not(.kp-title):not(.inline-ex-block) { display: none; }
  body.quiz-only .sec-block[data-has-ex="1"] > .inline-ex-block,
  body.quiz-only .chapter-block[data-has-ex="1"] > .ex-ref-box { display: block; }

  /* Cover */
  .cover-hero { padding: 4px 0 20px; border-bottom: 2px solid var(--border-soft); margin-bottom: 24px; }
  .cover-eyebrow { display: none; }
  .cover-title {
    font-size: 27px; font-weight: 800; letter-spacing: -0.02em;
    margin: 0 0 6px; line-height: 1.25; color: var(--accent-dark);
  }
  .cover-sub { font-size: var(--fs); color: var(--text-muted); margin-bottom: 16px; max-width: var(--measure); }
  .cover-guide {
    background: var(--surface-card); border: none; border-left: 3.5px solid var(--accent);
    border-radius: 0 6px 6px 0; padding: 12px 16px; margin-top: 14px;
  }
  .cover-guide-title { font-weight: 700; color: var(--accent-dark); margin-bottom: 6px; font-size: var(--fs); }
  .cover-guide ul { margin: 0 0 0 18px; padding: 0; font-size: var(--fs-sm); max-width: var(--measure); }
  .cover-guide li { margin-bottom: 4px; }
  .cover-stats {
    display: grid; grid-template-columns: repeat(3, 1fr); gap: 0;
    border-top: 1px solid var(--border-soft); border-bottom: 1px solid var(--border-soft);
    padding: 10px 0;
  }
  .stat-card {
    background: transparent; border: none; border-radius: 0; padding: 2px 14px; min-width: 0;
  }
  .stat-card:first-child { padding-left: 2px; }
  .stat-card + .stat-card { border-left: 1px solid var(--border-soft); }
  .stat-k { font-size: var(--fs-sm); color: var(--text-muted); }
  .stat-v {
    font-size: var(--fs); font-weight: 700; color: var(--accent);
    margin: 2px 0; font-variant-numeric: tabular-nums;
  }
  .stat-d { font-size: var(--fs-sm); color: var(--text-muted); }

  /* Headings & Cards */
  .chapter-block { margin-bottom: 34px; padding-bottom: 18px; border-bottom: 1px dashed var(--border-soft); }
  .chapter-block:last-child { border-bottom: none; }
  h1.ch-title {
    font-size: 24px; font-weight: 800; letter-spacing: -0.02em; color: var(--accent-dark);
    border-bottom: 2px solid var(--accent); padding-bottom: 10px; margin: 0 0 12px;
    font-variant-numeric: tabular-nums;
  }
  .ppt-range-line { font-size: var(--fs-sm); color: var(--text-muted); margin-bottom: 12px; font-variant-numeric: tabular-nums; }
  .ch-syllabus-card {
    background: var(--warn-bg); border: none; border-left: 3.5px solid var(--warn-bd);
    border-radius: 0 6px 6px 0; padding: 11px 15px; margin-bottom: 16px;
  }
  .ch-syl-head { font-size: var(--fs); font-weight: 700; color: var(--warn-fg); margin-bottom: 6px; }
  .ch-syl-ul { margin: 4px 0 6px 18px; padding: 0; font-size: var(--fs); max-width: var(--measure); }
  .ch-syl-ul li { margin-bottom: 3px; }
  .ch-syl-exam { font-size: var(--fs-sm); color: var(--text-muted); border-top: 1px dashed var(--border-soft); padding-top: 6px; margin-top: 6px; }
  .ch-syl-named { margin-top: 7px; display: flex; flex-wrap: wrap; gap: 5px; align-items: center; }
  .named-lbl { font-size: var(--fs-sm); font-weight: 700; color: var(--warn-fg); }

  h2.sec-title, h2.sum-sec {
    font-size: 18.5px; font-weight: 700; letter-spacing: -0.015em; color: #0F172A;
    margin: 22px 0 14px; padding: 7px 12px;
    background: var(--surface-card); border-left: 4px solid var(--accent);
    border-radius: 0 6px 6px 0; display: flex; align-items: center; flex-wrap: wrap; gap: 6px;
    font-variant-numeric: tabular-nums;
  }
  html[data-theme="dark"] h2.sec-title, html[data-theme="dark"] h2.sum-sec { color: #F1F5F9; }
  h2.sec-title.sec-ex-head { background: var(--ex-bg); border-left-color: var(--ex-bd); color: var(--ex-fg); }
  .sec-summary { color: var(--text-muted); font-size: var(--fs); margin: 0 0 12px; max-width: var(--measure); }
  .sec-summary p.body-p { margin: 0 0 6px; }
  .sec-summary p.body-p:last-child { margin-bottom: 0; }
  h3.kp-title {
    font-size: var(--fs); font-weight: 700; margin: 16px 0 10px; padding-bottom: 0;
    border-bottom: none; color: #0F172A; font-variant-numeric: tabular-nums;
    display: flex; align-items: center; flex-wrap: wrap; gap: 6px;
  }
  h3.sub-title {
    font-size: var(--fs); font-weight: 700; margin: 16px 0 8px; padding-bottom: 4px;
    border-bottom: 1px solid var(--border-soft); color: var(--accent-dark);
    display: flex; align-items: center; flex-wrap: wrap; gap: 6px;
  }
  html[data-theme="dark"] h3.kp-title { color: #F1F5F9; }
  .kp-wrap { margin-bottom: 20px; padding: 0 0 14px; border-bottom: 1px dashed var(--border-soft); }
  .kp-wrap:last-of-type { border-bottom: none; margin-bottom: 10px; padding-bottom: 0; }

  /* Badges */
  .badge { display: inline-block; font-size: var(--fs-sm); font-weight: 600; padding: 1px 7px; border-radius: 4px; line-height: 1.4; }
  .badge-core { background: var(--core-bg); color: var(--core-fg); border: none; }
  .badge-exam { background: var(--core-bg); color: var(--core-fg); border: none; }
  .badge-src {
    background: transparent; color: var(--text-muted); border: none;
    padding: 0 2px; font-weight: 500; font-variant-numeric: tabular-nums;
  }
  .badge-ex, .ex {
    display: inline-block; background: var(--warn-bg); color: var(--warn-fg);
    border: none; font-weight: 700; padding: 1px 6px; border-radius: 4px; font-size: var(--fs-sm);
  }

  p.body-p { margin: 0 0 8px; max-width: var(--measure); }
  .kp-lead { margin: 4px 0 9px; }
  .kp-lead p, .kp-lead p.body-p { margin: 0 0 6px; }
  .kp-lead p:last-child, .kp-lead p.body-p:last-child { margin-bottom: 0; }
  .kp-block { margin: 8px 0 11px; }
  .kp-subhead {
    display: flex; align-items: center; gap: 6px;
    font-size: var(--fs); font-weight: 700; color: var(--accent-dark);
    margin: 0 0 5px;
  }
  .kp-subhead::before {
    content: ""; display: inline-block; width: 3.5px; height: 13px;
    border-radius: 2px; background: var(--accent); flex-shrink: 0;
  }
  .kp-block-body { max-width: var(--measure); }
  .kp-block-body p, .kp-block-body p.body-p { margin: 0 0 6px; }
  .kp-block-body p:last-child, .kp-block-body p.body-p:last-child { margin-bottom: 0; }
  .kp-list, .kp-olist { margin: 4px 0 8px 22px; padding: 0; max-width: var(--measure); }
  .kp-list li, .kp-olist li { margin-bottom: 4px; }
  .kp-list li:last-child, .kp-olist li:last-child { margin-bottom: 0; }
  .kp-plain-list { margin: 4px 0 8px 4px; padding: 0; list-style: none; max-width: var(--measure); }
  .kp-plain-list li { margin-bottom: 4px; }
  .kp-plain-list li:last-child { margin-bottom: 0; }
  .sub-idx { font-weight: 700; color: var(--accent-dark); margin-right: 4px; font-variant-numeric: tabular-nums; }

  /* Steps, Formula, Code, Callout */
  .steps-box {
    background: transparent; border: none; border-left: 2px solid var(--border-soft);
    border-radius: 0; padding: 2px 0 2px 12px; margin: 4px 0 10px; max-width: var(--measure);
  }
  .steps-list { margin: 0; padding: 0; list-style: none; }
  .steps-list li { display: flex; gap: 9px; margin-bottom: 7px; align-items: flex-start; }
  .steps-list li:last-child { margin-bottom: 0; }
  .step-num {
    flex-shrink: 0; background: var(--accent); color: #FFFFFF; font-size: var(--fs-sm); font-weight: 700;
    min-width: 22px; height: 22px; border-radius: 999px; font-variant-numeric: tabular-nums;
    display: inline-flex; align-items: center; justify-content: center; margin-top: 2px;
  }
  html[data-theme="dark"] .step-num, html[data-theme="dark"] .aux-tag { color: #0B1120; }
  .step-txt { flex: 1; min-width: 0; }

  .formula-box {
    background: var(--surface-soft); border: none; border-left: 3.5px solid var(--ex-bd);
    padding: 9px 14px; margin: 8px 0 12px; border-radius: 0 6px 6px 0; font-size: var(--fs);
  }
  .formula-lbl { font-weight: 700; color: var(--ex-fg); margin-bottom: 4px; font-size: var(--fs-sm); }
  .formula-box ul { margin: 0 0 0 18px; padding: 0; font-family: "Cambria Math", "Times New Roman", "Microsoft YaHei", serif; font-weight: 600; font-variant-numeric: tabular-nums; }

  .code-block {
    background: #0F172A; color: #E2E8F0; border-radius: 8px; padding: 10px 14px;
    margin: 4px 0 8px; overflow-x: auto; font-family: Consolas, "Courier New", monospace;
    font-size: var(--fs-sm); line-height: 1.48;
  }
  .code-block pre { margin: 0; white-space: pre-wrap; word-break: break-word; }
  .code-block code { background: transparent; color: inherit; padding: 0; }
  .code-notes { font-size: var(--fs-sm); color: var(--text-muted); margin: 2px 0 6px; max-width: var(--measure); }
  .code-lab-fill { color: #FF6B6B; font-weight: 700; background: rgba(239, 68, 68, 0.16); border-radius: 2px; padding: 0 2px; }
  .code-lab-marker { color: #FCA5A5; font-weight: 700; font-size: 0.88em; }
  .code-lab-legend { display: inline-block; margin-left: 8px; padding: 1px 7px; font-size: 0.78em; font-weight: 600; color: #DC2626; background: #FEF2F2; border: 1px solid #FECACA; border-radius: 999px; vertical-align: middle; }
  html[data-theme="dark"] .code-lab-legend { color: #FCA5A5; background: rgba(239, 68, 68, 0.16); border-color: rgba(248, 113, 113, 0.4); }

  .tbl-title { font-size: var(--fs-sm); font-weight: 700; color: var(--accent-dark); margin: 10px 0 4px; }
  .warn-box {
    background: var(--danger-bg); border: none; border-left: 3.5px solid var(--danger-bd);
    padding: 9px 13px; margin: 9px 0 12px; border-radius: 0 6px 6px 0; font-size: var(--fs);
  }
  html[data-theme="dark"] .warn-box { border-left-color: var(--danger-bd); }
  .warn-lbl { display: block; font-weight: 700; color: var(--danger-fg); margin: 0 0 4px; font-size: var(--fs-sm); }
  .warn-ul { margin: 2px 0 0 18px; padding: 0; max-width: var(--measure); }

  .ex-box {
    background: var(--ex-bg); border: none; border-left: 3.5px solid var(--ex-bd);
    border-radius: 0 6px 6px 0; padding: 9px 13px; margin: 8px 0 12px;
  }
  .ex-title { font-weight: 700; color: var(--ex-fg); margin-bottom: 5px; font-size: var(--fs-sm); }
  .ex-body { font-size: var(--fs); max-width: var(--measure); }
  .ex-body p.body-p { margin: 0 0 5px; }
  .ex-body p.body-p:last-child { margin-bottom: 0; }

  .callout-box {
    border: none; border-left: 3.5px solid var(--accent);
    background: var(--surface-card); border-radius: 0 6px 6px 0;
    padding: 9px 13px; margin: 9px 0 12px; font-size: var(--fs);
  }
  .callout-head { font-weight: 700; font-size: var(--fs-sm); margin: 0 0 5px; color: var(--accent-dark); }
  .callout-box.callout-exam { background: var(--warn-bg); border-left-color: var(--warn-bd); }
  .callout-box.callout-exam .callout-head { color: var(--warn-fg); }
  .callout-box.callout-tip { background: var(--surface-card); border-left-color: var(--accent); }
  .callout-box.callout-tip .callout-head { color: var(--accent-dark); }
  .callout-box.callout-warn { background: var(--danger-bg); border-left-color: var(--danger-bd); }
  .callout-box.callout-warn .callout-head { color: var(--danger-fg); }
  .callout-box.callout-note { background: var(--ex-bg); border-left-color: var(--ex-bd); }
  .callout-box.callout-note .callout-head { color: var(--ex-fg); }

  /* Exercises (Inline, Textbook Refs & Optional Mock) */
  .inline-ex-block { margin-top: 10px; }
  .inline-ex-head {
    font-size: var(--fs-sm); font-weight: 700; color: #0369A1; margin-bottom: 6px;
    padding-left: 8px; border-left: 3px solid #0284C7;
  }
  .ex-ref-box {
    background: var(--warn-bg); border: 1px solid var(--border-soft); border-left: 3.5px solid var(--warn-bd);
    border-radius: 0 7px 7px 0; padding: 9px 13px; margin: 8px 0 12px;
  }
  .ex-ref-box.ex-ref-chapter { margin: 10px 0 16px; }
  .ex-ref-head { font-weight: 700; font-size: var(--fs-sm); color: var(--warn-fg); margin-bottom: 5px; }
  .ex-ref-list { margin: 2px 0 0 18px; padding: 0; max-width: var(--measure); }
  .ex-ref-item { margin-bottom: 4px; font-size: var(--fs); line-height: 1.55; }
  .ex-ref-item:last-child { margin-bottom: 0; }
  .ex-ref-title { font-weight: 600; color: var(--text); }
  .ex-ref-src {
    display: inline-block; margin-left: 6px; padding: 0 6px; border-radius: 4px;
    background: var(--surface); border: 1px solid var(--border); color: var(--text-muted);
    font-size: var(--fs-sm); font-weight: 500;
  }
  .ex-ref-note { display: inline-block; margin-left: 6px; font-size: var(--fs-sm); color: var(--text-muted); }
  .question-card {
    background: var(--surface-soft); border: 1px solid var(--border-soft); border-left: 4px solid var(--accent);
    border-radius: 0 8px 8px 0; padding: 12px 15px; margin-bottom: 12px;
  }
  .question-card.q-inline { border-left-color: #0284C7; background: var(--surface-soft); }
  .question-head {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
    gap: 8px; margin-bottom: 7px;
  }
  .q-badges { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
  .q-num { font-weight: 700; color: var(--accent-dark); font-size: var(--fs); font-variant-numeric: tabular-nums; }
  .q-type {
    background: #E0F2FE; color: #0369A1; font-size: var(--fs-sm); font-weight: 600;
    padding: 1px 7px; border-radius: 4px;
  }
  .q-stem { font-size: var(--fs); color: var(--text); margin-bottom: 6px; max-width: var(--measure); }
  .q-body-split { display: flex; gap: 12px; align-items: flex-start; }
  .q-body-main { flex: 1 1 58%; min-width: 0; }
  .q-side-fig { flex: 0 0 38%; max-width: 38%; min-width: 0; }
  .q-side-fig figure.q-fig-card { padding: 5px; }
  .q-side-fig figure.q-fig-card img { max-height: 190px; }
  .q-options { list-style: none; padding-left: 0; margin: 5px 0 8px; max-width: var(--measure); }
  .q-options li {
    padding: 4px 6px; margin-bottom: 2px; background: transparent;
    border: none; border-bottom: 1px solid var(--border-soft); border-radius: 0; font-size: var(--fs);
  }
  .q-options li:last-child { border-bottom: none; }
  .toggle-answer-btn {
    border: 1px solid var(--accent); background: var(--surface); color: var(--accent);
    border-radius: 6px; padding: 4px 10px; font-size: var(--fs-sm); font-weight: 600; cursor: pointer;
    transition: background-color 160ms var(--ease-out), color 160ms var(--ease-out);
  }
  .toggle-answer-btn:hover { background: var(--surface-card); }
  .answer-panel {
    display: none; margin-top: 8px; padding: 10px 13px;
    background: var(--surface-card); border: none; border-left: 3px solid var(--accent);
    border-radius: 0 6px 6px 0; font-size: var(--fs); max-width: var(--measure);
  }
  .question-card.is-open .answer-panel { display: block; }
  .ans-row { margin-bottom: 5px; }
  .ans-row:last-child { margin-bottom: 0; }
  .ans-label { font-weight: 700; color: var(--accent-dark); margin-right: 4px; }
  .ai-badge, .sup-badge {
    display: inline-block; font-size: var(--fs-sm); font-weight: 700; padding: 0 6px;
    border-radius: 4px; margin-right: 5px;
  }
  .ai-badge { background: var(--core-bg); color: var(--core-fg); border: none; }
  .sup-badge { background: #E0F2FE; color: #075985; border: none; }
  html[data-theme="dark"] .quiz-banner { background: #0C2D48; color: #7DD3FC; border-color: #0369A1; }
  html[data-theme="dark"] .inline-ex-head { color: #38BDF8; }
  html[data-theme="dark"] .ex-ref-box { background: var(--warn-bg); border-color: var(--border); border-left-color: var(--warn-bd); }
  html[data-theme="dark"] .ex-ref-src { background: var(--surface-soft); border-color: var(--border); color: var(--text-muted); }
  html[data-theme="dark"] .q-type { background: #0C2D48; color: #7DD3FC; }
  html[data-theme="dark"] .sup-badge { background: #0C2D48; color: #7DD3FC; }
  html[data-theme="dark"] .rel-ex-bar { background: #162032; border-color: #1E40AF; }
  html[data-theme="dark"] .rel-ex-lbl { color: #93C5FD; }
  html[data-theme="dark"] .rel-ex-chip { background: #1E3A5F; color: #BFDBFE; }
  html[data-theme="dark"] .rel-kp-chip { background: #0F291E; color: #86EFAC; }

  /* Bidirectional KP <-> Exercise Cross-Link Bar */
  .rel-ex-bar {
    margin-top: 8px; padding: 5px 10px; background: #EFF6FF; border: none; border-left: 3px solid #3B82F6;
    border-radius: 0 6px 6px 0; font-size: var(--fs-sm); display: flex; flex-wrap: wrap; align-items: center; gap: 6px;
  }
  .rel-ex-lbl { font-weight: 700; color: #1D4ED8; }
  .rel-ex-chip, .rel-kp-chip {
    display: inline-block; font-size: var(--fs-sm); font-weight: 600; padding: 1px 7px;
    border-radius: 4px; text-decoration: none; font-variant-numeric: tabular-nums;
  }
  .rel-ex-chip { background: #DBEAFE; color: #1E40AF; }
  .rel-ex-chip:hover { background: #BFDBFE; }
  .rel-kp-chip { background: #ECFDF5; color: #065F46; }
  .rel-kp-chip:hover { background: #D1FAE5; }

  /* Figures */
  .fig-row { margin: 8px 0 11px; }
  .fig-grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; align-items: start; }
  figure.fig-card {
    border: 1px solid var(--border-soft); border-radius: 7px; padding: 7px;
    background: var(--surface); text-align: center; min-width: 0; margin: 0;
  }
  figure.fig-card img {
    max-width: 100%; max-height: 280px; width: auto; height: auto;
    object-fit: contain; display: block; margin: 0 auto; cursor: zoom-in; border-radius: 3px;
  }
  .fig-single-normal { max-width: 78%; margin: 0 auto !important; }
  .fig-single-normal img { max-height: 300px; }
  .fig-single-compact { max-width: 58%; margin: 0 auto !important; }
  .fig-single-compact img { max-height: 250px; }
  .fig-full { border-color: var(--accent-border); background: var(--surface-card); }
  .fig-full img { max-height: 430px; }
  .fig-cap { font-size: var(--fs-sm); color: var(--text-muted); margin-top: 5px; line-height: 1.4; }
  .aux-tag {
    display: inline-block; background: var(--accent); color: #FFFFFF;
    font-size: var(--fs-sm); font-weight: 700; padding: 0 5px; border-radius: 3px; margin-right: 4px;
  }

  /* Tables */
  .table-wrap { overflow-x: auto; max-width: 100%; margin: 8px 0 12px; border-radius: 6px; border: 1px solid var(--border-soft); }
  table { width: 100%; border-collapse: collapse; font-size: var(--fs-sm); line-height: 1.5; font-variant-numeric: tabular-nums; }
  th { background: var(--accent); color: #FFFFFF; font-weight: 700; text-align: left; padding: 7px 9px; border: 1px solid var(--border-soft); }
  html[data-theme="dark"] th { background: #14532D; color: #F8FAFC; }
  td { padding: 6.5px 9px; border: 1px solid var(--border-soft); vertical-align: top; }
  tbody tr:nth-child(even) td { background: var(--surface-soft); }
  .chk-row.done td { opacity: 0.58; }
  .ex-chk { width: 16px; height: 16px; accent-color: var(--accent); cursor: pointer; }
  .jump-link { color: var(--accent); font-weight: 600; text-decoration: none; white-space: nowrap; }
  .jump-link:hover { text-decoration: underline; }
  .syl-links { display: flex; flex-wrap: wrap; gap: 4px; align-items: center; }
  .syl-col-num, .syl-th-num { width: 42px; text-align: center; white-space: nowrap; }
  .syl-col-num { font-weight: 700; color: var(--accent-dark); }
  .syl-col-jump, .syl-th-jump { width: 178px; }
  .syl-pg-link {
    display: inline-flex; align-items: center; padding: 2px 7px; border-radius: 999px;
    background: #F0FDFA; color: #0F766E; border: 1px solid #99F6E4;
    font-size: 12px; font-weight: 600; line-height: 1.35; white-space: nowrap;
    text-decoration: none !important; font-variant-numeric: tabular-nums;
  }
  .syl-pg-link:hover { background: #CCFBF1; border-color: #14B8A6; color: #115E59; text-decoration: none !important; }
  html[data-theme="dark"] .syl-pg-link { background: #0F292E; color: #5EEAD4; border-color: #115E59; }
  html[data-theme="dark"] .syl-pg-link:hover { background: #134E4A; color: #99F6E4; }
  .syl-pg-missing { font-size: 12px; color: var(--text-muted); }
  .sum-head-bar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin: 16px 0 8px; }
  .chk-progress { font-size: var(--fs-sm); font-weight: 700; color: var(--accent-dark); background: var(--surface-card); border: none; padding: 3px 10px; border-radius: 4px; font-variant-numeric: tabular-nums; }
  .syl-intro { font-size: var(--fs); background: var(--surface-card); border-left: 3.5px solid var(--accent); padding: 8px 12px; border-radius: 0 4px 4px 0; margin-bottom: 12px; max-width: var(--measure); }
  code { font-family: Consolas, "Courier New", monospace; background: var(--surface-soft); color: var(--accent-dark); padding: 1px 4px; border-radius: 3px; font-size: 0.9em; }

  @keyframes hitFlash {
    0% { box-shadow: 0 0 0 3px var(--accent); background: var(--accent-soft); }
    100% { box-shadow: none; background: transparent; }
  }
  .flash-hit { animation: hitFlash 1.7s ease-out; border-radius: 6px; }

  /* Lightbox & Utility */
  .lightbox { position: fixed; inset: 0; background: rgba(2, 6, 23, 0.9); display: none; flex-direction: column; z-index: 500; }
  .lightbox.open { display: flex; }
  .lb-bar { height: 48px; padding: 0 16px; display: flex; align-items: center; justify-content: space-between; color: #F8FAFC; background: rgba(15, 23, 42, 0.75); gap: 10px; }
  .lb-title { font-size: 13.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; min-width: 0; }
  .lb-ctrls { display: flex; gap: 6px; align-items: center; flex-shrink: 0; }
  .lb-btn { border: 1px solid #475569; background: #1E293B; color: #F8FAFC; padding: 4px 10px; border-radius: 5px; cursor: pointer; font-size: 13px; }
  .lb-btn:hover { background: #334155; }
  .lb-stage { flex: 1; overflow: hidden; display: flex; align-items: center; justify-content: center; cursor: grab; position: relative; }
  .lb-stage img { max-width: 92vw; max-height: 84vh; transform-origin: center center; user-select: none; -webkit-user-drag: none; filter: none !important; }
  .back-top { position: fixed; right: 20px; bottom: 22px; width: 40px; height: 40px; border-radius: 50%; border: 1px solid var(--border); background: var(--surface); color: var(--accent); font-size: 18px; font-weight: 700; cursor: pointer; box-shadow: var(--shadow); display: none; z-index: 80; }
  .back-top.show { display: block; }
  .resume-toast { position: fixed; right: 20px; bottom: 72px; background: var(--surface); border: 1px solid var(--accent); border-radius: 8px; padding: 8px 12px; box-shadow: 0 8px 24px rgba(0, 0, 0, 0.18); font-size: 12.5px; display: none; align-items: center; gap: 8px; z-index: 85; }
  .resume-toast.show { display: flex; }
  .sidebar-backdrop { display: none; position: fixed; inset: var(--topbar-h) 0 0 0; background: rgba(15, 23, 42, 0.45); z-index: 88; }

  @media (max-width: 1024px) {
    .menu-btn { display: inline-flex; }
    .brand-txt { display: none; }
    .sidebar { transform: translateX(-100%); width: 82vw; max-width: 320px; }
    body.drawer-open .sidebar { transform: translateX(0); }
    body.drawer-open .sidebar-backdrop { display: block; }
    .main-wrap { margin-left: 0; padding: 12px 10px 56px; }
    .content-container { padding: 16px 14px; border-radius: 8px; }
  }
  @media (max-width: 640px) {
    .topbar {
      height: auto; min-height: 54px; padding: 6px 8px;
      gap: 6px 4px; flex-wrap: wrap; align-content: center;
      max-width: 100%;
    }
    .brand { display: none; }
    .toolbar-actions {
      gap: 4px; flex: 1 1 0%; justify-content: flex-end;
      flex-wrap: wrap; min-width: 0;
    }
    .btn { padding: 3.5px 5.5px; font-size: 11.5px; }
    .seg-group .btn { padding: 3.5px 5.5px; }
    .hide-xs { display: none; }
    .search-wrap { min-width: 0; flex: 1 0 100%; max-width: 100%; margin-left: 0; }
    .search-input { height: 30px; font-size: 12.5px; padding: 0 24px 0 8px; }
    .cover-title { font-size: 21px; }
    .cover-stats, .fig-grid-2 { grid-template-columns: 1fr; }
    .stat-card { padding: 6px 2px; }
    .stat-card + .stat-card { border-left: none; border-top: 1px solid var(--border-soft); }
    .q-body-split { flex-direction: column; }
    .q-side-fig { flex: none; max-width: 100%; width: 100%; }
    .fig-single-normal, .fig-single-compact { max-width: 100%; }
  }

  @media (prefers-reduced-motion: reduce) {
    html { scroll-behavior: auto; }
    .btn, .toggle-answer-btn, .sidebar, .toc-tog, .progress-line, .flash-hit {
      transition: none !important;
      animation: none !important;
    }
  }

  /* ==================== PDF-FIRST STARNOTE PRINT STYLESHEET ==================== */
  @page {
    size: A4 portrait;
    margin: 16mm 14mm;
  }
  @media print {
    html, body {
      background: #FFFFFF !important;
      color: #111827 !important;
      font-size: 9.2pt;
      line-height: 1.48;
    }
    p, li { orphans: 2; widows: 2; }
    .topbar, .progress-line, .sidebar, .sidebar-backdrop, .lightbox,
    .back-top, .resume-toast, .core-banner, .quiz-banner, .toggle-answer-btn, .no-print {
      display: none !important;
    }
    .print-only { display: table-cell !important; }
    .layout { display: block !important; padding-top: 0 !important; }
    .main-wrap { margin-left: 0 !important; padding: 0 !important; }
    .content-container {
      max-width: 100% !important; border: none !important; box-shadow: none !important;
      padding: 0 !important; border-radius: 0 !important;
    }
    :root { --measure: 100% !important; }
    .kp-block-body, .sec-summary, p.body-p, .kp-list, .kp-olist,
    .kp-plain-list, .cover-sub, .ch-syl-ul, .warn-ul, .ex-ref-list, .syl-intro,
    .ex-body, .q-stem, .q-options, .answer-panel, .steps-box, .code-notes {
      max-width: 100% !important;
    }
    .pdf-anchor {
      display: block !important;
      font-size: 3pt !important;
      line-height: 3pt !important;
      height: 3pt !important;
      color: #FEFEFE !important;
      margin: 0 !important; padding: 0 !important;
      break-after: avoid; page-break-after: avoid;
    }
    .cover-hero {
      padding: 4px 0 12px !important; margin-bottom: 12px !important;
      border-bottom: 1.5px solid #14532D !important;
    }
    .cover-title { font-size: 19pt !important; margin-bottom: 4px !important; letter-spacing: -0.02em !important; }
    .cover-sub { font-size: 9.2pt !important; margin-bottom: 10px !important; }
    .cover-stats {
      gap: 0 !important;
      border-top: 1px solid #CBD5E1 !important;
      border-bottom: 1px solid #CBD5E1 !important;
      padding: 6px 0 !important;
    }
    .stat-card { padding: 2px 10px !important; border: none !important; background: transparent !important; }
    .stat-card:first-child { padding-left: 2px !important; }
    .stat-card + .stat-card { border-left: 1px solid #CBD5E1 !important; }
    .stat-v { font-size: 11.5pt !important; }
    .stat-k, .stat-d { font-size: 8.2pt !important; }

    .chapter-block {
      break-before: page; page-break-before: always;
      border-bottom: none !important; margin-bottom: 0 !important; padding-bottom: 0 !important;
    }
    .cover-hero.chapter-block,
    .chapter-block.is-first-block { break-before: auto !important; page-break-before: auto !important; }
    h1.ch-title { font-size: 15.5pt !important; letter-spacing: -0.015em !important; padding-bottom: 5px !important; margin: 0 0 8px !important; }
    .ppt-range-line { font-size: 8.2pt !important; margin-bottom: 8px !important; }
    .ch-syllabus-card { padding: 7px 11px !important; margin-bottom: 10px !important; border: none !important; border-left: 3pt solid #D97706 !important; border-radius: 0 4px 4px 0 !important; }
    .ch-syl-head { font-size: 9.2pt !important; margin-bottom: 4px !important; }
    .ch-syl-ul { font-size: 9.2pt !important; margin: 2px 0 4px 16px !important; }
    .ch-syl-exam, .named-lbl { font-size: 8.2pt !important; }

    h2.sec-title, h2.sum-sec {
      font-size: 11.5pt !important; letter-spacing: -0.015em !important;
      margin: 13px 0 8px !important; padding: 4.5px 10px !important;
      color: #0F172A !important;
    }
    .sec-summary { font-size: 9.2pt !important; margin: 0 0 7px !important; }
    h3.kp-title, h3.sub-title {
      font-size: 9.2pt !important; font-weight: 700 !important;
      margin: 9px 0 5px !important; padding-bottom: 0 !important;
      border-bottom: none !important; color: #0F172A !important;
    }
    h3.sub-title { padding-bottom: 2px !important; border-bottom: 1px solid #E2E8F0 !important; color: #14532D !important; }
    .kp-wrap { margin-bottom: 11px !important; padding-bottom: 8px !important; }
    p.body-p { margin: 0 0 4px !important; }
    .kp-block { margin: 5px 0 7px !important; }
    .kp-subhead { font-size: 9.2pt !important; margin: 0 0 3px !important; }
    .kp-subhead::before { width: 3px !important; height: 10.5px !important; }
    .kp-block-body p, .kp-block-body p.body-p { margin: 0 0 3.5px !important; }
    .kp-block-body p:last-child, .kp-block-body p.body-p:last-child { margin-bottom: 0 !important; }
    .kp-list, .kp-olist { margin: 2px 0 5px 20px !important; }
    .kp-list li, .kp-olist li { margin-bottom: 2px !important; }
    .kp-plain-list { margin: 2px 0 5px 2px !important; }
    .kp-plain-list li { margin-bottom: 2px !important; }
    .badge { font-size: 8.2pt !important; padding: 0.5px 5px !important; border: none !important; }
    .badge-src { padding: 0 2px !important; background: transparent !important; }

    h1, h2, h3, h4, .ch-title, .sec-title, .sum-sec, .kp-title, .tbl-title, .inline-ex-head,
    .kp-subhead, .warn-lbl, .formula-lbl, .callout-head {
      break-after: avoid; page-break-after: avoid;
    }
    .question-card, tr, .formula-box, figure.fig-card, .warn-box, .ex-box, .callout-box,
    .ch-syllabus-card, .steps-list li, .rel-ex-bar {
      break-inside: avoid; page-break-inside: avoid;
    }
    .steps-box, .code-block, table { break-inside: auto; page-break-inside: auto; }
    .table-wrap { overflow: visible !important; margin: 5px 0 8px !important; border-radius: 3px !important; border-color: #CBD5E1 !important; }
    table { font-size: 8.2pt !important; line-height: 1.38 !important; }
    thead { display: table-header-group; }
    th, td { padding: 4px 7px !important; border: 1px solid #CBD5E1 !important; }
    .syl-col-num, .syl-th-num { width: 32px !important; }
    .syl-col-jump, .syl-th-jump { width: 136px !important; }
    .syl-outline-tbl th, .syl-outline-tbl td { padding: 3.5px 6px !important; }
    .syl-pg-link {
      padding: 1px 5.5px !important; font-size: 7.6pt !important; line-height: 1.25 !important;
      background: #F0FDFA !important; color: #0F766E !important; border: 0.6pt solid #5EEAD4 !important;
      text-decoration: none !important;
    }

    .steps-box { padding: 2px 0 2px 9px !important; margin: 3px 0 6px !important; border: none !important; border-left: 1.5pt solid #CBD5E1 !important; background: transparent !important; }
    .steps-list li { gap: 7px !important; margin-bottom: 4px !important; }
    .step-num { min-width: 17px !important; height: 17px !important; font-size: 8.2pt !important; }
    .formula-box { padding: 6px 10px !important; margin: 5px 0 8px !important; font-size: 9.2pt !important; border: none !important; border-left: 3pt solid #1D4ED8 !important; }
    .formula-lbl { font-size: 8.2pt !important; }
    .code-block {
      background: #F1F5F9 !important; color: #0F172A !important;
      border: 1px solid #CBD5E1 !important; padding: 6px 9px !important;
      font-size: 8.2pt !important; line-height: 1.36 !important;
    }
    .code-notes, .tbl-title { font-size: 8.2pt !important; }
    .code-lab-fill { color: #DC2626 !important; font-weight: 700 !important; background: rgba(220, 38, 38, 0.08) !important; border-radius: 1.5px; padding: 0 1px; }
    .code-lab-marker { color: #991B1B !important; font-weight: 700 !important; font-size: 7.4pt !important; background: #FEE2E2 !important; border-radius: 2px; padding: 0 2px; }
    .code-lab-legend { font-size: 7.4pt !important; padding: 0.5px 5px !important; color: #DC2626 !important; background: #FEF2F2 !important; border: 0.6pt solid #FCA5A5 !important; }
    .warn-box, .ex-box, .callout-box { padding: 6px 10px !important; margin: 5px 0 8px !important; font-size: 9.2pt !important; border: none !important; }
    .warn-box, .callout-box.callout-warn { border-left: 3pt solid #DC2626 !important; }
    .ex-box, .callout-box.callout-note { border-left: 3pt solid #1D4ED8 !important; }
    .callout-box.callout-tip { border-left: 3pt solid #14532D !important; }
    .callout-box.callout-exam { border-left: 3pt solid #D97706 !important; }
    .warn-lbl, .callout-head, .ex-title { font-size: 9.2pt !important; margin-bottom: 3px !important; }
    .ex-body { font-size: 9.2pt !important; }

    .inline-ex-head { font-size: 9.2pt !important; }
    .ex-ref-box {
      padding: 6px 10px !important; margin: 5px 0 8px !important; font-size: 9.2pt !important;
      border: none !important; border-left: 3pt solid #D97706 !important;
      break-inside: avoid; page-break-inside: avoid;
    }
    .ex-ref-head { font-size: 9.2pt !important; margin-bottom: 3px !important; break-after: avoid; page-break-after: avoid; }
    .ex-ref-list { margin: 2px 0 0 18px !important; max-width: 100% !important; }
    .ex-ref-item { font-size: 9.2pt !important; margin-bottom: 2px !important; }
    .ex-ref-src, .ex-ref-note { font-size: 8.2pt !important; }
    .question-card { padding: 7px 10px !important; margin-bottom: 7px !important; border-radius: 0 5px 5px 0 !important; border-color: #E2E8F0 !important; border-left: 3pt solid #14532D !important; }
    .question-card.q-inline { border-left-color: #0284C7 !important; }
    .question-head { margin-bottom: 4px !important; }
    .q-num { font-size: 9.2pt !important; }
    .q-type { font-size: 8.2pt !important; }
    .q-stem { font-size: 9.2pt !important; margin-bottom: 4px !important; }
    .q-body-split { display: flex !important; gap: 8px !important; align-items: flex-start !important; }
    .q-body-main { flex: 1 1 60% !important; min-width: 0 !important; }
    .q-side-fig { flex: 0 0 37% !important; max-width: 37% !important; min-width: 0 !important; }
    .q-side-fig figure.q-fig-card { padding: 4px !important; }
    .q-side-fig figure.q-fig-card img { max-height: 44mm !important; }
    .kp-lead { margin: 2px 0 6px !important; }
    .q-options { margin: 3px 0 5px !important; }
    .q-options li { padding: 2px 4px !important; margin-bottom: 2px !important; font-size: 9.2pt !important; border-bottom-color: #E2E8F0 !important; }
    .answer-panel {
      display: block !important; margin-top: 5px !important; padding: 6px 9px !important; font-size: 9.2pt !important;
      border: none !important; border-left: 2.5pt solid #14532D !important;
    }
    .ans-row { margin-bottom: 3px !important; }
    .rel-ex-bar { padding: 3px 8px !important; font-size: 8.2pt !important; margin-top: 5px !important; border: none !important; border-left: 2.5pt solid #3B82F6 !important; }
    .rel-ex-chip, .rel-kp-chip, .ai-badge, .sup-badge { font-size: 8.2pt !important; padding: 0.5px 5px !important; border: none !important; }

    .fig-row { margin: 5px 0 7px !important; }
    .fig-grid-2 { display: flex !important; flex-wrap: nowrap !important; gap: 8px !important; }
    .fig-grid-2 figure.fig-card { flex: 1 1 50% !important; max-width: calc(50% - 4px) !important; padding: 5px !important; }
    .fig-grid-2 figure.fig-card img { max-height: 56mm !important; }
    figure.fig-card { padding: 5px 7px !important; border-color: #E2E8F0 !important; }
    figure.fig-card img { max-height: 66mm !important; }
    .fig-single-normal { max-width: 82% !important; }
    .fig-single-compact { max-width: 58% !important; margin: 0 auto !important; }
    .fig-single-compact img { max-height: 56mm !important; }
    .fig-full img { max-height: 90mm !important; }
    .fig-cap, .aux-tag { font-size: 8.2pt !important; margin-top: 3px !important; line-height: 1.3 !important; }

    .hl-red, .hl-underline, th, .badge, .step-num, .aux-tag,
    .ch-syllabus-card, .formula-box, .warn-box, .callout-box, .kp-subhead::before,
    .answer-panel, .question-card, h2.sec-title, .ai-badge, .sup-badge,
    .rel-ex-bar, .rel-ex-chip, .rel-kp-chip, .q-type, .syl-pg-link, .ex-ref-box, .ex-ref-src {
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
  }
</style>
</head>
<body<!--__BODY_CLASS__-->>

<header class="topbar no-print">
  <button class="btn menu-btn" id="menuBtn" type="button" title="展开或收起左侧章节目录" aria-expanded="true">☰ 目录</button>
  <div class="brand"><span>📘</span><span class="brand-txt"><!--__BRAND_TEXT__--></span></div>

  <div class="toolbar-actions">
    <button class="btn" id="coreToggleBtn" type="button" title="仅显示大纲核心重点与点名习题">★ 只看重点</button>
    <!--__QUIZ_BTNS__-->
    <div class="seg-group" id="themeSeg" role="group" aria-label="配色主题">
      <button class="btn" type="button" data-theme-opt="light" title="清爽主题">☀<span class="hide-xs"> 清爽</span></button>
      <button class="btn" type="button" data-theme-opt="sepia" title="护眼主题">📜<span class="hide-xs"> 护眼</span></button>
      <button class="btn" type="button" data-theme-opt="dark" title="暗黑主题">🌙<span class="hide-xs"> 暗黑</span></button>
    </div>
    <div class="seg-group hide-xs" role="group" aria-label="正文字号">
      <button class="btn" id="fontDecBtn" type="button" title="减小字号">A-</button>
      <button class="btn" id="fontIncBtn" type="button" title="增大字号">A+</button>
    </div>
  </div>

  <div class="search-wrap">
    <input class="search-input" id="searchInput" type="search" placeholder="搜索知识点 / 习题 / 术语 ( / )" autocomplete="off">
    <button class="search-clear" id="searchClear" type="button">×</button>
    <div class="search-results" id="searchResults"></div>
  </div>
</header>
<div class="progress-line no-print" id="progressLine"></div>
<div class="sidebar-backdrop no-print" id="sidebarBackdrop"></div>

<div class="layout">
  <aside class="sidebar no-print" id="sidebar">
    <div class="sidebar-head">
      <span style="font-weight:700; color:var(--accent-dark);">章节大纲目录</span>
      <div style="display:flex; gap:4px;">
        <button id="expandAllBtn" type="button">全展开</button>
        <button id="collapseAllBtn" type="button">全折叠</button>
      </div>
    </div>
    <nav class="sidebar-nav" id="sidebarNav">
      <!--__TOC_NAV__-->
    </nav>
  </aside>

  <main class="main-wrap">
    <div class="content-container" id="contentRoot">
      <div class="core-banner no-print">
        <span><!--__CORE_BANNER_TEXT__--></span>
        <button class="btn" id="exitCoreBtn" type="button">恢复全书内容</button>
      </div>
      <div class="quiz-banner no-print">
        <span>📝 当前处于「只看习题刷题模式」：已集中展示全书随堂与模拟练习题（含书本自查，默认隐藏答案，可单题或一键展开）</span>
        <button class="btn" id="exitQuizBtn" type="button">返回完整笔记</button>
      </div>
      <!--__MAIN_CONTENT__-->
    </div>
  </main>
</div>

<button class="back-top no-print" id="backTopBtn" type="button" title="返回顶部">↑</button>
<div class="resume-toast no-print" id="resumeToast">
  <span id="resumeText">检测到上次阅读进度</span>
  <button class="btn active" id="resumeGoBtn" type="button">继续</button>
  <button class="btn" id="resumeCloseBtn" type="button">×</button>
</div>

<div class="lightbox no-print" id="lightbox" role="dialog" aria-modal="true">
  <div class="lb-bar">
    <div class="lb-title" id="lbTitle">图片预览</div>
    <div class="lb-ctrls">
      <button class="lb-btn" id="lbPrev" type="button">← 上一张</button>
      <button class="lb-btn" id="lbNext" type="button">下一张 →</button>
      <button class="lb-btn" id="lbZoomOut" type="button">-</button>
      <button class="lb-btn" id="lbZoomReset" type="button">100%</button>
      <button class="lb-btn" id="lbZoomIn" type="button">+</button>
      <button class="lb-btn" id="lbClose" type="button">关闭 (ESC)</button>
    </div>
  </div>
  <div class="lb-stage" id="lbStage">
    <img id="lbImg" src="" alt="">
  </div>
</div>

<script>
(function () {
  if (document.body.classList.contains("pdf-export")) return;

  const STORE_KEY = __STORE_KEY_JS__;
  const CHK_KEY = __CHK_KEY_JS__;
  const themes = ["light", "sepia", "dark"];

  let state = { theme: "light", fs: 15.5, coreOnly: false, quizOnly: false, sidebarCollapsed: false, scrollY: 0, lastLabel: "" };
  try {
    const saved = JSON.parse(localStorage.getItem(STORE_KEY) || "null");
    if (saved) state = Object.assign(state, saved);
  } catch (e) {}

  function saveState() {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (e) {}
  }

  function applyTheme(t) {
    state.theme = themes.includes(t) ? t : "light";
    if (state.theme === "light") document.documentElement.removeAttribute("data-theme");
    else document.documentElement.setAttribute("data-theme", state.theme);
    document.querySelectorAll("#themeSeg [data-theme-opt]").forEach((btn) => {
      const active = btn.getAttribute("data-theme-opt") === state.theme;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-pressed", active ? "true" : "false");
    });
  }

  function applyFontSize(fs) {
    state.fs = Math.min(20, Math.max(13, fs));
    document.documentElement.style.setProperty("--fs", state.fs + "px");
  }

  function applyCoreOnly(on) {
    state.coreOnly = !!on;
    if (state.coreOnly) {
      state.quizOnly = false;
      document.body.classList.remove("quiz-only");
      const qb = document.getElementById("quizOnlyBtn");
      if (qb) qb.classList.remove("active");
    }
    document.body.classList.toggle("core-only", state.coreOnly);
    const cb = document.getElementById("coreToggleBtn");
    if (cb) cb.classList.toggle("active", state.coreOnly);
  }

  function applyQuizOnly(on) {
    state.quizOnly = !!on;
    if (state.quizOnly) {
      state.coreOnly = false;
      document.body.classList.remove("core-only");
      const cb = document.getElementById("coreToggleBtn");
      if (cb) cb.classList.remove("active");
    }
    document.body.classList.toggle("quiz-only", state.quizOnly);
    const qb = document.getElementById("quizOnlyBtn");
    if (qb) qb.classList.toggle("active", state.quizOnly);
  }

  applyTheme(state.theme);
  applyFontSize(state.fs);
  applyCoreOnly(state.coreOnly);
  applyQuizOnly(state.quizOnly);

  const topbarEl = document.querySelector(".topbar");
  function syncTopbarHeight() {
    if (!topbarEl) return;
    const h = Math.ceil(topbarEl.getBoundingClientRect().height);
    if (h > 0) document.documentElement.style.setProperty("--topbar-h", h + "px");
  }
  syncTopbarHeight();
  window.addEventListener("resize", syncTopbarHeight, { passive: true });

  document.querySelectorAll("#themeSeg [data-theme-opt]").forEach((btn) => {
    btn.addEventListener("click", () => {
      applyTheme(btn.getAttribute("data-theme-opt"));
      saveState();
    });
  });
  document.getElementById("fontDecBtn").addEventListener("click", () => { applyFontSize(state.fs - 1); saveState(); });
  document.getElementById("fontIncBtn").addEventListener("click", () => { applyFontSize(state.fs + 1); saveState(); });
  document.getElementById("coreToggleBtn").addEventListener("click", () => { applyCoreOnly(!state.coreOnly); saveState(); });
  document.getElementById("exitCoreBtn").addEventListener("click", () => { applyCoreOnly(false); saveState(); });

  const quizOnlyBtn = document.getElementById("quizOnlyBtn");
  const exitQuizBtn = document.getElementById("exitQuizBtn");
  if (quizOnlyBtn) quizOnlyBtn.addEventListener("click", () => { applyQuizOnly(!state.quizOnly); saveState(); });
  if (exitQuizBtn) exitQuizBtn.addEventListener("click", () => { applyQuizOnly(false); saveState(); });

  // Single-question & global answer toggle
  let allAnswersOpen = false;
  const toggleAllAnsBtn = document.getElementById("toggleAllAnsBtn");
  document.querySelectorAll(".toggle-answer-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const card = btn.closest(".question-card");
      if (!card) return;
      const open = card.classList.toggle("is-open");
      btn.textContent = open ? "收起答案与解析" : "查看参考答案与解析";
    });
  });
  if (toggleAllAnsBtn) {
    toggleAllAnsBtn.addEventListener("click", () => {
      allAnswersOpen = !allAnswersOpen;
      document.querySelectorAll(".question-card").forEach((card) => {
        card.classList.toggle("is-open", allAnswersOpen);
        const btn = card.querySelector(".toggle-answer-btn");
        if (btn) btn.textContent = allAnswersOpen ? "收起答案与解析" : "查看参考答案与解析";
      });
      toggleAllAnsBtn.classList.toggle("active", allAnswersOpen);
      toggleAllAnsBtn.textContent = allAnswersOpen ? "隐藏答案" : "展开答案";
    });
  }

  const menuBtn = document.getElementById("menuBtn");
  const backdrop = document.getElementById("sidebarBackdrop");
  function applySidebarCollapsed(collapsed) {
    state.sidebarCollapsed = !!collapsed;
    document.body.classList.toggle("sidebar-collapsed", state.sidebarCollapsed);
    if (menuBtn) {
      menuBtn.title = state.sidebarCollapsed ? "展开左侧目录" : "收起左侧目录";
      menuBtn.classList.toggle("active", !state.sidebarCollapsed && window.innerWidth > 1024);
    }
  }
  applySidebarCollapsed(!!state.sidebarCollapsed);
  function closeDrawer() { document.body.classList.remove("drawer-open"); }
  menuBtn.addEventListener("click", () => {
    if (window.innerWidth <= 1024) {
      document.body.classList.toggle("drawer-open");
    } else {
      applySidebarCollapsed(!state.sidebarCollapsed);
      saveState();
    }
  });
  window.addEventListener("resize", () => {
    if (menuBtn) menuBtn.classList.toggle("active", !state.sidebarCollapsed && window.innerWidth > 1024);
  }, { passive: true });
  backdrop.addEventListener("click", closeDrawer);

  function ensureTargetVisible(targetEl) {
    if (!targetEl) return;
    if (targetEl.offsetParent === null) {
      if (state.coreOnly) applyCoreOnly(false);
      if (state.quizOnly) applyQuizOnly(false);
      saveState();
    }
  }

  const sidebarNav = document.getElementById("sidebarNav");
  sidebarNav.addEventListener("click", (e) => {
    const tog = e.target.closest(".toc-tog");
    if (tog) {
      const grp = tog.closest(".toc-l1, .toc-l2");
      if (grp) grp.classList.toggle("open");
      return;
    }
    const link = e.target.closest(".toc-link");
    if (link) {
      const targetEl = document.getElementById(link.getAttribute("data-target"));
      ensureTargetVisible(targetEl);
      const l1 = link.closest(".toc-l1");
      if (l1) l1.classList.add("open");
      closeDrawer();
    }
  });

  document.getElementById("contentRoot").addEventListener("click", (e) => {
    const jlink = e.target.closest("a.jump-link[href^='#']");
    if (!jlink) return;
    const targetEl = document.getElementById(jlink.getAttribute("href").slice(1));
    if (targetEl) {
      e.preventDefault();
      ensureTargetVisible(targetEl);
      targetEl.scrollIntoView({ behavior: "smooth", block: "start" });
      targetEl.classList.remove("flash-hit");
      void targetEl.offsetWidth;
      targetEl.classList.add("flash-hit");
    }
  });

  const firstL1 = sidebarNav.querySelector(".toc-l1[data-group^='ch-']");
  if (firstL1) firstL1.classList.add("open");

  document.getElementById("expandAllBtn").addEventListener("click", () => {
    sidebarNav.querySelectorAll(".toc-l1, .toc-l2").forEach((el) => el.classList.add("open"));
  });
  document.getElementById("collapseAllBtn").addEventListener("click", () => {
    sidebarNav.querySelectorAll(".toc-l1, .toc-l2").forEach((el) => el.classList.remove("open"));
  });

  const progressLine = document.getElementById("progressLine");
  const backTopBtn = document.getElementById("backTopBtn");
  const tocLinks = Array.from(sidebarNav.querySelectorAll(".toc-link"));
  const spyTargets = [];
  tocLinks.forEach((a) => {
    const el = document.getElementById(a.getAttribute("data-target"));
    if (el) spyTargets.push({ el, a });
  });

  let scrollTimer = null;
  function onScroll() {
    const docH = document.documentElement.scrollHeight - window.innerHeight;
    const pct = docH > 0 ? Math.min(100, Math.max(0, (window.scrollY / docH) * 100)) : 0;
    progressLine.style.width = pct.toFixed(1) + "%";
    backTopBtn.classList.toggle("show", window.scrollY > 450);

    clearTimeout(scrollTimer);
    scrollTimer = setTimeout(() => {
      const topLimit = window.scrollY + 110;
      let activeItem = null;
      for (let i = 0; i < spyTargets.length; i++) {
        const it = spyTargets[i];
        if (it.el.offsetParent === null) continue;
        const elTop = it.el.getBoundingClientRect().top + window.scrollY;
        if (elTop <= topLimit) activeItem = it;
        else break;
      }
      tocLinks.forEach((a) => a.classList.remove("active"));
      if (activeItem) {
        activeItem.a.classList.add("active");
        const p1 = activeItem.a.closest(".toc-l1");
        const p2 = activeItem.a.closest(".toc-l2");
        if (p1) p1.classList.add("open");
        if (p2) p2.classList.add("open");
        state.lastLabel = activeItem.a.textContent.trim();
      }
      state.scrollY = Math.round(window.scrollY);
      saveState();
    }, 120);
  }
  window.addEventListener("scroll", onScroll, { passive: true });
  backTopBtn.addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));

  if (state.scrollY > 360) {
    const toast = document.getElementById("resumeToast");
    document.getElementById("resumeText").textContent = "上次读到：" + (state.lastLabel ? state.lastLabel.slice(0, 20) : "第 " + state.scrollY + "px");
    toast.classList.add("show");
    document.getElementById("resumeGoBtn").addEventListener("click", () => {
      window.scrollTo({ top: state.scrollY, behavior: "smooth" });
      toast.classList.remove("show");
    });
    document.getElementById("resumeCloseBtn").addEventListener("click", () => toast.classList.remove("show"));
    setTimeout(() => toast.classList.remove("show"), 12000);
  }

  let chkState = {};
  try { chkState = JSON.parse(localStorage.getItem(CHK_KEY) || "{}"); } catch (e) {}
  const chks = Array.from(document.querySelectorAll(".ex-chk"));
  function updateChkProgress() {
    const doneCnt = chks.filter((c) => c.checked).length;
    const pill = document.getElementById("chkProgress");
    if (pill) pill.textContent = `已打卡 ${doneCnt} / ${chks.length}`;
  }
  chks.forEach((c) => {
    const cid = c.getAttribute("data-chk-id");
    if (chkState[cid]) {
      c.checked = true;
      const tr = c.closest("tr");
      if (tr) tr.classList.add("done");
    }
    c.addEventListener("change", () => {
      chkState[cid] = c.checked;
      const tr = c.closest("tr");
      if (tr) tr.classList.toggle("done", c.checked);
      try { localStorage.setItem(CHK_KEY, JSON.stringify(chkState)); } catch (e) {}
      updateChkProgress();
    });
  });
  updateChkProgress();

  const searchInput = document.getElementById("searchInput");
  const searchClear = document.getElementById("searchClear");
  const searchResults = document.getElementById("searchResults");
  let searchDocs = null;

  function extractPlainText(el) {
    const parts = [];
    const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = tw.nextNode())) {
      const t = node.nodeValue.trim();
      if (t) parts.push(t);
    }
    return parts.join(" ").replace(/\s+/g, " ").trim();
  }

  function ensureSearchIndex() {
    if (searchDocs) return searchDocs;
    searchDocs = [];
    document.querySelectorAll(".search-unit").forEach((el, idx) => {
      if (!el.id) el.id = "su-" + idx;
      const rawText = extractPlainText(el);
      searchDocs.push({
        id: el.id,
        title: el.getAttribute("data-title") || rawText.slice(0, 40),
        crumb: el.getAttribute("data-crumb") || "",
        text: rawText,
        lower: rawText.toLowerCase(),
        titleLower: (el.getAttribute("data-title") || "").toLowerCase(),
        el: el,
      });
    });
    return searchDocs;
  }

  function escHtml(s) {
    return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }

  function highlightText(rawText, reHighlight) {
    reHighlight.lastIndex = 0;
    let out = "", last = 0, m;
    while ((m = reHighlight.exec(rawText)) !== null) {
      if (!m[0]) break;
      out += escHtml(rawText.slice(last, m.index));
      out += "<mark>" + escHtml(m[0]) + "</mark>";
      last = m.index + m[0].length;
    }
    out += escHtml(rawText.slice(last));
    return out;
  }

  function runSearch(q) {
    const trimmed = q.trim();
    searchClear.style.display = trimmed ? "block" : "none";
    if (!trimmed) {
      searchResults.classList.remove("open");
      searchResults.innerHTML = "";
      return;
    }
    const docs = ensureSearchIndex();
    const terms = trimmed.toLowerCase().split(/\s+/).filter(Boolean);
    const hits = [];
    for (let i = 0; i < docs.length; i++) {
      const d = docs[i];
      if (terms.every((t) => d.lower.includes(t))) {
        const score = terms.every((t) => d.titleLower.includes(t)) ? 2 : 1;
        hits.push({ doc: d, score });
      }
    }
    hits.sort((a, b) => b.score - a.score);
    const shown = hits.slice(0, 40);
    if (!shown.length) {
      searchResults.innerHTML = `<div class="sr-head">未找到匹配 “${escHtml(trimmed)}” 的内容</div>`;
      searchResults.classList.add("open");
      return;
    }
    const reHighlight = new RegExp("(" + terms.map((t) => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|") + ")", "ig");
    const htmlList = [`<div class="sr-head">共命中 ${hits.length} 处${hits.length > 40 ? "（显示前 40 条）" : ""}</div>`];
    shown.forEach(({ doc }) => {
      const pos = doc.lower.indexOf(terms[0]);
      const start = Math.max(0, pos - 24);
      const snipRaw = (start > 0 ? "…" : "") + doc.text.slice(start, start + 100) + (start + 100 < doc.text.length ? "…" : "");
      htmlList.push(
        `<div class="sr-item" data-jump="${escHtml(doc.id)}">` +
        `<div class="sr-title">${highlightText(doc.title, reHighlight)}</div>` +
        `<div class="sr-crumb">${escHtml(doc.crumb)}</div>` +
        `<div class="sr-snip">${highlightText(snipRaw, reHighlight)}</div>` +
        `</div>`
      );
    });
    searchResults.innerHTML = htmlList.join("");
    searchResults.classList.add("open");
  }

  let searchDebounce = null;
  searchInput.addEventListener("focus", ensureSearchIndex);
  searchInput.addEventListener("input", () => {
    clearTimeout(searchDebounce);
    searchDebounce = setTimeout(() => runSearch(searchInput.value), 110);
  });
  searchClear.addEventListener("click", () => { searchInput.value = ""; runSearch(""); searchInput.focus(); });
  searchResults.addEventListener("click", (e) => {
    const item = e.target.closest(".sr-item");
    if (!item) return;
    const el = document.getElementById(item.getAttribute("data-jump"));
    if (el) {
      ensureTargetVisible(el);
      searchResults.classList.remove("open");
      el.scrollIntoView({ behavior: "smooth", block: "start" });
      el.classList.remove("flash-hit");
      void el.offsetWidth;
      el.classList.add("flash-hit");
    }
  });
  document.addEventListener("click", (e) => {
    if (!e.target.closest(".search-wrap")) searchResults.classList.remove("open");
  });

  const lb = document.getElementById("lightbox");
  const lbImg = document.getElementById("lbImg");
  const lbTitle = document.getElementById("lbTitle");
  const lbStage = document.getElementById("lbStage");
  const lbZoomReset = document.getElementById("lbZoomReset");
  const allImgs = Array.from(document.querySelectorAll(".fig-card img"));
  let activeImgs = allImgs, curImgIdx = 0, scale = 1, tx = 0, ty = 0, dragging = false, startX = 0, startY = 0;

  function applyTransform() {
    lbImg.style.transform = `translate(${tx}px, ${ty}px) scale(${scale})`;
    lbZoomReset.textContent = Math.round(scale * 100) + "%";
    lbStage.style.cursor = scale > 1 ? (dragging ? "grabbing" : "grab") : "default";
  }
  function showLightbox(idx) {
    if (!activeImgs.length) return;
    curImgIdx = (idx + activeImgs.length) % activeImgs.length;
    const img = activeImgs[curImgIdx];
    lbImg.src = img.getAttribute("src");
    const aux = img.getAttribute("data-aux");
    const cap = img.getAttribute("data-cap") || "图片预览";
    lbTitle.textContent = `[${curImgIdx + 1}/${activeImgs.length}] ` + (aux ? `【${aux}】` : "") + cap;
    scale = 1; tx = 0; ty = 0;
    applyTransform();
    lb.classList.add("open");
  }
  allImgs.forEach((img) => {
    img.addEventListener("click", () => {
      activeImgs = allImgs.filter((el) => el.offsetParent !== null);
      if (!activeImgs.length) activeImgs = allImgs;
      const vIdx = activeImgs.indexOf(img);
      showLightbox(vIdx >= 0 ? vIdx : 0);
    });
  });
  document.getElementById("lbClose").addEventListener("click", () => lb.classList.remove("open"));
  document.getElementById("lbPrev").addEventListener("click", () => showLightbox(curImgIdx - 1));
  document.getElementById("lbNext").addEventListener("click", () => showLightbox(curImgIdx + 1));
  document.getElementById("lbZoomIn").addEventListener("click", () => { scale = Math.min(3.5, scale + 0.35); applyTransform(); });
  document.getElementById("lbZoomOut").addEventListener("click", () => { scale = Math.max(0.6, scale - 0.35); if (scale <= 1) { tx = 0; ty = 0; } applyTransform(); });
  lbZoomReset.addEventListener("click", () => { scale = 1; tx = 0; ty = 0; applyTransform(); });
  lbImg.addEventListener("dblclick", () => { if (scale > 1) { scale = 1; tx = 0; ty = 0; } else { scale = 2; } applyTransform(); });
  lbStage.addEventListener("wheel", (e) => {
    e.preventDefault();
    scale = Math.min(3.5, Math.max(0.6, scale + (e.deltaY < 0 ? 0.2 : -0.2)));
    if (scale <= 1) { tx = 0; ty = 0; }
    applyTransform();
  }, { passive: false });
  lbStage.addEventListener("mousedown", (e) => {
    if (e.target === lbStage) { lb.classList.remove("open"); return; }
    if (scale <= 1) return;
    dragging = true; startX = e.clientX - tx; startY = e.clientY - ty;
    applyTransform();
  });
  window.addEventListener("mousemove", (e) => { if (!dragging) return; tx = e.clientX - startX; ty = e.clientY - startY; applyTransform(); });
  window.addEventListener("mouseup", () => { if (dragging) { dragging = false; applyTransform(); } });

  document.addEventListener("keydown", (e) => {
    if (lb.classList.contains("open")) {
      if (e.key === "Escape") lb.classList.remove("open");
      else if (e.key === "ArrowLeft") showLightbox(curImgIdx - 1);
      else if (e.key === "ArrowRight") showLightbox(curImgIdx + 1);
      return;
    }
    if ((e.key === "/" && document.activeElement !== searchInput) || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k")) {
      e.preventDefault();
      searchInput.focus();
      searchInput.select();
    } else if (e.key === "Escape") {
      searchResults.classList.remove("open");
    }
  });
})();
</script>
</body>
</html>
"""
