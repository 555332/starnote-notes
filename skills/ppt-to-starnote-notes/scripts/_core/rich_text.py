#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Single source of truth for inline emphasis parsing, code/operator protection,
whitelist-only HTML tag stripping, rich block rendering (with Chinese list parsing),
emphasis statistics, and chapter-heading formatting.
"""

from __future__ import annotations

from collections import Counter
import html
import os
import re
from typing import Any, List, Optional, Tuple


# --- Emphasis & Whitelisted HTML Patterns ---

_RE_EMPH_RED = re.compile(r"(?<!=)==(?!\s)((?:(?!==)[^\n])+?)(?<!\s)==(?!=)")
_RE_EMPH_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+)")
_RE_EMPH_BOLD = re.compile(r"(?<!\*)\*\*(?!\s)((?:(?!\*\*)[^\n])+?)(?<!\s)\*\*(?!\*)")

# Whitelist-only inline HTML tags (never strips `x < 10 且 y > 5` or `vector<int>`)
_RE_WHITELIST_HTML_TAG = re.compile(
    r"</?(?:span(?:\s+class=(?:\"[^\"]*\"|'[^']*'))?|strong|em|b|i|u|sub|sup|code|br\s*/?)>",
    re.IGNORECASE,
)

# Whitelisted escaped tags restored by render_rich_inline
_SAFE_INLINE_TAG_RE = re.compile(
    r"&lt;(/?(?:span(?:\s+class=(?:&quot;|&#x27;)(?:hl-red|hl-underline)(?:&quot;|&#x27;))?|strong|em|u|sub|sup))&gt;",
    re.IGNORECASE,
)
_ESCAPED_CODE_TAG_RE = re.compile(r"&lt;code&gt;(.*?)&lt;/code&gt;", re.IGNORECASE | re.DOTALL)

# --- Code / Operator / Increment Protection Patterns ---

_RE_CODE_LANG_PLUS = re.compile(
    r"(?<![A-Za-z0-9_])(?:dev-c|vc|clang|notepad|c|g)\+\+(?!\+)",
    re.IGNORECASE,
)

# Unambiguous member/pointer/subscript lvalue increment expressions:
# e.g. `++obj.val`, `++ptr->cnt`, `++arr[0]`, `ptr->cnt++`, `obj.val++`, `arr[i]++`, `++obj.val++`
_LVAL_CHAIN = r"[A-Za-z_][A-Za-z0-9_]*(?:(?:\.|->|&gt;|::)[A-Za-z_][A-Za-z0-9_]*|\[[^\]\n]*\])+"
_RE_MEMBER_INC_BOTH = re.compile(
    rf"(?<!\+)\+\+{_LVAL_CHAIN}\+\+(?!\+)"
)
_RE_MEMBER_INC_PREFIX = re.compile(
    rf"(?<![A-Za-z0-9_+])\+\+{_LVAL_CHAIN}(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|&quot;|&#x27;|&lt;|&gt;)"
)
_RE_MEMBER_INC_POSTFIX = re.compile(
    rf"(?<![A-Za-z0-9_+]){_LVAL_CHAIN}\+\+(?!\+)(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|&quot;|&#x27;|&lt;|&gt;)"
)

# Double-flanked short variable increment: `++i++`, `++x++`, `++p++` (1-2 lowercase chars)
_RE_DOUBLE_SHORT_INC = re.compile(
    r"(?<![A-Za-z0-9_+])\+\+[a-z][a-z0-9]?\+\+(?!\+)(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|&quot;|&#x27;|&lt;|&gt;)"
)

# Binary equality without spaces: `a==b`, `x==0`, `s=="ok"`, `arr[0]==1`, `a==-1`
_RE_BINARY_EQ = re.compile(
    r"(?<!=)(?<=[A-Za-z0-9_)\]])==(?=[A-Za-z0-9_(\-'\"!~]|&quot;|&#x27;)(?!=)"
)

# Exponentiation without spaces: `2**3`, `(n+1)**2`, `x**2`, `a**b`, `2**(-n)`
_RE_EXP_DIGIT = re.compile(
    r"(?<!\*)(?<=[0-9)\]])\*\*(?=[0-9(\-])(?!\*)"
)
_RE_EXP_IDENT = re.compile(
    r"(?<!\*)(?<=[A-Za-z0-9_)\]])\*\*(?=[A-Za-z0-9_(\-])(?!\*)(?![A-Za-z0-9_]+\*\*(?!\*))"
)

_RE_PLUS_PAIR = re.compile(r"(?<!\+)\+\+(?!\+)")
_RE_POSTFIX_IDENT = re.compile(r"(?<![A-Za-z0-9_+])([A-Za-z_][A-Za-z0-9_]*)$")
_RE_POSTFIX_AFTER = re.compile(r"^(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_PREFIX_AFTER = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|&quot;|&#x27;|&lt;|&gt;)")
_RE_UPPER_ACRONYM = re.compile(r"[A-Z]{2,}")
_RE_INC_PAIR_SEP = re.compile(r"^\s*(?:与|和|及|跟|或|vs\.?|/|、|,|，)\s*$", re.IGNORECASE)

_RE_CHAPTER_PREFIX = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\s*[:：\-—·.\s]*",
    re.IGNORECASE,
)
_RE_CHAPTER_PREFIX_WARN = re.compile(
    r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\b",
    re.IGNORECASE,
)

_RE_CODE_LAB_RED = re.compile(r"\[\[RED\]\](.*?)\[\[/RED\]\]", re.DOTALL)

# Block list patterns (with Chinese `1、第一点` without required space, `(一)`, `①-⑳`, `一、`)
_RE_BLOCK_BULLET = re.compile(r"^\s*(?:[-•·]|(?<!\*)\*(?!\*))\s+(.+)$")
_RE_BLOCK_NUM = re.compile(r"^\s*(\d+)(?:\.\s+|、\s*)(.+)$")
_RE_BLOCK_SUBNUM = re.compile(
    r"^\s*([（(](?:\d+|[一二三四五六七八九十]+)[)）]|[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳])\s*(.+)$"
)
_RE_BLOCK_CN_NUM = re.compile(r"^\s*([一二三四五六七八九十]+、)\s*(.+)$")


def esc(text: Any) -> str:
    return html.escape(str(text if text is not None else ""), quote=True)


def _is_plausible_inc_var(ident: str) -> bool:
    return bool(ident) and not _RE_UPPER_ACRONYM.search(ident)


def _protect_code_plus_tokens(s: str) -> Tuple[str, List[str]]:
    """
    Protect code/operator/increment tokens (`C++`, `++obj.val`, `ptr->cnt++`, `++i++`,
    `i++`, `++i`, `a==b`, `2**3`) from inline emphasis regexes using PUA placeholders.
    """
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

    # 1. Language names (C++, g++, VC++, Dev-C++, clang++, Notepad++)
    s = _RE_CODE_LANG_PLUS.sub(_sub_lang_plus, s)

    # 2. Unambiguous member/pointer/subscript lvalue increments & double-flanked short var (`++i++`)
    s = _RE_MEMBER_INC_BOTH.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_MEMBER_INC_PREFIX.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_MEMBER_INC_POSTFIX.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_DOUBLE_SHORT_INC.sub(lambda m: _stash(m.group(0)), s)

    # 3. Binary equality `a==b` and exponentiation `2**3`, `x**n`
    s = _RE_BINARY_EQ.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_EXP_DIGIT.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_EXP_IDENT.sub(lambda m: _stash(m.group(0)), s)

    # 4. Line-level simple `i++` / `++i` disambiguation against `++underline++`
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

        def _has_unambiguous_close(after_idx: int, pre_ident: str, pre_end_in_line: int) -> bool:
            for k in range(after_idx + 1, len(matches)):
                mp, me = matches[k].start(), matches[k].end()
                if mp > 0 and not line[mp - 1].isspace():
                    post_id = _postfix_ident(mp, me)
                    if not post_id:
                        return True
                    mid = line[pre_end_in_line : mp - len(post_id)]
                    # Explicit conjunction/separator (`++i 与 i++`, `++i / i++`, `++i, i++`)
                    if _RE_INC_PAIR_SEP.match(mid):
                        continue
                    # Short loop variable (`++i` ... `i++`) where the only candidate close is also a short postfix var
                    if len(pre_ident) <= 2 and len(post_id) <= 2:
                        continue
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
            if (
                m_pre
                and _is_plausible_inc_var(m_pre.group(1))
                and not _has_unambiguous_close(idx_m, m_pre.group(1), end + len(m_pre.group(1)))
            ):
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


# --- Recursive Non-Interleaving Inline Emphasis Engine ---

_EMPH_SPECS: Tuple[Tuple[str, re.Pattern[str], str, str], ...] = (
    ("red", _RE_EMPH_RED, '<span class="hl-red">', "</span>"),
    ("ul", _RE_EMPH_UL, '<span class="hl-underline">', "</span>"),
    ("bold", _RE_EMPH_BOLD, "<strong>", "</strong>"),
)


def _find_earliest_emph(s: str, skip_kinds: frozenset[str] = frozenset()) -> Optional[Tuple[str, re.Match[str], str, str]]:
    best: Optional[Tuple[str, re.Match[str], str, str]] = None
    for kind, pat, open_tag, close_tag in _EMPH_SPECS:
        if kind in skip_kinds:
            continue
        m = pat.search(s)
        if m is None:
            continue
        if best is None or m.start() < best[1].start():
            best = (kind, m, open_tag, close_tag)
    return best


def _render_emph_recursive(s: str, skip_kinds: frozenset[str] = frozenset()) -> str:
    """
    Parse emphasis markers recursively from leftmost match so HTML tags are ALWAYS
    strictly nested and NEVER interleave (e.g. `==a **b== c**` -> `<span class="hl-red">a **b</span> c**`).
    """
    out: List[str] = []
    pos = 0
    n = len(s)
    while pos < n:
        found = _find_earliest_emph(s[pos:], skip_kinds)
        if found is None:
            out.append(s[pos:])
            break
        kind, m, open_tag, close_tag = found
        if m.start() > 0:
            out.append(s[pos : pos + m.start()])
        inner_rendered = _render_emph_recursive(m.group(1), skip_kinds | {kind})
        out.append(f"{open_tag}{inner_rendered}{close_tag}")
        pos += m.end()
    return "".join(out)


def _strip_emph_recursive(s: str, skip_kinds: frozenset[str] = frozenset()) -> str:
    out: List[str] = []
    pos = 0
    n = len(s)
    while pos < n:
        found = _find_earliest_emph(s[pos:], skip_kinds)
        if found is None:
            out.append(s[pos:])
            break
        kind, m, _, _ = found
        if m.start() > 0:
            out.append(s[pos : pos + m.start()])
        out.append(_strip_emph_recursive(m.group(1), skip_kinds | {kind}))
        pos += m.end()
    return "".join(out)


def _collect_emph_recursive(
    s: str,
    tokens: List[str],
    bold_counter: Counter[str],
    ul_counter: Counter[str],
    red_counter: Counter[str],
    skip_kinds: frozenset[str] = frozenset(),
) -> str:
    """
    Recursively collect emphasis stats and return plain text with markers stripped.
    Nested emphasis like `**++foo++**` records clean normalized phrase text (`foo`)
    in the outer style once without raw markers and without double-counting plain chars
    or counting an identical nested wrapper phrase twice across redundant layers.
    """
    out: List[str] = []
    pos = 0
    n = len(s)
    while pos < n:
        found = _find_earliest_emph(s[pos:], skip_kinds)
        if found is None:
            out.append(s[pos:])
            break
        kind, m, _, _ = found
        if m.start() > 0:
            out.append(s[pos : pos + m.start()])
        inner_raw = m.group(1)
        # Check if inner_raw is ENTIRELY wrapped in a single nested emphasis marker (e.g. `**++foo++**`)
        inner_plain = _collect_emph_recursive(
            inner_raw,
            tokens,
            bold_counter,
            ul_counter,
            red_counter,
            skip_kinds | {kind},
        )
        restored_phrase = _restore_code_plus_tokens(inner_plain, tokens).strip()
        if restored_phrase:
            if kind == "bold":
                bold_counter[restored_phrase] += 1
            elif kind == "ul":
                ul_counter[restored_phrase] += 1
            elif kind == "red":
                red_counter[restored_phrase] += 1
        out.append(inner_plain)
        pos += m.end()
    return "".join(out)


def strip_rich_markup(text: Any) -> str:
    """Strip inline emphasis markers and whitelisted HTML tags while preserving `<...>` comparisons/generics."""
    s = str(text if text is not None else "")
    s = _RE_WHITELIST_HTML_TAG.sub("", s)
    s, plus_tokens = _protect_code_plus_tokens(s)
    s = _strip_emph_recursive(s)
    s = _restore_code_plus_tokens(s, plus_tokens)
    return s.strip()


def _clean_chapter_title(chapter_title: str) -> str:
    orig_clean = strip_rich_markup(chapter_title)
    stripped = _RE_CHAPTER_PREFIX.sub("", orig_clean).strip()
    return stripped or orig_clean


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    """Format '第X章 标题' while stripping any redundant leading chapter prefix."""
    return f"第{chapter_num}章 {_clean_chapter_title(chapter_title)}"


def render_rich_inline(text: Any, preserve_br: bool = True) -> str:
    """
    Escape HTML, protect inline `<code>...</code>` blocks and code/operator tokens,
    render `==red==`, `++underline++`, `**bold**` with guaranteed valid nesting,
    and restore whitelisted inline HTML tags.
    """
    s = esc(text)

    # 1. Stash whitelisted `<code>...</code>` spans FIRST so emphasis never triggers inside code tags
    code_spans: List[str] = []

    def _stash_code(m: re.Match[str]) -> str:
        idx = len(code_spans)
        code_spans.append(f"<code>{m.group(1)}</code>")
        return f"\uE002C{idx}\uE003"

    s = _ESCAPED_CODE_TAG_RE.sub(_stash_code, s)

    # 2. Protect code/operator tokens (`C++`, `++obj.val`, `ptr->cnt++`, `++i++`, `a==b`, `2**3`)
    s, plus_tokens = _protect_code_plus_tokens(s)

    # 3. Stash other whitelisted inline HTML tags so emphasis spans never cross/interleave with them
    html_tags: List[str] = []

    def _stash_tag(m: re.Match[str]) -> str:
        inner = m.group(1).replace("&quot;", '"').replace("&#x27;", "'")
        if inner.lower() == "u":
            tag_str = '<span class="hl-underline">'
        elif inner.lower() == "/u":
            tag_str = "</span>"
        else:
            tag_str = f"<{inner}>"
        idx = len(html_tags)
        html_tags.append(tag_str)
        return f"\uE004T{idx}\uE005"

    s = _SAFE_INLINE_TAG_RE.sub(_stash_tag, s)

    # 4. Split by stashed HTML tag boundaries? No: allow valid pairs inside text, or process emphasis
    #    within each segment between raw HTML tags so markers NEVER interleave with hand-written tags.
    if html_tags:
        tag_pat = re.compile(r"(\uE004T\d+\uE005)")
        segments = tag_pat.split(s)
        s = "".join(
            seg if tag_pat.fullmatch(seg) else _render_emph_recursive(seg)
            for seg in segments
        )
    else:
        s = _render_emph_recursive(s)

    # 5. Restore tokens in reverse stash order
    for idx, tag_str in enumerate(html_tags):
        s = s.replace(f"\uE004T{idx}\uE005", tag_str)
    s = _restore_code_plus_tokens(s, plus_tokens)
    for idx, c_html in enumerate(code_spans):
        s = s.replace(f"\uE002C{idx}\uE003", c_html)

    if preserve_br:
        s = s.replace("\n", "<br>")
    return s


def esc_br(text: Any) -> str:
    return render_rich_inline(text, preserve_br=True)


def render_code_with_lab_highlights(c_raw: str, text_markers: Optional[bool] = None) -> Tuple[str, bool]:
    """Render code block text, escaping HTML and highlighting [[RED]]...[[/RED]] spans."""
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
                    indent = before_on_line
                    parts.append(
                        f'<span class="code-lab-marker">【实验必填-开始】</span>\n'
                        f'{esc(indent)}<span class="code-lab-fill">{esc(inner)}</span>\n'
                        f'{esc(indent)}<span class="code-lab-marker">【实验必填-结束】</span>'
                    )
                else:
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


def render_rich_block(value: Any) -> str:
    """Render str or list[str] into structured HTML paragraphs and lists (supporting Chinese numeric lists)."""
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
            lis_b: List[str] = []
            while i < n:
                mb = _RE_BLOCK_BULLET.match(lines[i])
                if not mb:
                    break
                lis_b.append(f"<li>{render_rich_inline(mb.group(1).strip())}</li>")
                i += 1
            out.append(f'<ul class="kp-list">{"".join(lis_b)}</ul>')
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
                lis_n = [f"<li>{render_rich_inline(txt)}</li>" for _, txt in num_items]
                out.append(f'<ol class="kp-olist"{start_attr}>{"".join(lis_n)}</ol>')
                i = j
                has_prev_block = True
                continue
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
                lis_s = [
                    f'<li><span class="sub-idx">{esc(marker)}</span> {render_rich_inline(txt)}</li>'
                    for marker, txt in sub_items
                ]
                out.append(f'<ul class="kp-plain-list">{"".join(lis_s)}</ul>')
                i = j
                has_prev_block = True
                continue
            out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
            i += 1
            has_prev_block = True
            continue

        m_cn = _RE_BLOCK_CN_NUM.match(ln)
        if m_cn:
            j = i
            cn_items: List[Tuple[str, str]] = []
            while j < n:
                mc = _RE_BLOCK_CN_NUM.match(lines[j])
                if not mc:
                    break
                cn_items.append((mc.group(1), mc.group(2).strip()))
                j += 1
            if len(cn_items) >= 2:
                lis_c = [
                    f'<li><span class="sub-idx">{esc(marker)}</span> {render_rich_inline(txt)}</li>'
                    for marker, txt in cn_items
                ]
                out.append(f'<ul class="kp-plain-list">{"".join(lis_c)}</ul>')
                i = j
                has_prev_block = True
                continue
            out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
            i += 1
            has_prev_block = True
            continue

        out.append(f'<p class="body-p">{render_rich_inline(ln.strip())}</p>')
        i += 1
        has_prev_block = True

    return "".join(out)


def collect_emphasis_stats(
    obj: Any,
    bold_counter: Counter[str],
    ul_counter: Counter[str],
    red_counter: Counter[str],
) -> int:
    """
    Recursively collect emphasis phrase counts and non-whitespace plain char count,
    skipping `file` paths and raw `code` strings. Uses whitelist-only HTML stripping
    and recursive parsing so `x < 10 且 y > 5`, `vector<int>`, `++obj.val`, `a==b`,
    `2**3`, and nested `**++foo++**` are counted accurately.
    """
    if isinstance(obj, str):
        s = _RE_WHITELIST_HTML_TAG.sub("", obj)
        s_prot, plus_tokens = _protect_code_plus_tokens(s)
        plain = _collect_emph_recursive(s_prot, plus_tokens, bold_counter, ul_counter, red_counter)
        plain = _restore_code_plus_tokens(plain, plus_tokens)
        return len(re.sub(r"\s+", "", plain))
    if isinstance(obj, list):
        return sum(collect_emphasis_stats(x, bold_counter, ul_counter, red_counter) for x in obj)
    if isinstance(obj, dict):
        total = 0
        for k, v in obj.items():
            if k == "file" or (k == "code" and isinstance(v, str)):
                continue
            total += collect_emphasis_stats(v, bold_counter, ul_counter, red_counter)
        return total
    return 0
