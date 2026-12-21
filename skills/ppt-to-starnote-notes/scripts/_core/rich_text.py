#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Single source of truth for course ppt v5 rich text:
- 100% offline LaTeX -> MathML Core recursive-descent compiler ($...$, $$...$$)
- Atomic inline lexer isolating math, <code>...</code>, and whitelisted HTML tags
  BEFORE emphasis parsing (zero collisions)
- Recursive non-interleaving emphasis parser (++underline++, **bold**, ==red==)
- Code/operator/increment protection (C++, ++obj.val, ptr->cnt++, ++i++, a==b, 2**3)
- Structured block renderer (Chinese lists + standalone $$...$$ display math blocks)
- Accurate emphasis statistics & chapter-heading formatting
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
import html
import os
import re
from typing import Any, Dict, List, Optional, Tuple


_MATHML_NS = "http://www.w3.org/1998/Math/MathML"


# --- Emphasis & Whitelisted HTML Patterns ---

_RE_EMPH_RED = re.compile(r"(?<!=)==(?!\s)((?:(?!==)[^\n])+?)(?<!\s)==(?!=)")
_RE_EMPH_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+)")
_RE_EMPH_BOLD = re.compile(r"(?<!\*)\*\*(?!\s)((?:(?!\*\*)[^\n])+?)(?<!\s)\*\*(?!\*)")

# Whitelist-only inline HTML tags (never strips `x < 10 且 y > 5` or `vector<int>`)
_RE_WHITELIST_HTML_TAG = re.compile(
    r"</?(?:span(?:\s+class=(?:\"[^\"]*\"|'[^']*'))?|strong|em|b|i|u|sub|sup|code|br\s*/?)>",
    re.IGNORECASE,
)

# Whitelisted inline HTML tags matched on RAW text by the atomic inline tokenizer
_SAFE_INLINE_HTML_RE = re.compile(
    r"<(/?(?:span(?:\s+class=(?:\"(?:hl-red|hl-underline)\"|'(?:hl-red|hl-underline)'))?|strong|em|u|sub|sup))>",
    re.IGNORECASE,
)
_CODE_HTML_RE = re.compile(r"<code>(.*?)</code>", re.IGNORECASE | re.DOTALL)

# --- Code / Operator / Increment Protection Patterns ---

_RE_CODE_LANG_PLUS = re.compile(
    r"(?<![A-Za-z0-9_])(?:dev-c|vc|clang|notepad|c|g)\+\+(?!\+)",
    re.IGNORECASE,
)

# Unambiguous member/pointer/subscript lvalue increment expressions:
# e.g. `++obj.val`, `++ptr->cnt`, `++arr[0]`, `ptr->cnt++`, `obj.val++`, `arr[i]++`, `++obj.val++`
_LVAL_CHAIN = r"[A-Za-z_][A-Za-z0-9_]*(?:(?:\.|->|-&gt;|&gt;|::)[A-Za-z_][A-Za-z0-9_]*|\[[^\]\n]*\])+"
_RE_MEMBER_INC_BOTH = re.compile(rf"(?<!\+)\+\+{_LVAL_CHAIN}\+\+(?!\+)")
_RE_MEMBER_INC_PREFIX = re.compile(
    rf"(?<![A-Za-z0-9_+])\+\+{_LVAL_CHAIN}(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|\"|'|&quot;|&#x27;|&lt;|&gt;)"
)
_RE_MEMBER_INC_POSTFIX = re.compile(
    rf"(?<![A-Za-z0-9_+]){_LVAL_CHAIN}\+\+(?!\+)(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|\"|'|&quot;|&#x27;|&lt;|&gt;)"
)

# Double-flanked short variable increment: `++i++`, `++x++`, `++p++` (1-2 lowercase chars)
_RE_DOUBLE_SHORT_INC = re.compile(
    r"(?<![A-Za-z0-9_+])\+\+[a-z][a-z0-9]?\+\+(?!\+)(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|\"|'|&quot;|&#x27;|&lt;|&gt;)"
)

# Binary equality without spaces: `a==b`, `x==0`, `s=="ok"`, `arr[0]==1`, `a==-1`
_RE_BINARY_EQ = re.compile(
    r"(?<!=)(?<=[A-Za-z0-9_)\]])==(?=[A-Za-z0-9_(\-'\"!~]|&quot;|&#x27;)(?!=)"
)

# Exponentiation without spaces: `2**3`, `(n+1)**2`, `x**2`, `a**b`, `2**(-n)`
_RE_EXP_DIGIT = re.compile(r"(?<!\*)(?<=[0-9)\]])\*\*(?=[0-9(\-])(?!\*)")
_RE_EXP_IDENT = re.compile(
    r"(?<!\*)(?<=[A-Za-z0-9_)\]])\*\*(?=[A-Za-z0-9_(\-])(?!\*)(?![A-Za-z0-9_]+\*\*(?!\*))"
)

_RE_PLUS_PAIR = re.compile(r"(?<!\+)\+\+(?!\+)")
_RE_POSTFIX_IDENT = re.compile(r"(?<![A-Za-z0-9_+])([A-Za-z_][A-Za-z0-9_]*)$")
_RE_POSTFIX_AFTER = re.compile(r"^(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|\"|'|&quot;|&#x27;|&lt;|&gt;)")
_RE_PREFIX_AFTER = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|\"|'|&quot;|&#x27;|&lt;|&gt;)")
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


# ---------------------------------------------------------------------------
# 1. Offline LaTeX -> MathML Core Recursive-Descent Compiler
# ---------------------------------------------------------------------------

_GREEK_LOWER: Dict[str, str] = {
    "alpha": "\u03b1", "beta": "\u03b2", "gamma": "\u03b3", "delta": "\u03b4",
    "epsilon": "\u03f5", "varepsilon": "\u03b5", "zeta": "\u03b6", "eta": "\u03b7",
    "theta": "\u03b8", "vartheta": "\u03d1", "iota": "\u03b9", "kappa": "\u03ba",
    "lambda": "\u03bb", "mu": "\u03bc", "nu": "\u03bd", "xi": "\u03be",
    "omicron": "\u03bf", "pi": "\u03c0", "varpi": "\u03d6", "rho": "\u03c1",
    "varrho": "\u03f1", "sigma": "\u03c3", "varsigma": "\u03c2", "tau": "\u03c4",
    "upsilon": "\u03c5", "phi": "\u03d5", "varphi": "\u03c6", "chi": "\u03c7",
    "psi": "\u03c8", "omega": "\u03c9",
}

_GREEK_UPPER: Dict[str, str] = {
    "Gamma": "\u0393", "Delta": "\u0394", "Theta": "\u0398", "Lambda": "\u039b",
    "Xi": "\u039e", "Pi": "\u03a0", "Sigma": "\u03a3", "Upsilon": "\u03a5",
    "Phi": "\u03a6", "Psi": "\u03a8", "Omega": "\u03a9",
}

_SYMBOLS_MO: Dict[str, str] = {
    "le": "\u2264", "leq": "\u2264", "leqslant": "\u2264",
    "ge": "\u2265", "geq": "\u2265", "geqslant": "\u2265",
    "ne": "\u2260", "neq": "\u2260",
    "approx": "\u2248", "equiv": "\u2261", "sim": "\u223c", "simeq": "\u2243",
    "cong": "\u2245", "propto": "\u221d", "ll": "\u226a", "gg": "\u226b",
    "prec": "\u227a", "succ": "\u227b", "preceq": "\u2aaf", "succeq": "\u2ab0",
    "mid": "\u2223", "parallel": "\u2225", "perp": "\u22a5",
    "pm": "\u00b1", "mp": "\u2213", "times": "\u00d7", "cdot": "\u22c5",
    "div": "\u00f7", "ast": "\u2217", "star": "\u22c6", "circ": "\u2218",
    "bullet": "\u2022", "oplus": "\u2295", "ominus": "\u2296", "otimes": "\u2297",
    "odot": "\u2299", "dagger": "\u2020", "ddagger": "\u2021",
    "in": "\u2208", "notin": "\u2209", "ni": "\u220b",
    "subset": "\u2282", "subseteq": "\u2286", "supset": "\u2283", "supseteq": "\u2287",
    "cup": "\u222a", "cap": "\u2229", "setminus": "\u2216",
    "forall": "\u2200", "exists": "\u2203", "nexists": "\u2204",
    "neg": "\u00ac", "lnot": "\u00ac", "land": "\u2227", "wedge": "\u2227",
    "lor": "\u2228", "vee": "\u2228", "top": "\u22a4", "bot": "\u22a5",
    "vdash": "\u22a2", "models": "\u22a8", "therefore": "\u2234", "because": "\u2235",
    "to": "\u2192", "rightarrow": "\u2192", "longrightarrow": "\u27f6",
    "leftarrow": "\u2190", "longleftarrow": "\u27f5",
    "leftrightarrow": "\u2194", "longleftrightarrow": "\u27f7",
    "Rightarrow": "\u21d2", "Longrightarrow": "\u27f9",
    "Leftarrow": "\u21d0", "Longleftarrow": "\u27f8",
    "Leftrightarrow": "\u21d4", "Longleftrightarrow": "\u27fa", "iff": "\u21d4",
    "mapsto": "\u21a6", "uparrow": "\u2191", "downarrow": "\u2193",
    "nearrow": "\u2197", "searrow": "\u2198",
    "dots": "\u2026", "ldots": "\u2026", "cdots": "\u22ef",
    "vdots": "\u22ee", "ddots": "\u22f1", "colon": ":",
    "langle": "\u27e8", "rangle": "\u27e9",
    "lfloor": "\u230a", "rfloor": "\u230b", "lceil": "\u2308", "rceil": "\u2309",
    "vert": "|", "Vert": "\u2016", "backslash": "\\",
    "lbrace": "{", "rbrace": "}",
}

_SYMBOLS_MI: Dict[str, str] = {
    "infty": "\u221e", "partial": "\u2202", "nabla": "\u2207",
    "emptyset": "\u2205", "varnothing": "\u2205",
    "aleph": "\u2135", "hbar": "\u210f", "ell": "\u2113",
    "Re": "\u211c", "Im": "\u2111", "wp": "\u2118",
    "angle": "\u2220", "triangle": "\u25b3", "square": "\u25a1", "degree": "\u00b0",
}

_BIG_OPS: Dict[str, str] = {
    "sum": "\u2211", "prod": "\u220f", "coprod": "\u2210",
    "int": "\u222b", "iint": "\u222c", "iiint": "\u222d", "oint": "\u222e",
    "bigcup": "\u22c3", "bigcap": "\u22c2", "bigoplus": "\u2a01",
    "bigotimes": "\u2a02", "bigvee": "\u22c1", "bigwedge": "\u22c0",
}

_LIMIT_FUNCS = frozenset({
    "lim", "limsup", "liminf", "max", "min", "sup", "inf", "argmax", "argmin",
})

_TEXT_FUNCS = frozenset({
    "sin", "cos", "tan", "cot", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "lg", "exp", "det", "dim", "gcd", "lcm", "hom",
    "ker", "deg", "Pr", "mod", "bmod", "rank", "tr", "diag", "sgn",
})

_ACCENTS: Dict[str, Tuple[str, str]] = {
    "hat": ("mover", "\u02c6"),
    "widehat": ("mover", "\u02c6"),
    "bar": ("mover", "\u00af"),
    "overline": ("mover", "\u00af"),
    "underline": ("munder", "_"),
    "vec": ("mover", "\u2192"),
    "tilde": ("mover", "\u02dc"),
    "widetilde": ("mover", "\u02dc"),
    "dot": ("mover", "\u02d9"),
    "ddot": ("mover", "\u00a8"),
}

_SPACES: Dict[str, str] = {
    ",": "0.17em",
    ";": "0.28em",
    ":": "0.22em",
    "!": "-0.17em",
    " ": "0.25em",
    "quad": "1em",
    "qquad": "2em",
}

_BLACKBOARD_MAP: Dict[str, str] = {
    "C": "\u2102", "H": "\u210d", "N": "\u2115", "P": "\u2119",
    "Q": "\u211a", "R": "\u211d", "Z": "\u2124", "E": "\U0001d53c",
    "F": "\U0001d53d", "K": "\U0001d542",
}

_ENV_FENCES: Dict[str, Tuple[str, str]] = {
    "pmatrix": ("(", ")"),
    "bmatrix": ("[", "]"),
    "Bmatrix": ("{", "}"),
    "vmatrix": ("|", "|"),
    "Vmatrix": ("\u2016", "\u2016"),
    "cases": ("{", ""),
    "matrix": ("", ""),
    "smallmatrix": ("", ""),
    "aligned": ("", ""),
    "align": ("", ""),
    "align*": ("", ""),
    "array": ("", ""),
}

_MATH_TOK_RE = re.compile(
    r"""
      (?P<ws>\s+)
    | (?P<cmd>\\(?:[A-Za-z]+|[^A-Za-z\s]))
    | (?P<num>\d+(?:\.\d+)?)
    | (?P<sym>[A-Za-z])
    | (?P<op>[^\s\\A-Za-z0-9])
    """,
    re.VERBOSE,
)


@dataclass
class _MTok:
    kind: str
    val: str


def _lex_latex(src: str) -> List[_MTok]:
    toks: List[_MTok] = []
    for m in _MATH_TOK_RE.finditer(src):
        if m.lastgroup == "ws":
            continue
        toks.append(_MTok(m.lastgroup or "op", m.group(0)))
    return toks


class _LatexParser:
    def __init__(self, tokens: List[_MTok], display: bool = False) -> None:
        self.toks = tokens
        self.pos = 0
        self.n = len(tokens)
        self.display = display

    def peek(self, offset: int = 0) -> Optional[_MTok]:
        idx = self.pos + offset
        return self.toks[idx] if 0 <= idx < self.n else None

    def pop(self) -> Optional[_MTok]:
        if self.pos < self.n:
            t = self.toks[self.pos]
            self.pos += 1
            return t
        return None

    def parse_sequence(self, stop_vals: Tuple[str, ...] = ()) -> str:
        items: List[str] = []
        while self.pos < self.n:
            t = self.peek()
            assert t is not None
            if t.val in stop_vals:
                break
            if t.kind == "cmd" and t.val in (r"\end", r"\right"):
                break
            node = self.parse_scripted()
            if node:
                items.append(node)
        if not items:
            return "<mrow></mrow>"
        if len(items) == 1:
            return items[0]
        return f"<mrow>{''.join(items)}</mrow>"

    def parse_group_arg(self) -> str:
        t = self.peek()
        if t is None:
            return "<mrow></mrow>"
        if t.val == "{":
            self.pop()
            inner = self.parse_sequence(stop_vals=("}",))
            if self.peek() and self.peek().val == "}":
                self.pop()
            return inner
        return self.parse_atom()

    def parse_raw_braced_text(self) -> str:
        t = self.peek()
        if t is None:
            return ""
        if t.val != "{":
            tok = self.pop()
            return tok.val if tok else ""
        self.pop()
        depth = 1
        parts: List[str] = []
        while self.pos < self.n and depth > 0:
            cur = self.pop()
            assert cur is not None
            if cur.val == "{":
                depth += 1
                parts.append("{")
            elif cur.val == "}":
                depth -= 1
                if depth > 0:
                    parts.append("}")
            elif cur.kind == "cmd" and cur.val in (r"\_", r"\%", r"\&", r"\$", r"\#", r"\{", r"\}"):
                parts.append(cur.val[1:])
            elif cur.kind == "cmd" and cur.val == r"\ ":
                parts.append(" ")
            else:
                parts.append(cur.val)
        return "".join(parts)

    def parse_scripted(self) -> str:
        t0 = self.peek()
        is_limit_base = False
        if t0 and t0.kind == "cmd":
            cname = t0.val[1:]
            if cname in _BIG_OPS or cname in _LIMIT_FUNCS:
                is_limit_base = True
        base = self.parse_atom()
        sub: Optional[str] = None
        sup: Optional[str] = None
        while self.pos < self.n:
            nxt = self.peek()
            if nxt is None:
                break
            if nxt.val == "_":
                self.pop()
                sub = self.parse_group_arg()
            elif nxt.val == "^":
                self.pop()
                sup = self.parse_group_arg()
            elif nxt.val == "'":
                primes = []
                while self.peek() and self.peek().val == "'":
                    self.pop()
                    primes.append("\u2032")
                p_node = f"<mo>{''.join(primes)}</mo>"
                sup = f"<mrow>{sup}{p_node}</mrow>" if sup else p_node
            else:
                break

        if sub is None and sup is None:
            return base
        use_underover = is_limit_base and (self.display or (t0 is not None and t0.val[1:] in _LIMIT_FUNCS))
        if sub is not None and sup is not None:
            tag = "munderover" if use_underover else "msubsup"
            return f"<{tag}>{base}{sub}{sup}</{tag}>"
        if sub is not None:
            tag = "munder" if use_underover else "msub"
            return f"<{tag}>{base}{sub}</{tag}>"
        tag = "mover" if use_underover else "msup"
        return f"<{tag}>{base}{sup}</{tag}>"

    def parse_atom(self) -> str:
        t = self.pop()
        if t is None:
            return ""
        if t.val == "{":
            inner = self.parse_sequence(stop_vals=("}",))
            if self.peek() and self.peek().val == "}":
                self.pop()
            return inner
        if t.val == "}":
            return ""
        if t.kind == "num":
            return f"<mn>{esc(t.val)}</mn>"
        if t.kind == "sym":
            return f"<mi>{esc(t.val)}</mi>"
        if t.kind == "op":
            if t.val == "-":
                return "<mo>\u2212</mo>"
            return f"<mo>{esc(t.val)}</mo>"

        cmd = t.val[1:]
        if cmd in ("frac", "dfrac", "tfrac", "cfrac"):
            num = self.parse_group_arg()
            den = self.parse_group_arg()
            return f"<mfrac>{num}{den}</mfrac>"
        if cmd == "binom":
            n_arg = self.parse_group_arg()
            k_arg = self.parse_group_arg()
            return f'<mrow><mo stretchy="true">(</mo><mfrac linethickness="0">{n_arg}{k_arg}</mfrac><mo stretchy="true">)</mo></mrow>'
        if cmd == "sqrt":
            if self.peek() and self.peek().val == "[":
                self.pop()
                idx_node = self.parse_sequence(stop_vals=("]",))
                if self.peek() and self.peek().val == "]":
                    self.pop()
                rad = self.parse_group_arg()
                return f"<mroot>{rad}{idx_node}</mroot>"
            rad = self.parse_group_arg()
            return f"<msqrt>{rad}</msqrt>"
        if cmd in _ACCENTS:
            tag, glyph = _ACCENTS[cmd]
            arg = self.parse_group_arg()
            return f'<{tag} accent="true">{arg}<mo>{glyph}</mo></{tag}>'
        if cmd in ("text", "textrm", "textbf", "textit", "mbox"):
            raw = self.parse_raw_braced_text()
            if cmd == "textbf":
                return f'<mtext mathvariant="bold">{esc(raw)}</mtext>'
            return f"<mtext>{esc(raw)}</mtext>"
        if cmd in ("mathrm", "operatorname"):
            raw = self.parse_raw_braced_text()
            return f'<mi mathvariant="normal">{esc(raw)}</mi>'
        if cmd in ("mathbf", "boldsymbol", "bm"):
            arg = self.parse_group_arg()
            return f'<mstyle mathvariant="bold">{arg}</mstyle>'
        if cmd == "mathit":
            arg = self.parse_group_arg()
            return f'<mstyle mathvariant="italic">{arg}</mstyle>'
        if cmd == "mathbb":
            raw = self.parse_raw_braced_text()
            mapped = "".join(_BLACKBOARD_MAP.get(ch, ch) for ch in raw)
            return f'<mi mathvariant="double-struck">{esc(mapped)}</mi>'
        if cmd == "mathcal":
            raw = self.parse_raw_braced_text()
            return f'<mi mathvariant="script">{esc(raw)}</mi>'
        if cmd in ("mathsf", "mathtt"):
            raw = self.parse_raw_braced_text()
            mv = "sans-serif" if cmd == "mathsf" else "monospace"
            return f'<mi mathvariant="{mv}">{esc(raw)}</mi>'
        if cmd == "pmod":
            arg = self.parse_group_arg()
            return f'<mrow><mspace width="0.4em"/><mo>(</mo><mi mathvariant="normal">mod</mi><mspace width="0.22em"/>{arg}<mo>)</mo></mrow>'
        if cmd == "left":
            l_delim = self._parse_fence()
            inner = self.parse_sequence()
            r_delim = ""
            if self.peek() and self.peek().val == r"\right":
                self.pop()
                r_delim = self._parse_fence()
            parts = []
            if l_delim:
                parts.append(f'<mo stretchy="true">{esc(l_delim)}</mo>')
            parts.append(inner)
            if r_delim:
                parts.append(f'<mo stretchy="true">{esc(r_delim)}</mo>')
            return f"<mrow>{''.join(parts)}</mrow>"
        if cmd == "begin":
            env = self.parse_raw_braced_text().strip()
            return self._parse_environment(env)
        if cmd in ("limits", "nolimits", "displaystyle", "textstyle", "scriptstyle", "big", "Big", "bigg", "Bigg"):
            return ""
        if cmd in _GREEK_LOWER:
            return f"<mi>{_GREEK_LOWER[cmd]}</mi>"
        if cmd in _GREEK_UPPER:
            return f'<mi mathvariant="normal">{_GREEK_UPPER[cmd]}</mi>'
        if cmd in _BIG_OPS:
            return f'<mo largeop="true" movablelimits="true">{_BIG_OPS[cmd]}</mo>'
        if cmd in _LIMIT_FUNCS:
            return f'<mo movablelimits="true">{esc(cmd)}</mo>'
        if cmd in _TEXT_FUNCS:
            return f'<mi mathvariant="normal">{esc(cmd)}</mi>'
        if cmd in _SYMBOLS_MO:
            return f"<mo>{esc(_SYMBOLS_MO[cmd])}</mo>"
        if cmd in _SYMBOLS_MI:
            return f"<mi>{esc(_SYMBOLS_MI[cmd])}</mi>"
        if cmd in _SPACES:
            return f'<mspace width="{_SPACES[cmd]}"/>'
        if cmd in ("%", "_", "{", "}", "&", "$", "#"):
            return f"<mo>{esc(cmd)}</mo>"
        if cmd == "\\":
            return '<mspace linebreak="newline"/>'
        return f'<mi mathvariant="normal">{esc(cmd)}</mi>'

    def _parse_fence(self) -> str:
        t = self.pop()
        if t is None or t.val == ".":
            return ""
        if t.kind == "cmd":
            c = t.val[1:]
            if c in _SYMBOLS_MO:
                return _SYMBOLS_MO[c]
            if c in ("{", "}", "|"):
                return c
            return c
        return t.val

    def _parse_environment(self, env: str) -> str:
        if env == "array" and self.peek() and self.peek().val == "{":
            self.parse_raw_braced_text()
        rows: List[List[str]] = []
        cur_row: List[str] = []
        while self.pos < self.n:
            t = self.peek()
            assert t is not None
            if t.kind == "cmd" and t.val == r"\end":
                self.pop()
                self.parse_raw_braced_text()
                break
            cell_items: List[str] = []
            while self.pos < self.n:
                c = self.peek()
                assert c is not None
                if c.val == "&" or (c.kind == "cmd" and c.val in (r"\\", r"\end")):
                    break
                node = self.parse_scripted()
                if node:
                    cell_items.append(node)
            cell_html = "".join(cell_items) if len(cell_items) <= 1 else f"<mrow>{''.join(cell_items)}</mrow>"
            cur_row.append(cell_html)
            nxt = self.peek()
            if nxt is None:
                break
            if nxt.val == "&":
                self.pop()
            elif nxt.kind == "cmd" and nxt.val == r"\\":
                self.pop()
                rows.append(cur_row)
                cur_row = []
            elif nxt.kind == "cmd" and nxt.val == r"\end":
                self.pop()
                self.parse_raw_braced_text()
                break
        if cur_row and any(cur_row):
            rows.append(cur_row)
        mtrs = "".join(
            "<mtr>" + "".join(f"<mtd>{c}</mtd>" for c in r) + "</mtr>"
            for r in rows
        )
        table = f"<mtable>{mtrs}</mtable>"
        lf, rf = _ENV_FENCES.get(env, ("", ""))
        if lf or rf:
            l_el = f'<mo stretchy="true">{esc(lf)}</mo>' if lf else ""
            r_el = f'<mo stretchy="true">{esc(rf)}</mo>' if rf else ""
            return f"<mrow>{l_el}{table}{r_el}</mrow>"
        return table


def latex_to_mathml(expr: str, display: bool = False) -> str:
    """Convert a LaTeX math expression into 100% offline standards-compliant MathML Core."""
    raw = str(expr or "").strip()
    if not raw:
        return ""
    tokens = _lex_latex(raw)
    parser = _LatexParser(tokens, display=display)
    inner = parser.parse_sequence()
    disp_attr = "block" if display else "inline"
    cls = "sn-math sn-math-block" if display else "sn-math sn-math-inline"
    return f'<math xmlns="{_MATHML_NS}" display="{disp_attr}" class="{cls}">{inner}</math>'


# ---------------------------------------------------------------------------
# 2. Atomic Inline Tokenizer (Math + Inline Code + Safe HTML Tags vs Prose)
# ---------------------------------------------------------------------------

@dataclass
class InlineToken:
    kind: str  # 'text', 'math_display', 'math_inline', 'code_html', 'safe_tag', 'literal'
    value: str


def _find_closing_single_dollar(s: str, start: int) -> int:
    """Find matching unescaped closing `$` for inline math while rejecting currency like `$5 and $10`."""
    n = len(s)
    if start + 1 >= n:
        return -1
    if s[start + 1].isspace() or s[start + 1] == "$":
        return -1
    i = start + 1
    while i < n:
        ch = s[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "\n" and i + 1 < n and s[i + 1] == "\n":
            return -1
        if ch == "$":
            if i > start + 1 and not s[i - 1].isspace():
                if i + 1 < n and s[i + 1].isdigit():
                    return -1
                inner = s[start + 1 : i]
                if re.match(r"^\d+(?:[.,]\d+)?\s+[A-Za-z\u4e00-\u9fff]", inner):
                    return -1
                return i
            return -1
        i += 1
    return -1


def tokenize_inline(text: str) -> List[InlineToken]:
    """Single-pass atomic tokenizer separating math, inline code, and whitelisted tags from prose."""
    s = str(text if text is not None else "")
    tokens: List[InlineToken] = []
    n = len(s)
    i = 0
    buf: List[str] = []

    def _flush_text() -> None:
        if buf:
            tokens.append(InlineToken("text", "".join(buf)))
            buf.clear()

    while i < n:
        if s[i] == "\\" and i + 1 < n and s[i + 1] == "$":
            _flush_text()
            tokens.append(InlineToken("literal", "$"))
            i += 2
            continue

        if s[i] == "$" and i + 1 < n and s[i + 1] == "$":
            end = s.find("$$", i + 2)
            if end != -1 and s[i + 2 : end].strip():
                _flush_text()
                tokens.append(InlineToken("math_display", s[i + 2 : end].strip()))
                i = end + 2
                continue

        if s[i] == "$":
            end = _find_closing_single_dollar(s, i)
            if end != -1:
                _flush_text()
                tokens.append(InlineToken("math_inline", s[i + 1 : end]))
                i = end + 1
                continue

        if s[i] == "<" and s[i : i + 6].lower() == "<code>":
            m_code = _CODE_HTML_RE.match(s, i)
            if m_code:
                _flush_text()
                tokens.append(InlineToken("code_html", m_code.group(1)))
                i = m_code.end()
                continue

        if s[i] == "<":
            m_tag = _SAFE_INLINE_HTML_RE.match(s, i)
            if m_tag:
                _flush_text()
                tokens.append(InlineToken("safe_tag", m_tag.group(1)))
                i = m_tag.end()
                continue

        buf.append(s[i])
        i += 1

    _flush_text()
    return tokens


# ---------------------------------------------------------------------------
# 3. Code-Operator Protection & Recursive Non-Interleaving Emphasis Engine
# ---------------------------------------------------------------------------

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

    s = _RE_CODE_LANG_PLUS.sub(_sub_lang_plus, s)
    s = _RE_MEMBER_INC_BOTH.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_MEMBER_INC_PREFIX.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_MEMBER_INC_POSTFIX.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_DOUBLE_SHORT_INC.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_BINARY_EQ.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_EXP_DIGIT.sub(lambda m: _stash(m.group(0)), s)
    s = _RE_EXP_IDENT.sub(lambda m: _stash(m.group(0)), s)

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
                    if _RE_INC_PAIR_SEP.match(mid):
                        continue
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


def _restore_code_plus_tokens_escaped(s: str, tokens: List[str]) -> str:
    for idx, tok in enumerate(tokens):
        s = s.replace(f"\uE000P{idx}\uE001", esc(tok))
    return s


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
        inner_plain = _collect_emph_recursive(
            m.group(1),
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
    """Strip inline emphasis markers and whitelisted HTML tags while preserving math & `<...>`/operators."""
    tokens = tokenize_inline(str(text if text is not None else ""))
    out: List[str] = []
    for tok in tokens:
        if tok.kind in ("math_display", "math_inline", "code_html", "literal"):
            out.append(tok.value)
        elif tok.kind == "safe_tag":
            continue
        else:
            s = _RE_WHITELIST_HTML_TAG.sub("", tok.value)
            s_prot, plus_tokens = _protect_code_plus_tokens(s)
            s_clean = _strip_emph_recursive(s_prot)
            out.append(_restore_code_plus_tokens(s_clean, plus_tokens))
    return "".join(out).strip()


def _clean_chapter_title(chapter_title: str) -> str:
    orig_clean = strip_rich_markup(chapter_title)
    stripped = _RE_CHAPTER_PREFIX.sub("", orig_clean).strip()
    return stripped or orig_clean


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    """Format '第X章 标题' while stripping any redundant leading chapter prefix."""
    return f"第{chapter_num}章 {_clean_chapter_title(chapter_title)}"


def _render_prose_segment(raw: str, preserve_br: bool = True) -> str:
    """Protect raw code operators first (before escaping `->` to `-&gt;`), then escape & parse emphasis."""
    prot, plus_tokens = _protect_code_plus_tokens(raw)
    escaped = esc(prot)
    rendered = _render_emph_recursive(escaped)
    rendered = _restore_code_plus_tokens_escaped(rendered, plus_tokens)
    if preserve_br:
        rendered = rendered.replace("\n", "<br>")
    return rendered


def render_rich_inline(text: Any, preserve_br: bool = True) -> str:
    """
    Atomically render math ($...$/$$...$$ -> offline MathML Core), inline `<code>...</code>`,
    whitelisted HTML tags, protected code/operators, and strictly nested emphasis markers.
    """
    tokens = tokenize_inline(str(text if text is not None else ""))
    parts: List[str] = []
    for tok in tokens:
        if tok.kind == "math_display":
            parts.append(latex_to_mathml(tok.value, display=True))
        elif tok.kind == "math_inline":
            parts.append(latex_to_mathml(tok.value, display=False))
        elif tok.kind == "code_html":
            parts.append(f"<code>{esc(tok.value)}</code>")
        elif tok.kind == "literal":
            parts.append(esc(tok.value))
        elif tok.kind == "safe_tag":
            inner = tok.value.strip()
            low = inner.lower()
            if low == "u":
                parts.append('<span class="hl-underline">')
            elif low == "/u":
                parts.append("</span>")
            else:
                parts.append(f"<{inner}>")
        else:
            parts.append(_render_prose_segment(tok.value, preserve_br=preserve_br))
    return "".join(parts)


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
    """Render str or list[str] into structured HTML paragraphs, lists, and standalone $$...$$ math blocks."""
    if value is None:
        return ""
    if isinstance(value, list):
        items = [str(x) for x in value if str(x if x is not None else "").strip()]
        if not items:
            return ""
        if len(items) == 1 and "\n" not in items[0]:
            s0 = items[0].strip()
            if s0.startswith("$$") and s0.endswith("$$") and len(s0) > 4:
                return f'<div class="math-display-wrap">{latex_to_mathml(s0[2:-2].strip(), display=True)}</div>'
            return f'<p class="body-p">{render_rich_inline(s0)}</p>'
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

        stripped = ln.strip()
        if stripped.startswith("$$") and stripped.endswith("$$") and len(stripped) > 4:
            out.append(f'<div class="math-display-wrap">{latex_to_mathml(stripped[2:-2].strip(), display=True)}</div>')
            i += 1
            has_prev_block = True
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
            out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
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
            out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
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
            out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
            i += 1
            has_prev_block = True
            continue

        out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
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
    Recursively collect emphasis phrase counts and non-whitespace plain char count.
    Atomically skips math ($...$, $$...$$), `<code>...</code>`, `file`, and raw `code` strings,
    and protects code operators & nested emphasis (`**++foo++**`).
    """
    if isinstance(obj, str):
        total = 0
        for tok in tokenize_inline(obj):
            if tok.kind in ("math_display", "math_inline", "code_html", "literal"):
                total += len(re.sub(r"\s+", "", tok.value))
                continue
            if tok.kind == "safe_tag":
                continue
            s = _RE_WHITELIST_HTML_TAG.sub("", tok.value)
            s_prot, plus_tokens = _protect_code_plus_tokens(s)
            plain = _collect_emph_recursive(s_prot, plus_tokens, bold_counter, ul_counter, red_counter)
            plain = _restore_code_plus_tokens(plain, plus_tokens)
            total += len(re.sub(r"\s+", "", plain))
        return total
    if isinstance(obj, list):
        return sum(collect_emphasis_stats(x, bold_counter, ul_counter, red_counter) for x in obj)
    if isinstance(obj, dict):
        total = 0
        for k, v in obj.items():
            if k in ("file", "svg_spec") or (k == "code" and isinstance(v, str)):
                continue
            total += collect_emphasis_stats(v, bold_counter, ul_counter, red_counter)
        return total
    return 0


def analyze_emphasis(text: str) -> Dict[str, Any]:
    """Return bold/underline/red lists and plain char count for a single string (ignoring math/code)."""
    b_c: Counter[str] = Counter()
    u_c: Counter[str] = Counter()
    r_c: Counter[str] = Counter()
    chars = collect_emphasis_stats(str(text or ""), b_c, u_c, r_c)
    return {
        "bold": list(b_c.elements()),
        "underline": list(u_c.elements()),
        "red": list(r_c.elements()),
        "plain_chars": chars,
    }
