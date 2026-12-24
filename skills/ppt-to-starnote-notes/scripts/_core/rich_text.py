#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""Single source of truth for course ppt v6 rich text:
- Offline LaTeX -> MathML Core compiler ($...$, $$...$$) with \frac12 shorthand, \not combos, exact \text{...} spaces.
- Atomic inline lexer isolating math, <code>...</code>, and whitelisted HTML tags BEFORE emphasis parsing.
- Unified recursive non-interleaving emphasis engine (++ul++, **bold**, ==red==) protecting C/C++/Python operators.
- Fast-path + LRU memoization for dual PDF+Web rendering.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from functools import lru_cache
import html
import os
import re
from typing import Any, Callable, Dict, List, Optional, Tuple

_MATHML_NS = "http://www.w3.org/1998/Math/MathML"
_INLINE_SPECIAL = ("*", "+", "=", "$", "<", "\\", "\n")

_RE_EMPH_RED = re.compile(r"(?<!=)==(?!\s|=)((?:(?!==)[^\n])+?)(?<!\s)==(?!(?:=(?!=)))")
_RE_EMPH_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+(?!\+))")
_RE_EMPH_BOLD = re.compile(r"(?<!\*)\*\*(?!\s|\*)((?:(?!\*\*)[^\n])+?)(?<!\s)\*\*(?!\*(?!\*))")
_RE_WHITELIST_HTML_TAG = re.compile(r"</?(?:span(?:\s+class=(?:\"[^\"]*\"|'[^']*'))?|strong|em|b|i|u|sub|sup|code|br\s*/?)>", re.I)
_SAFE_INLINE_HTML_RE = re.compile(r"<(/?(?:span(?:\s+class=(?:\"(?:hl-red|hl-underline)\"|'(?:hl-red|hl-underline)'))?|strong|em|u|sub|sup))>", re.I)
_CODE_HTML_RE = re.compile(r"<code>(.*?)</code>", re.I | re.S)

_RE_CODE_LANG_PLUS = re.compile(r"(?<![A-Za-z0-9_])(?:dev-c|vc|clang|notepad|c|g)\+\+(?!\+)", re.I)
_LVAL_CHAIN = r"[A-Za-z_][A-Za-z0-9_]*(?:(?:\.|->|-&gt;|&gt;|::)[A-Za-z_][A-Za-z0-9_]*|\[[^\]\n]*\])+"
_BOUND_AFTER = r"(?=\s|$|[，。、；：！？,.;:!?）)\]》」<*+\-/=]|\"|'|&quot;|&#x27;|&lt;|&gt;)"
_INC_BOUND_AFTER = r"(?=\s|$|[，。、；：！？,.;:!?）)\]》」<+\-/]|\"|'|&quot;|&#x27;|&lt;|&gt;)"
_RE_PROTECT_PATTERNS: Tuple[re.Pattern[str], ...] = (
    re.compile(rf"(?<!\+)\+\+{_LVAL_CHAIN}\+\+(?!\+)"),
    re.compile(rf"(?<![A-Za-z0-9_+])\+\+{_LVAL_CHAIN}{_BOUND_AFTER}"),
    re.compile(rf"(?<![A-Za-z0-9_+]){_LVAL_CHAIN}\+\+(?!\+){_BOUND_AFTER}"),
    re.compile(rf"(?<![A-Za-z0-9_+*=])\+\+[a-z][a-z0-9]?\+\+(?!\+){_INC_BOUND_AFTER}"),
    re.compile(r"(?<!=)(?<=[A-Za-z0-9_)\]])==(?=[A-Za-z0-9_(\-'\"!~]|&quot;|&#x27;)(?!=)"),
    re.compile(r"(?<!\*)(?<=[0-9)\]])\*\*(?=[0-9(\-])(?!\*)"),
    re.compile(r"(?<!\*)(?<=[A-Za-z0-9_)\]])\*\*(?=[A-Za-z0-9_(\-])(?!\*)(?![A-Za-z0-9_]+\*\*(?!\*))"),
)
_RE_PLUS_PAIR = re.compile(r"(?<!\+)\+\+(?!\+)")
_RE_POSTFIX_IDENT = re.compile(r"(?<![A-Za-z0-9_+])([A-Za-z_][A-Za-z0-9_]*)$")
_RE_POSTFIX_AFTER = re.compile(r"^(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|\"|'|&quot;|&#x27;|&lt;|&gt;)")
_RE_PREFIX_AFTER = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\s|$|[，。、；：！？,.;:!?）)\]》」<*]|\"|'|&quot;|&#x27;|&lt;|&gt;)")
_RE_PATH_OR_EXT = re.compile(r"\.(?:bat|sh|cmd|ps1|xml|html?|css|js|ts|jsx|tsx|java|jsp|py|json|properties|ya?ml|ini|conf|cfg|sql|md|txt|csv|pdf|png|jpe?g|svg|webp|jar|war|class|exe|dll|so|log)$", re.I)
_RE_UPPER_ACRONYM = re.compile(r"[A-Z]{2,}")
_RE_INC_PAIR_SEP = re.compile(r"^\s*(?:与|和|及|跟|或|vs\.?|/|、|,|，)\s*$", re.I)
_RE_CHAPTER_PREFIX = re.compile(r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\s*[:：\-—·.\s]*", re.I)
_RE_CHAPTER_PREFIX_WARN = re.compile(r"^\s*(?:第\s*[0-9一二三四五六七八九十百零两]+\s*章|Chapter\s*\d+)\b", re.I)
_RE_CODE_LAB_RED = re.compile(r"\[\[RED\]\](.*?)\[\[/RED\]\]", re.S)
_RE_BLOCK_BULLET = re.compile(r"^\s*(?:[-•·]|(?<!\*)\*(?!\*))\s+(.+)$")
_RE_BLOCK_NUM = re.compile(r"^\s*(\d+)(?:\.\s+|、\s*)(.+)$")
_RE_BLOCK_SUBNUM = re.compile(r"^\s*([（(](?:\d+|[一二三四五六七八九十]+)[)）]|[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳])\s*(.+)$")
_RE_BLOCK_CN_NUM = re.compile(r"^\s*([一二三四五六七八九十]+、)\s*(.+)$")
_RE_WS = re.compile(r"\s+")


def esc(text: Any) -> str:
    return html.escape(str(text if text is not None else ""), quote=True)


# ---------------------------------------------------------------------------
# 1. Offline LaTeX -> MathML Core Recursive-Descent Compiler
# ---------------------------------------------------------------------------

_GREEK_LOWER: Dict[str, str] = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "omicron": "ο", "pi": "π", "varpi": "ϖ",
    "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ",
    "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
}
_GREEK_UPPER: Dict[str, str] = {
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
_SYMBOLS_MO: Dict[str, str] = {
    "le": "≤", "leq": "≤", "leqslant": "≤", "ge": "≥", "geq": "≥", "geqslant": "≥",
    "ne": "≠", "neq": "≠", "approx": "≈", "equiv": "≡", "sim": "∼", "simeq": "≃",
    "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫", "prec": "≺", "succ": "≻",
    "preceq": "⪯", "succeq": "⪰", "mid": "∣", "parallel": "∥", "perp": "⊥",
    "pm": "±", "mp": "∓", "times": "×", "cdot": "⋅", "div": "÷", "ast": "∗", "star": "⋆",
    "circ": "∘", "bullet": "•", "oplus": "⊕", "ominus": "⊖", "otimes": "⊗", "odot": "⊙",
    "dagger": "†", "ddagger": "‡", "in": "∈", "notin": "∉", "ni": "∋",
    "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "supseteq": "⊇", "cup": "∪", "cap": "∩",
    "setminus": "∖", "forall": "∀", "exists": "∃", "nexists": "∄", "neg": "¬", "lnot": "¬",
    "land": "∧", "wedge": "∧", "lor": "∨", "vee": "∨", "top": "⊤", "bot": "⊥",
    "vdash": "⊢", "models": "⊨", "therefore": "∴", "because": "∵",
    "to": "→", "rightarrow": "→", "longrightarrow": "⟶", "leftarrow": "←", "longleftarrow": "⟵",
    "leftrightarrow": "↔", "longleftrightarrow": "⟷", "Rightarrow": "⇒", "Longrightarrow": "⟹",
    "Leftarrow": "⇐", "Longleftarrow": "⟸", "Leftrightarrow": "⇔", "Longleftrightarrow": "⟺", "iff": "⇔",
    "mapsto": "↦", "uparrow": "↑", "downarrow": "↓", "nearrow": "↗", "searrow": "↘",
    "dots": "…", "ldots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "colon": ":",
    "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "vert": "|", "Vert": "‖", "backslash": "\\", "lbrace": "{", "rbrace": "}",
}
_NOT_COMBO: Dict[str, str] = {
    "=": "≠", "<": "≮", ">": "≯", r"\le": "≰", r"\leq": "≰", r"\ge": "≱", r"\geq": "≱",
    r"\in": "∉", r"\subset": "⊄", r"\subseteq": "⊈", r"\supset": "⊅", r"\supseteq": "⊉",
    r"\equiv": "≢", r"\sim": "≁", r"\approx": "≉", r"\cong": "≇",
}
_SYMBOLS_MI: Dict[str, str] = {
    "infty": "∞", "partial": "∂", "nabla": "∇", "emptyset": "∅", "varnothing": "∅",
    "aleph": "ℵ", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ", "Im": "ℑ", "wp": "℘",
    "angle": "∠", "triangle": "△", "square": "□", "degree": "°",
}
_BIG_OPS: Dict[str, str] = {
    "sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮",
    "bigcup": "⋃", "bigcap": "⋂", "bigoplus": "⨁", "bigotimes": "⨂", "bigvee": "⋁", "bigwedge": "⋀",
}
_LIMIT_FUNCS = frozenset({"lim", "limsup", "liminf", "max", "min", "sup", "inf", "argmax", "argmin"})
_TEXT_FUNCS = frozenset({
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "lg", "exp", "det", "dim", "gcd", "lcm", "hom", "ker", "deg", "Pr", "mod", "bmod", "rank", "tr", "diag", "sgn",
})
_ACCENTS: Dict[str, Tuple[str, str]] = {
    "hat": ("mover", "ˆ"), "widehat": ("mover", "ˆ"), "bar": ("mover", "¯"), "overline": ("mover", "¯"),
    "underline": ("munder", "_"), "vec": ("mover", "→"), "tilde": ("mover", "˜"), "widetilde": ("mover", "˜"),
    "dot": ("mover", "˙"), "ddot": ("mover", "¨"),
}
_SPACES: Dict[str, str] = {",": "0.17em", ";": "0.28em", ":": "0.22em", "!": "-0.17em", " ": "0.25em", "quad": "1em", "qquad": "2em"}
_BLACKBOARD_MAP: Dict[str, str] = {"C": "ℂ", "H": "ℍ", "N": "ℕ", "P": "ℙ", "Q": "ℚ", "R": "ℝ", "Z": "ℤ", "E": "𝔼", "F": "𝔽", "K": "𝕂"}
_VARIANT_CMDS: Dict[str, str] = {"mathrm": "normal", "operatorname": "normal", "mathbb": "double-struck", "mathcal": "script", "mathsf": "sans-serif", "mathtt": "monospace"}
_ENV_FENCES: Dict[str, Tuple[str, str]] = {
    "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"),
    "Vmatrix": ("‖", "‖"), "cases": ("{", ""), "matrix": ("", ""), "smallmatrix": ("", ""),
    "aligned": ("", ""), "align": ("", ""), "align*": ("", ""), "array": ("", ""),
}
# Allow `\ ` (escaped space) in `cmd` so `_SPACES[" "]` is reachable.
_MATH_TOK_RE = re.compile(r"(?P<ws>\s+)|(?P<cmd>\\(?:[A-Za-z]+|[^\r\nA-Za-z]))|(?P<num>\d+(?:\.\d+)?)|(?P<sym>[A-Za-z])|(?P<op>[^\s\\A-Za-z0-9])")


@dataclass
class _MTok:
    kind: str
    val: str
    start: int
    end: int


def _lex_latex(src: str) -> List[_MTok]:
    return [_MTok(m.lastgroup or "op", m.group(0), m.start(), m.end()) for m in _MATH_TOK_RE.finditer(src) if m.lastgroup != "ws"]


class _LatexParser:
    def __init__(self, src: str, tokens: List[_MTok], display: bool = False) -> None:
        self.src, self.toks, self.pos, self.n, self.display = src, tokens, 0, len(tokens), display

    def peek(self, off: int = 0) -> Optional[_MTok]:
        i = self.pos + off
        return self.toks[i] if 0 <= i < self.n else None

    def pop(self) -> Optional[_MTok]:
        if self.pos >= self.n:
            return None
        t = self.toks[self.pos]
        self.pos += 1
        return t

    def parse_sequence(self, stop_vals: Tuple[str, ...] = ()) -> str:
        items: List[str] = []
        while (t := self.peek()) is not None and t.val not in stop_vals and not (t.kind == "cmd" and t.val in (r"\end", r"\right")):
            if node := self.parse_scripted():
                items.append(node)
        return "<mrow></mrow>" if not items else (items[0] if len(items) == 1 else f"<mrow>{''.join(items)}</mrow>")

    def parse_group_arg(self) -> str:
        if (t := self.peek()) is None:
            return "<mrow></mrow>"
        if t.val == "{":
            self.pop()
            inner = self.parse_sequence(stop_vals=("}",))
            if self.peek() and self.peek().val == "}":
                self.pop()
            return inner
        if t.kind == "num" and len(t.val) > 1:
            ch, t.val, t.start = t.val[0], t.val[1:], t.start + 1
            return f"<mn>{esc(ch)}</mn>"
        return self.parse_atom()

    def parse_raw_braced_text(self) -> str:
        """Preserve exact internal whitespace (e.g. \\text{if } x > 0) by slicing original source."""
        if (t := self.peek()) is None:
            return ""
        if t.val != "{":
            return tok.val if (tok := self.pop()) else ""
        open_tok = self.pop()
        assert open_tok is not None
        depth, end_pos = 1, open_tok.end
        while self.pos < self.n and depth > 0:
            cur = self.pop()
            assert cur is not None
            if cur.val == "{":
                depth += 1
            elif cur.val == "}":
                depth -= 1
                if depth == 0:
                    end_pos = cur.start
                    break
            end_pos = cur.end
        return re.sub(r"\\([_%&$#{} ])", r"\1", self.src[open_tok.end : end_pos])

    def parse_scripted(self) -> str:
        t0 = self.peek()
        is_lim = bool(t0 and t0.kind == "cmd" and (t0.val[1:] in _BIG_OPS or t0.val[1:] in _LIMIT_FUNCS))
        base, sub, sup = self.parse_atom(), None, None
        while (nxt := self.peek()) is not None:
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
                    primes.append("′")
                pn = f"<mo>{''.join(primes)}</mo>"
                sup = f"<mrow>{sup}{pn}</mrow>" if sup else pn
            else:
                break
        if sub is None and sup is None:
            return base
        uo = is_lim and (self.display or (t0 is not None and t0.val[1:] in _LIMIT_FUNCS))
        if sub is not None and sup is not None:
            tag = "munderover" if uo else "msubsup"
            return f"<{tag}>{base}{sub}{sup}</{tag}>"
        if sub is not None:
            return f"<{'munder' if uo else 'msub'}>{base}{sub}</{'munder' if uo else 'msub'}>"
        return f"<{'mover' if uo else 'msup'}>{base}{sup}</{'mover' if uo else 'msup'}>"

    def parse_atom(self) -> str:
        t = self.pop()
        if t is None or t.val == "}":
            return ""
        if t.val == "{":
            inner = self.parse_sequence(stop_vals=("}",))
            if self.peek() and self.peek().val == "}":
                self.pop()
            return inner
        if t.kind == "num":
            return f"<mn>{esc(t.val)}</mn>"
        if t.kind == "sym":
            return f"<mi>{esc(t.val)}</mi>"
        if t.kind == "op":
            return "<mo>−</mo>" if t.val == "-" else f"<mo>{esc(t.val)}</mo>"
        cmd = t.val[1:]
        if cmd == "not":
            if (nxt := self.peek()) and nxt.val in _NOT_COMBO:
                self.pop()
                return f"<mo>{_NOT_COMBO[nxt.val]}</mo>"
            return "<mo>¬</mo>"
        if cmd in ("frac", "dfrac", "tfrac", "cfrac"):
            return f"<mfrac>{self.parse_group_arg()}{self.parse_group_arg()}</mfrac>"
        if cmd == "binom":
            return f'<mrow><mo stretchy="true">(</mo><mfrac linethickness="0">{self.parse_group_arg()}{self.parse_group_arg()}</mfrac><mo stretchy="true">)</mo></mrow>'
        if cmd == "sqrt":
            if self.peek() and self.peek().val == "[":
                self.pop()
                idx_node = self.parse_sequence(stop_vals=("]",))
                if self.peek() and self.peek().val == "]":
                    self.pop()
                return f"<mroot>{self.parse_group_arg()}{idx_node}</mroot>"
            return f"<msqrt>{self.parse_group_arg()}</msqrt>"
        if cmd in _ACCENTS:
            tag, glyph = _ACCENTS[cmd]
            return f'<{tag} accent="true">{self.parse_group_arg()}<mo>{glyph}</mo></{tag}>'
        if cmd in ("text", "textrm", "textbf", "textit", "mbox"):
            safe = esc(self.parse_raw_braced_text())
            if safe.startswith(" "):
                safe = "&#xA0;" + safe[1:]
            if safe.endswith(" "):
                safe = safe[:-1] + "&#xA0;"
            return f'<mtext{" mathvariant=\"bold\"" if cmd == "textbf" else ""}>{safe}</mtext>'
        if cmd in _VARIANT_CMDS:
            txt = self.parse_raw_braced_text()
            if cmd == "mathbb":
                txt = "".join(_BLACKBOARD_MAP.get(ch, ch) for ch in txt)
            return f'<mi mathvariant="{_VARIANT_CMDS[cmd]}">{esc(txt)}</mi>'
        if cmd in ("mathbf", "boldsymbol", "bm", "mathit"):
            return f'<mstyle mathvariant="{"italic" if cmd == "mathit" else "bold"}">{self.parse_group_arg()}</mstyle>'
        if cmd == "pmod":
            return f'<mrow><mspace width="0.4em"/><mo>(</mo><mi mathvariant="normal">mod</mi><mspace width="0.22em"/>{self.parse_group_arg()}<mo>)</mo></mrow>'
        if cmd == "left":
            l_d, inner, r_d = self._parse_fence(), self.parse_sequence(), ""
            if self.peek() and self.peek().val == r"\right":
                self.pop()
                r_d = self._parse_fence()
            return f'<mrow>{f"<mo stretchy=\"true\">{esc(l_d)}</mo>" if l_d else ""}{inner}{f"<mo stretchy=\"true\">{esc(r_d)}</mo>" if r_d else ""}</mrow>'
        if cmd == "begin":
            return self._parse_environment(self.parse_raw_braced_text().strip())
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
        return '<mspace linebreak="newline"/>' if cmd == "\\" else f'<mi mathvariant="normal">{esc(cmd)}</mi>'

    def _parse_fence(self) -> str:
        t = self.pop()
        if t is None or t.val == ".":
            return ""
        return _SYMBOLS_MO.get(t.val[1:], t.val[1:]) if t.kind == "cmd" else t.val

    def _parse_environment(self, env: str) -> str:
        if env == "array" and self.peek() and self.peek().val == "{":
            self.parse_raw_braced_text()
        rows, cur_row = [], []
        while (t := self.peek()) is not None:
            if t.kind == "cmd" and t.val == r"\end":
                self.pop()
                self.parse_raw_braced_text()
                break
            cell: List[str] = []
            while (c := self.peek()) is not None and c.val != "&" and not (c.kind == "cmd" and c.val in (r"\\", r"\end")):
                if node := self.parse_scripted():
                    cell.append(node)
            cur_row.append("".join(cell) if len(cell) <= 1 else f"<mrow>{''.join(cell)}</mrow>")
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
        table = "<mtable>" + "".join("<mtr>" + "".join(f"<mtd>{c}</mtd>" for c in r) + "</mtr>" for r in rows) + "</mtable>"
        lf, rf = _ENV_FENCES.get(env, ("", ""))
        if not (lf or rf):
            return table
        return f'<mrow>{f"<mo stretchy=\"true\">{esc(lf)}</mo>" if lf else ""}{table}{f"<mo stretchy=\"true\">{esc(rf)}</mo>" if rf else ""}</mrow>'


@lru_cache(maxsize=4096)
def latex_to_mathml(expr: str, display: bool = False) -> str:
    """Convert a LaTeX math expression into 100% offline standards-compliant MathML Core."""
    raw = str(expr or "").strip()
    if not raw:
        return ""
    body = _LatexParser(raw, _lex_latex(raw), display=display).parse_sequence()
    mode = "block" if display else "inline"
    return f'<math xmlns="{_MATHML_NS}" display="{mode}" class="sn-math sn-math-{mode}">{body}</math>'


# ---------------------------------------------------------------------------
# 2. Atomic Inline Tokenizer & Operator-Safe Emphasis Engine
# ---------------------------------------------------------------------------

@dataclass
class InlineToken:
    kind: str
    value: str


def _find_closing_single_dollar(s: str, start: int) -> int:
    n = len(s)
    if start + 1 >= n or s[start + 1].isspace() or s[start + 1] == "$":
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
            if i <= start + 1 or s[i - 1].isspace() or (i + 1 < n and s[i + 1].isdigit()):
                return -1
            return -1 if re.match(r"^\d+(?:[.,]\d+)?\s+[A-Za-z\u4e00-\u9fff]", s[start + 1 : i]) else i
        i += 1
    return -1


def tokenize_inline(text: str) -> List[InlineToken]:
    """Single-pass atomic tokenizer separating math, inline code, and whitelisted tags from prose."""
    s = str(text if text is not None else "")
    if "$" not in s and "<" not in s:
        return [InlineToken("text", s)] if s else []
    tokens, n, i, buf = [], len(s), 0, []

    def _flush() -> None:
        if buf:
            tokens.append(InlineToken("text", "".join(buf)))
            buf.clear()

    while i < n:
        ch = s[i]
        if ch == "\\" and i + 1 < n and s[i + 1] == "$":
            _flush()
            tokens.append(InlineToken("literal", "$"))
            i += 2
        elif ch == "$" and i + 1 < n and s[i + 1] == "$":
            end = s.find("$$", i + 2)
            if end != -1 and s[i + 2 : end].strip():
                _flush()
                tokens.append(InlineToken("math_display", s[i + 2 : end].strip()))
                i = end + 2
                continue
            buf.append(ch)
            i += 1
        elif ch == "$":
            if (end := _find_closing_single_dollar(s, i)) != -1:
                _flush()
                tokens.append(InlineToken("math_inline", s[i + 1 : end]))
                i = end + 1
                continue
            buf.append(ch)
            i += 1
        elif ch == "<" and s[i : i + 6].lower() == "<code>" and (m_c := _CODE_HTML_RE.match(s, i)):
            _flush()
            tokens.append(InlineToken("code_html", m_c.group(1)))
            i = m_c.end()
        elif ch == "<" and (m_t := _SAFE_INLINE_HTML_RE.match(s, i)):
            _flush()
            tokens.append(InlineToken("safe_tag", m_t.group(1)))
            i = m_t.end()
        else:
            buf.append(ch)
            i += 1
    _flush()
    return tokens


def _is_plausible_inc_var(ident: str) -> bool:
    return bool(ident) and not _RE_UPPER_ACRONYM.search(ident)


def _protect_code_plus_tokens(s: str) -> Tuple[str, List[str]]:
    if "++" not in s and "==" not in s and "**" not in s:
        return s, []
    tokens: List[str] = []

    def _stash(val: str) -> str:
        tokens.append(val)
        return f"\uE000P{len(tokens) - 1}\uE001"

    def _has_open_ul_before(text: str, pos: int) -> bool:
        # True when the current line prefix before `pos` has an odd count of un-stashed `++` tokens
        # and the latest one starts a span (`++` followed by non-space).
        line_start = text.rfind("\n", 0, pos) + 1
        hits = list(_RE_PLUS_PAIR.finditer(text[line_start:pos]))
        if len(hits) % 2 == 0:
            return False
        after_open = line_start + hits[-1].end()
        return after_open < pos and not text[after_open].isspace()

    def _sub_lang_plus(m: re.Match[str]) -> str:
        start, end = m.start(), m.end()
        nl = s.find("\n", end)
        rest = s[end : (nl if nl != -1 else len(s))]
        if start >= 2 and s[start - 2 : start] == "++" and (start == 2 or s[start - 3] != "+"):
            if re.match(r"^[，。、；：！？,.;:!?）)\]》」]\s*\+\+\S", rest) or not re.match(r"^(?!\s*\+\+)(?:(?!\+\+)[^\n])*?(?<!\s)\+\+(?!\+)", rest):
                return m.group(0)
        if _has_open_ul_before(s, start) and not _RE_PLUS_PAIR.search(rest):
            return m.group(0)
        return _stash(m.group(0))

    if "++" in s:
        s = _RE_CODE_LANG_PLUS.sub(_sub_lang_plus, s)
    for idx_p, pat in enumerate(_RE_PROTECT_PATTERNS):
        if idx_p == 2:
            # Keep C/C++ `->`, `::`, `[]` and bare `obj.val++` protected; let file paths/extensions close an active `++...` span.
            def _sub_post_lval(m: re.Match[str]) -> str:
                tok = m.group(0)
                body = tok[:-2]
                is_file = (m.start() > 0 and s[m.start() - 1] in "/\\") or bool(_RE_PATH_OR_EXT.search(body))
                if is_file and ("." in body and "->" not in body and "::" not in body and "[" not in body) and _has_open_ul_before(s, m.start()):
                    return tok
                return _stash(tok)

            s = pat.sub(_sub_post_lval, s)
        else:
            s = pat.sub(lambda m: _stash(m.group(0)), s)
    if "++" not in s:
        return s, tokens

    out_lines: List[str] = []
    for line in s.split("\n"):
        matches = list(_RE_PLUS_PAIR.finditer(line)) if "++" in line else []
        if not matches:
            out_lines.append(line)
            continue

        def _post_id(pos: int, end: int) -> Optional[str]:
            if not _RE_POSTFIX_AFTER.match(line[end:]):
                return None
            m_id = _RE_POSTFIX_IDENT.search(line[:pos])
            ident = m_id.group(1) if m_id else ""
            return ident if _is_plausible_inc_var(ident) else None

        def _has_close(idx_after: int, pre_id: str, pre_end: int) -> bool:
            for k in range(idx_after + 1, len(matches)):
                mp, me = matches[k].start(), matches[k].end()
                if mp > 0 and not line[mp - 1].isspace():
                    pid = _post_id(mp, me)
                    if not pid:
                        return True
                    mid = line[pre_end : mp - len(pid)]
                    if _RE_INC_PAIR_SEP.match(mid) or (len(pre_id) <= 2 and len(pid) <= 2 and not (pre_id.isupper() and pid.isupper())):
                        continue
                    return True
            return False

        buf, last, in_ul = [], 0, False
        for idx_m, m in enumerate(matches):
            pos, end = m.start(), m.end()
            if in_ul:
                if pos > 0 and not line[pos - 1].isspace():
                    in_ul = False
                continue
            if _post_id(pos, end):
                buf.extend((line[last:pos], _stash("++")))
                last = end
                continue
            is_pre = pos == 0 or not (line[pos - 1].isalnum() or line[pos - 1] in "_+")
            m_pre = _RE_PREFIX_AFTER.match(line[end:]) if is_pre else None
            if m_pre and _is_plausible_inc_var(m_pre.group(1)) and not _has_close(idx_m, m_pre.group(1), end + len(m_pre.group(1))):
                buf.extend((line[last:pos], _stash("++")))
                last = end
                continue
            if end < len(line) and not line[end].isspace() and any(matches[k].start() > 0 and not line[matches[k].start() - 1].isspace() for k in range(idx_m + 1, len(matches))):
                in_ul = True
        buf.append(line[last:])
        out_lines.append("".join(buf))
    return "\n".join(out_lines), tokens


def _restore_tokens(s: str, tokens: List[str], escape: bool = False) -> str:
    for idx, tok in enumerate(tokens):
        s = s.replace(f"\uE000P{idx}\uE001", esc(tok) if escape else tok)
    return s


_restore_code_plus_tokens = _restore_tokens
_EMPH_SPECS: Tuple[Tuple[str, re.Pattern[str], str, str], ...] = (
    ("red", _RE_EMPH_RED, '<span class="hl-red">', "</span>"),
    ("ul", _RE_EMPH_UL, '<span class="hl-underline">', "</span>"),
    ("bold", _RE_EMPH_BOLD, "<strong>", "</strong>"),
)


def _walk_emph(s: str, wrap_fn: Callable[[str, str, str, str], str], skip: frozenset[str] = frozenset()) -> str:
    out, pos, n = [], 0, len(s)
    while pos < n:
        sub, best = s[pos:], None
        for kind, pat, otag, ctag in _EMPH_SPECS:
            if kind not in skip and (m := pat.search(sub)) is not None and (best is None or m.start() < best[1].start()):
                best = (kind, m, otag, ctag)
        if best is None:
            out.append(sub)
            break
        kind, m, otag, ctag = best
        if m.start():
            out.append(sub[: m.start()])
        out.append(wrap_fn(kind, _walk_emph(m.group(1), wrap_fn, skip | {kind}), otag, ctag))
        pos += m.end()
    return "".join(out)


@lru_cache(maxsize=4096)
def _strip_rich_markup_cached(raw: str) -> str:
    if not raw or not any(ch in raw for ch in ("*", "+", "=", "$", "<")):
        return raw.strip()
    out: List[str] = []
    for tok in tokenize_inline(raw):
        if tok.kind in ("math_display", "math_inline", "code_html", "literal"):
            out.append(tok.value)
        elif tok.kind != "safe_tag":
            s_prot, ptoks = _protect_code_plus_tokens(_RE_WHITELIST_HTML_TAG.sub("", tok.value))
            out.append(_restore_tokens(_walk_emph(s_prot, lambda _k, inner, _o, _c: inner), ptoks))
    return "".join(out).strip()


def strip_rich_markup(text: Any) -> str:
    return _strip_rich_markup_cached(str(text if text is not None else ""))


def _clean_chapter_title(chapter_title: str) -> str:
    orig = strip_rich_markup(chapter_title)
    return _RE_CHAPTER_PREFIX.sub("", orig).strip() or orig


def format_chapter_heading(chapter_num: Any, chapter_title: str) -> str:
    return f"第{chapter_num}章 {_clean_chapter_title(chapter_title)}"


def _render_prose_segment(raw: str, preserve_br: bool = True) -> str:
    prot, ptoks = _protect_code_plus_tokens(raw)
    rendered = _restore_tokens(_walk_emph(esc(prot), lambda _k, inner, o, c: f"{o}{inner}{c}"), ptoks, escape=True)
    return rendered.replace("\n", "<br>") if preserve_br else rendered


@lru_cache(maxsize=4096)
def _render_rich_inline_cached(raw: str, preserve_br: bool = True) -> str:
    if not raw:
        return ""
    if not any(ch in raw for ch in _INLINE_SPECIAL):
        return esc(raw)
    parts: List[str] = []
    for tok in tokenize_inline(raw):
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
            parts.append('<span class="hl-underline">' if low == "u" else ("</span>" if low == "/u" else f"<{inner}>"))
        else:
            parts.append(_render_prose_segment(tok.value, preserve_br=preserve_br))
    return "".join(parts)


def render_rich_inline(text: Any, preserve_br: bool = True) -> str:
    return _render_rich_inline_cached(str(text if text is not None else ""), preserve_br)


def esc_br(text: Any) -> str:
    return render_rich_inline(text, preserve_br=True)


def render_code_with_lab_highlights(c_raw: str, text_markers: Optional[bool] = None) -> Tuple[str, bool]:
    """Render code block text, escaping HTML and highlighting [[RED]]...[[/RED]] spans."""
    if text_markers is None:
        text_markers = os.environ.get("STARNOTE_LAB_TEXT_MARKERS", "").strip() == "1"
    if "[[RED]]" not in c_raw:
        return esc(c_raw.replace("[[/RED]]", "")), False
    parts, last, has_red = [], 0, False
    for m in _RE_CODE_LAB_RED.finditer(c_raw):
        if m.start() > last:
            parts.append(esc(c_raw[last : m.start()].replace("[[RED]]", "").replace("[[/RED]]", "")))
        inner = m.group(1).replace("[[RED]]", "").replace("[[/RED]]", "")
        if text_markers:
            ls, le = c_raw.rfind("\n", 0, m.start()) + 1, c_raw.find("\n", m.end())
            before, after = c_raw[ls : m.start()], c_raw[m.end() : (len(c_raw) if le == -1 else le)]
            if "\n" not in inner and (before.strip() or after.strip()):
                parts.append(f'<span class="code-lab-marker">【实验必填→</span><span class="code-lab-fill">{esc(inner)}</span><span class="code-lab-marker">←必填结束】</span>')
            else:
                indent = before if before else re.match(r"[ \t]*", inner).group(0)  # type: ignore[union-attr]
                parts.append(f'{"" if before else esc(indent)}<span class="code-lab-marker">【实验必填-开始】</span>\n{esc(before)}<span class="code-lab-fill">{esc(inner)}</span>\n{esc(indent)}<span class="code-lab-marker">【实验必填-结束】</span>')
        else:
            parts.append(f'<span class="code-lab-fill">{esc(inner)}</span>')
        has_red, last = True, m.end()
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
        return '<ul class="kp-list">' + "".join(f"<li>{render_rich_inline(_RE_BLOCK_BULLET.sub(r'\\1', it.strip()))}</li>" for it in items) + "</ul>"
    raw = str(value).replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        return ""
    lines, out, i, has_prev = raw.split("\n"), [], 0, False
    n = len(lines)
    while i < n:
        ln, stripped = lines[i], lines[i].strip()
        if not stripped:
            i += 1
            continue
        if stripped.startswith("$$") and stripped.endswith("$$") and len(stripped) > 4:
            out.append(f'<div class="math-display-wrap">{latex_to_mathml(stripped[2:-2].strip(), display=True)}</div>')
            i, has_prev = i + 1, True
            continue
        if _RE_BLOCK_BULLET.match(ln):
            lis = []
            while i < n and (mb := _RE_BLOCK_BULLET.match(lines[i])):
                lis.append(f"<li>{render_rich_inline(mb.group(1).strip())}</li>")
                i += 1
            out.append(f'<ul class="kp-list">{"".join(lis)}</ul>')
            has_prev = True
            continue
        if _RE_BLOCK_NUM.match(ln):
            j, nums = i, []
            while j < n and (mn := _RE_BLOCK_NUM.match(lines[j])):
                nums.append((int(mn.group(1)), mn.group(2).strip()))
                j += 1
            if len(nums) >= 2 or has_prev:
                sa = f' start="{nums[0][0]}"' if nums[0][0] != 1 else ""
                out.append(f'<ol class="kp-olist"{sa}>' + "".join(f"<li>{render_rich_inline(t)}</li>" for _, t in nums) + "</ol>")
                i = j
            else:
                out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
                i += 1
            has_prev = True
            continue
        for pat in (_RE_BLOCK_SUBNUM, _RE_BLOCK_CN_NUM):
            if pat.match(ln):
                j, subs = i, []
                while j < n and (ms := pat.match(lines[j])):
                    subs.append((ms.group(1), ms.group(2).strip()))
                    j += 1
                if len(subs) >= 2:
                    out.append('<ul class="kp-plain-list">' + "".join(f'<li><span class="sub-idx">{esc(m)}</span> {render_rich_inline(t)}</li>' for m, t in subs) + "</ul>")
                    i = j
                else:
                    out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
                    i += 1
                has_prev = True
                break
        else:
            out.append(f'<p class="body-p">{render_rich_inline(stripped)}</p>')
            i, has_prev = i + 1, True
    return "".join(out)


def collect_emphasis_stats(obj: Any, bold_counter: Counter[str], ul_counter: Counter[str], red_counter: Counter[str]) -> int:
    """Recursively collect emphasis phrase counts and non-whitespace plain char count."""
    if isinstance(obj, str):
        total = 0
        for tok in tokenize_inline(obj):
            if tok.kind in ("math_display", "math_inline", "code_html", "literal"):
                total += len(_RE_WS.sub("", tok.value))
            elif tok.kind != "safe_tag":
                s_prot, ptoks = _protect_code_plus_tokens(_RE_WHITELIST_HTML_TAG.sub("", tok.value))

                def _record(kind: str, inner: str, _o: str, _c: str) -> str:
                    if phrase := _restore_tokens(inner, ptoks).strip():
                        (bold_counter if kind == "bold" else (ul_counter if kind == "ul" else red_counter))[phrase] += 1
                    return inner

                total += len(_RE_WS.sub("", _restore_tokens(_walk_emph(s_prot, _record), ptoks)))
        return total
    if isinstance(obj, list):
        return sum(collect_emphasis_stats(x, bold_counter, ul_counter, red_counter) for x in obj)
    if isinstance(obj, dict):
        return sum(collect_emphasis_stats(v, bold_counter, ul_counter, red_counter) for k, v in obj.items() if k not in ("file", "svg_spec") and not (k == "code" and isinstance(v, str)))
    return 0


def analyze_emphasis(text: str) -> Dict[str, Any]:
    b_c, u_c, r_c = Counter(), Counter(), Counter()
    chars = collect_emphasis_stats(str(text or ""), b_c, u_c, r_c)
    return {"bold": list(b_c.elements()), "underline": list(u_c.elements()), "red": list(r_c.elements()), "plain_chars": chars}
