#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Offline Multi-Signal Core-Focus & Highlight Intelligence Engine (course ppt v6)."""
from __future__ import annotations

import html, re
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

_TIER_LABELS = {"core": "★ 核心必考", "key": "◆ 重点机制", "aux": "· 一般提示"}
_RE_TAG, _RE_WS, _RE_PURE_ASCII, _RE_WORD = re.compile(r"<[^>]+>"), re.compile(r"\s+"), re.compile(r"^[a-z0-9_]+$"), re.compile(r"[a-z0-9_]+")
_RE_EMPH_RED = re.compile(r"(?<!=)==(?!\s|=)((?:(?!==)[^\n])+?)(?<!\s)==(?!(?:=(?!=)))")
_RE_EMPH_UL = re.compile(r"(?<!\+)\+\+(?!\s|\+)((?:(?!\+\+)[^\n])+?)(?<!\s)\+\+(?!\+(?!\+))")
_RE_STRIP_MARK = re.compile(r"==|\+\+|\*\*|`|^\s*[-•·]\s*")
_RE_TRIM_PUNCT = re.compile(r"^[\s，。、；：！？,.;:!?\"'“”‘’]+|[\s，。、；：！？,.;:!?\"'“”‘’]+$")
_RE_CLASS_ATTR = re.compile(r'\bclass\s*=\s*(?:"([^"]*)"|\'([^\']*)\')', re.I)
_RE_TOK = re.compile(r"(<!--.*?-->|<(/?)([a-zA-Z][a-zA-Z0-9]*)\b([^>]*)>)", re.S)
_VOID_TAGS = frozenset({"br", "hr", "img", "input", "meta", "link", "source", "area", "col", "wbr", "embed", "param"})
_HARD_SKIP = frozenset({"pre", "code", "script", "style", "math", "svg", "h1", "h2", "h3"})
_PROMO_SKIP = _HARD_SKIP | frozenset({"a", "button", "textarea", "option", "select", "title"})
_STOP_EXACT = frozenset({"如下", "主要", "注意", "方法", "内容", "相关", "进行", "实现", "问题", "一般", "可以", "通过", "包括", "例如", "比如", "用于", "常见", "说明", "基本", "具体", "以下", "以上", "其中", "因此", "所以", "如果", "然后", "需要", "应该", "使用", "重点", "小结", "概述", "简介", "介绍", "特点", "优点", "缺点", "作用", "功能", "概念", "定义", "原理", "步骤", "注意事项", "核心内容", "主要内容", "基本原理", "详细说明", "操作步骤", "常见用法", "补充说明", "参考", "如下所示", "如下所述"})
_FILLER_WORDS = ("如下", "主要", "注意", "方法", "内容", "相关", "进行", "实现", "问题", "一般", "可以", "通过")
_RE_FILLER_COMBO = re.compile(r"^(?:如下|以下|以上|主要|注意|通过|一般|可以|包括|相关|进行|实现|使用|需要|常见|具体|例如|比如|详见|参见|方法|内容|问题|基本|重要){1,4}(?:的|步骤|方法|内容|问题|方式|作用|特点|说明|情况|过程|流程|事项|要点|部分)?$")
_RE_TECH_TOKEN = re.compile(
    r"@[A-Za-z][A-Za-z0-9_]*|(?<![A-Za-z0-9_])(?:[A-Za-z][A-Za-z0-9_-]*\.(?:xml|properties|java|jsp|html?|css|js|ts|py|sql|bat|sh|cmd|ya?ml|json|conf|ini|war|jar|class)|"
    r"[a-z][a-z0-9_]*(?:\.[A-Za-z*][A-Za-z0-9_*]*)+|(?:bin|conf|webapps|WEB-INF|META-INF)/[A-Za-z0-9_.-]+|"
    r"[A-Z][a-z0-9]+[A-Z][A-Za-z0-9]*|[a-z]+[A-Z][A-Za-z0-9]*|[A-Z]{2,}_[A-Z0-9_]+|"
    r"(?:HTTP/?[12]?|HTTPS|TCP|UDP|DNS|URL|URI|UTF-8|GBK|JSON|XML|HTML5?|CSS3?|SQL|JDBC|JSP|MVC|API|JDK|JRE|JVM|WAR|JAR|GET|POST|PUT|DELETE|COOKIE|SESSION|CORS|XSS|CSRF|TLS|SSL|REST|DOM|MIME|DAO|DTO|POJO|IOC|AOP|ORM)|"
    r"8080|8005|8009|8443|3306|6379|400|401|403|404|405|500|502|503|301|302|304|200)(?![A-Za-z0-9_])"
)
_RE_TECH_CUE = re.compile(_RE_TECH_TOKEN.pattern + r"|(?<![A-Za-z0-9_])\d{3,5}(?![A-Za-z0-9_])|[=<>≤≥≠±∑∏∫√^]|(?:默认|必须|严禁|禁止|区别|先.{1,6}后|等同于|冲突|空指针|乱码|无状态|线程安全|幂等|唯一)")
_BAD_TOK = frozenset({"e.g", "i.e", "etc"})
_clean = lambda r: _RE_TRIM_PUNCT.sub("", _RE_WS.sub(" ", _RE_STRIP_MARK.sub("", html.unescape(_RE_TAG.sub("", str(r or ""))))))
_norm = lambda r: _clean(r).lower()
_flatten = lambda o: "" if (o is None or isinstance(o, bool)) else (o if isinstance(o, str) else (" ".join(_flatten(v) for v in (o.values() if isinstance(o, dict) else o)) if isinstance(o, (dict, list, tuple)) else str(o)))
_has_term = lambda tn, hay, ws=None: bool(tn and hay and ((tn in ws if ws is not None else re.search(rf"(?<![a-z0-9_]){re.escape(tn)}(?![a-z0-9_])", hay) is not None) if _RE_PURE_ASCII.match(tn) else (tn in hay)))
_tier_of = lambda sc: "core" if sc >= 72 else ("key" if sc >= 45 else "aux")
_word_rx = lambda et, t: (r"(?<![A-Za-z0-9_])" if _RE_PURE_ASCII.match(t.lower()) else "") + re.escape(et) + (r"(?![A-Za-z0-9_])" if _RE_PURE_ASCII.match(t.lower()) else "")
_attrs = lambda tier, sc, rs: (f' data-focus-tier="{tier}" data-focus-score="{sc}" data-focus-reason="{html.escape(rs, quote=True)}"' + ("" if tier == "aux" else f' title="{html.escape(f"{_TIER_LABELS[tier]} ({sc}分)" + (f" · {rs}" if rs else ""), quote=True)}"'))

def _score_signals(cl: str, nk: str, kind: str = "", in_a: bool = False, in_s: bool = False, in_core: bool = False, in_pit: bool = False, cross: bool = False, tok_hit: bool = False) -> Tuple[str, int, List[str]]:
    ht = bool(_RE_TECH_CUE.search(cl))
    pen, pr = ((45, "过短片段") if len(nk) < 2 else (50, "泛化填充词") if (nk in _STOP_EXACT or (not ht and _RE_FILLER_COMBO.match(nk))) else (38, "过长泛化句") if (not ht and len(nk) > 26) else (35, "泛化表述") if (not ht and len(nk) <= 10 and any(w in nk for w in _FILLER_WORDS)) else (0, ""))
    if pen: sc = max(0, (14 if kind == "red" else (8 if kind == "ul" else 0)) - pen); return _tier_of(sc), sc, [pr]
    pairs = ((in_a, 32, "习题答案命中"), (not in_a and in_s, 26, "习题考查"), (not in_a and not in_s and tok_hit, 24, "关联真题词"), (in_core, 22, "核心考纲"), (in_pit, 18, "易错点/提示"), (ht, 16, "技术/规则锚点"), (kind == "red", 14, "标红强调"), (kind == "ul", 8, "下划线强调"), (cross, 6, "跨考点关联"))
    sc = max(0, min(100, sum(pt for c, pt, _ in pairs if c))); return _tier_of(sc), sc, [lb for c, _, lb in pairs if c]

def analyze_course_focus(chapters: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
    ans_p, stem_p, syl_p, kp_recs = [], [], [], []
    def _ingest_ex(exs: Sequence[Any]) -> None:
        for ex in exs:
            if not isinstance(ex, dict): continue
            if ex.get("syllabus_named"): syl_p.append(_flatten(ex).lower())
            ans_p.append(_clean(_flatten(ex.get("answer")) + " " + _flatten(ex.get("explanation"))).lower())
            stem_p.append(_clean(_flatten(ex.get("stem")) + " " + _flatten(ex.get("question"))).lower())
    for ch in chapters or ():
        if (cs := _flatten(ch.get("syllabus_card")).lower()): syl_p.append(cs)
        _ingest_ex(list(ch.get("exercises") or ()) + list(ch.get("mock_exercises") or ()))
        for sec in ch.get("sections") or ():
            sl = str(sec.get("exam_level") or "")
            for kp in sec.get("knowledge_points") or ():
                kid = str(kp.get("kp_id") or kp.get("kp_title") or "").strip()
                if (ks := _flatten(kp.get("syllabus_card")).lower()): syl_p.append(ks)
                kex = list(kp.get("exercises") or ()) + list(kp.get("examples") or ()); _ingest_ex(kex)
                pit = _clean(_flatten(kp.get("pitfalls")) + " " + _flatten(kp.get("teacher_notes")) + " " + _flatten(kp.get("teacher_hint"))).lower()
                raw = _flatten(kp); kp_recs.append((kid, str(kp.get("exam_level") or sl).lower() == "core" or any(isinstance(e, dict) and e.get("syllabus_named") for e in kex), pit, set(_RE_WORD.findall(pit)), raw, _clean(raw)))
    ex_ans, ex_stem, syl = " \n ".join(ans_p), " \n ".join(stem_p), " \n ".join(syl_p)
    ans_w, stem_w, syl_w = set(_RE_WORD.findall(ex_ans)), set(_RE_WORD.findall(ex_stem)), set(_RE_WORD.findall(syl))
    cands: Dict[str, Dict[str, Any]] = {}
    def _touch(raw: str, kind: str, kid: str, core: bool, pit: bool) -> None:
        cl = _clean(raw); nk = cl.lower()
        if not nk or len(nk) > 64 or nk in _BAD_TOK: return
        e = cands.setdefault(nk, {"term": cl, "count": 0, "kp_ids": [], "kind": "", "core": False, "pit": False})
        e["count"] += 1; e["core"] = e["core"] or core; e["pit"] = e["pit"] or pit
        if kid and kid not in e["kp_ids"]: e["kp_ids"].append(kid)
        if kind == "red" or (kind == "ul" and e["kind"] != "red"): e["kind"] = kind
    for kid, is_core, pit_t, pit_w, raw, plain in kp_recs:
        for rx, k in ((_RE_EMPH_RED, "red"), (_RE_EMPH_UL, "ul")):
            for m in rx.finditer(raw): _touch(m.group(1), k, kid, is_core, _has_term(_norm(m.group(1)), pit_t, pit_w))
        seen_t: Set[str] = set()
        for m in _RE_TECH_TOKEN.finditer(plain):
            tk = m.group(0).rstrip(".") if m.group(0).endswith(".") else m.group(0); tn = tk.lower()
            if len(tn) >= 2 and tn not in seen_t and tn not in _BAD_TOK and len(seen_t) < 40:
                seen_t.add(tn); _touch(tk, "", kid, is_core or _has_term(tn, syl, syl_w), _has_term(tn, pit_t, pit_w))
    ex_toks = {m.group(0).lower().rstrip(".") for m in _RE_TECH_TOKEN.finditer(ex_ans + " " + ex_stem)}
    terms: Dict[str, Dict[str, Any]] = {}; auto_pool: Dict[str, List[Tuple[int, int, str]]] = {}
    for nk, e in cands.items():
        cl = e["term"]; in_a, in_s = _has_term(nk, ex_ans, ans_w), _has_term(nk, ex_stem, stem_w)
        tok_hit = not in_a and not in_s and len(nk) > 10 and any(m.group(0).lower().rstrip(".") in ex_toks for m in _RE_TECH_TOKEN.finditer(cl))
        tier, sc, rs = _score_signals(cl, nk, e["kind"], in_a, in_s, e["core"] or _has_term(nk, syl, syl_w), e["pit"], len(e["kp_ids"]) >= 2, tok_hit)
        terms[nk] = {"term": cl, "score": sc, "tier": tier, "reasons": rs, "count": e["count"], "kp_ids": e["kp_ids"]}
        if sc >= 75 and len(cl) <= 28:
            for kid in e["kp_ids"]: auto_pool.setdefault(kid, []).append((sc, e["count"], cl))
    top = sorted((v for v in terms.values() if v["tier"] in ("core", "key")), key=lambda x: (-x["score"], -x["count"], x["term"]))[:24]
    return {"terms": terms, "top_terms": top, "kp_auto_terms": {k: [t for _, _, t in sorted(vs, key=lambda x: (-x[0], -x[1], x[2]))[:2]] for k, vs in auto_pool.items()}}

def classify_highlight_span(text: str, kind: str, focus_index: Optional[Dict[str, Any]] = None, kp_context: Optional[Dict[str, Any]] = None) -> Tuple[str, int, str]:
    cl = _clean(text); nk = cl.lower()
    if focus_index and (hit := (focus_index.get("terms") or {}).get(nk)): return hit["tier"], int(hit["score"]), " · ".join(hit.get("reasons") or ())
    ctx = kp_context or {}
    pit = _clean(_flatten(ctx.get("pitfalls")) + " " + _flatten(ctx.get("teacher_notes")) + " " + _flatten(ctx.get("teacher_hint"))).lower()
    ex_a = _clean(_flatten([(e.get("answer", ""), e.get("explanation", "")) for e in (ctx.get("exercises") or ()) if isinstance(e, dict)])).lower()
    in_a = _has_term(nk, ex_a); tok_hit = bool(focus_index and not in_a and any(v["score"] >= 72 and len(k) >= 3 and _has_term(k, nk) for k, v in (focus_index.get("terms") or {}).items()))
    tier, sc, rs = _score_signals(cl, nk, kind, in_a, False, str(ctx.get("exam_level") or "").lower() == "core", _has_term(nk, pit), False, tok_hit)
    return tier, sc, " · ".join(rs)

def _span_close(src: str, pos: int) -> int:
    d = 1
    for m in _RE_TOK.finditer(src, pos):
        if m.group(3) and m.group(3).lower() == "span" and not m.group(1).endswith("/>"):
            if (d := d + (-1 if m.group(2) else 1)) == 0: return m.start()
    return -1

def annotate_html_highlights(html_str: str, focus_index: Optional[Dict[str, Any]], kp_context: Optional[Dict[str, Any]] = None) -> str:
    if not html_str: return html_str
    out, pos, skip_d, hl_d, exp_cnt = [], 0, 0, [], 0
    for m in _RE_TOK.finditer(html_str):
        out.append(html_str[pos:m.start()]); tok, cl, tag, at = m.group(1), bool(m.group(2)), (m.group(3) or "").lower(), m.group(4) or ""
        if tag in _HARD_SKIP and not tok.endswith("/>"): skip_d = max(0, skip_d - 1) if cl else skip_d + 1
        elif tag == "span" and not tok.endswith("/>"):
            if cl: hl_d and hl_d.pop()
            else:
                cm = _RE_CLASS_ATTR.search(at); cls = set((cm.group(1) or cm.group(2) or "").split()) if cm else set(); is_hl = bool(cls & {"hl-red", "hl-underline"})
                if is_hl and skip_d == 0 and not any(hl_d):
                    exp_cnt += 1
                    if "data-focus-tier=" not in at.lower():
                        cp = _span_close(html_str, m.end())
                        tok = tok[:-1] + _attrs(*classify_highlight_span(html_str[m.end():cp] if cp != -1 else "", "red" if "hl-red" in cls else "ul", focus_index, kp_context)) + ">"
                hl_d.append(is_hl)
        out.append(tok); pos = m.end()
    out.append(html_str[pos:]); res = "".join(out)
    kid = str((kp_context or {}).get("kp_id") or (kp_context or {}).get("kp_title") or "").strip()
    auto_list = ((focus_index or {}).get("kp_auto_terms") or {}).get(kid) or []
    if exp_cnt >= 2 or not auto_list: return res
    esc_map = {html.escape(t, quote=False): t for t in sorted(auto_list[:2], key=len, reverse=True)}
    rx, done = re.compile("|".join(_word_rx(et, t) for et, t in esc_map.items())), set()
    def _sub(mm: re.Match[str]) -> str:
        t = esc_map[mm.group(0)]
        if t in done or len(done) >= 2: return mm.group(0)
        done.add(t); ti = ((focus_index or {}).get("terms") or {}).get(t.lower()) or {}
        return f'<span class="hl-underline hl-auto"{_attrs(ti.get("tier", "core"), int(ti.get("score", 78)), " · ".join(ti.get("reasons") or ["核心考点"]))}>{mm.group(0)}</span>'
    p_out, pos, p_skip, hl_d = [], 0, 0, []
    for m in _RE_TOK.finditer(res):
        if m.start() > pos: seg = res[pos:m.start()]; p_out.append(rx.sub(_sub, seg) if (p_skip == 0 and not any(hl_d) and len(done) < 2) else seg)
        tok, cl, tag, at = m.group(1), bool(m.group(2)), (m.group(3) or "").lower(), m.group(4) or ""
        if tag in _PROMO_SKIP and not tok.endswith("/>") and tag not in _VOID_TAGS: p_skip = max(0, p_skip - 1) if cl else p_skip + 1
        elif tag == "span" and not tok.endswith("/>"):
            if cl: hl_d and hl_d.pop()
            else: cm = _RE_CLASS_ATTR.search(at); hl_d.append(bool(set((cm.group(1) or cm.group(2) or "").split()) & {"hl-red", "hl-underline"}))
        p_out.append(tok); pos = m.end()
    if pos < len(res): p_out.append(rx.sub(_sub, res[pos:]) if (p_skip == 0 and not any(hl_d) and len(done) < 2) else res[pos:])
    return "".join(p_out)

def rank_slide_focus(slides: Sequence[Dict[str, Any]], max_terms: int = 10) -> Tuple[Set[str], List[str]]:
    df: Dict[str, int] = {}; weighted: Dict[str, Tuple[int, str]] = {}; n = len(slides)
    for sl in slides:
        seen_sl: Set[str] = set()
        for kind, key in (("red", "red_spans"), ("ul", "underline_spans")):
            for raw in (sl.get(key) or ()):
                cl = _clean(raw); nk = cl.lower()
                if not nk: continue
                if nk not in seen_sl: seen_sl.add(nk); df[nk] = df.get(nk, 0) + 1
                sc = _score_signals(cl, nk, kind)[1]
                if nk not in weighted or sc > weighted[nk][0]: weighted[nk] = (sc, cl)
    boiler = {nk for nk, c in df.items() if n >= 6 and c / n >= 0.40}
    return boiler, [cl for _, cl in sorted(((sc + min(12, df[nk] * 4), cl) for nk, (sc, cl) in weighted.items() if nk not in boiler and sc >= 10), key=lambda x: (-x[0], x[1]))[:max_terms]]
