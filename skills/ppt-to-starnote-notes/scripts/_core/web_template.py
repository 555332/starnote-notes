#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
HTML/CSS/JS template and single-pass placeholder substitution for course ppt v5.
"""

from __future__ import annotations

import re
from typing import Dict, FrozenSet


def substitute_template(template: str, mapping: Dict[str, str]) -> str:
    """Single-pass regex placeholder replacement so user content is never double-substituted."""
    if not mapping:
        return template
    pat = re.compile("|".join(re.escape(k) for k in mapping.keys()))
    return pat.sub(lambda m: mapping[m.group(0)], template)


STATIC_TEMPLATE_IDS: FrozenSet[str] = frozenset([
    'backTopBtn', 'blindQuizBtn', 'btnExportProgress', 'btnResetFilters', 'chkProgress',
    'collapseAllBtn', 'contentRoot', 'coreToggleBtn', 'dashCard', 'dashProgFill',
    'dashStatText', 'dashWrongCount', 'exitCoreBtn', 'exitQuizBtn', 'expandAllBtn',
    'filterBar', 'fontDecBtn', 'fontIncBtn', 'lbClose', 'lbImg', 'lbNext', 'lbPrev',
    'lbStage', 'lbTitle', 'lbZoomIn', 'lbZoomOut', 'lbZoomReset', 'lightbox', 'menuBtn',
    'progressLine', 'quizOnlyBtn', 'resumeCloseBtn', 'resumeGoBtn', 'resumeText',
    'resumeToast', 'searchClear', 'searchInput', 'searchResults', 'selChapter',
    'selLevel', 'selOrigin', 'selStatus', 'sidebar', 'sidebarBackdrop', 'sidebarNav',
    'themeSeg', 'toggleAllAnsBtn',
])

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
  .callout-box.callout-teacher { background: #F0FDFA; border-left-color: #0F766E; }
  .callout-box.callout-teacher .callout-head { color: #0F766E; }
  html[data-theme="dark"] .callout-box.callout-teacher { background: #0A2422; border-left-color: #2DD4BF; }
  html[data-theme="dark"] .callout-box.callout-teacher .callout-head { color: #5EEAD4; }

  /* Native MathML Core */
  math {
    font-family: "Cambria Math", "STIX Two Math", "Latin Modern Math", "Times New Roman", serif;
    font-size: 1.05em;
    color: inherit;
  }
  .math-display-wrap {
    margin: 8px 0 11px;
    padding: 8px 12px;
    background: var(--surface-soft);
    border-radius: 6px;
    text-align: center;
    overflow-x: auto;
  }

  /* Inline SVG Diagrams */
  .svg-fig-card {
    padding: 8px;
    background: #FFFFFF;
    border: 1px solid var(--accent-border);
    border-radius: 10px;
  }
  html[data-theme="dark"] .svg-fig-card { background: #F8FAFC; }
  html[data-theme="dark"] .svg-fig-card .fig-cap { color: #475569; }
  .sn-svg-diagram { max-width: 100%; height: auto; display: block; margin: 0 auto; }

  /* Interactive Mastery Dashboard, Filter Bar, Self-Grade & Blind Quiz */
  .dash-card {
    margin: 8px 10px 4px; padding: 8px 10px;
    background: var(--surface-soft); border: 1px solid var(--border-soft);
    border-radius: 8px; font-size: 12px;
  }
  .dash-stats { display: flex; justify-content: space-between; align-items: center; gap: 6px; margin-bottom: 6px; font-weight: 600; color: var(--text); font-variant-numeric: tabular-nums; }
  .dash-wrong { color: var(--danger-fg); font-weight: 700; }
  .prog-track { height: 6.5px; background: var(--border-soft); border-radius: 99px; overflow: hidden; margin-bottom: 6px; }
  .prog-fill { height: 100%; background: var(--accent); width: 0%; transition: width 0.25s ease; }
  .dash-export-btn {
    width: 100%; border: 1px solid var(--border); background: var(--surface); color: var(--text);
    border-radius: 5px; padding: 3px 6px; font-size: 11.5px; cursor: pointer; font-family: inherit;
  }
  .dash-export-btn:hover { border-color: var(--accent); color: var(--accent); }

  .filter-bar {
    display: flex; flex-wrap: wrap; align-items: center; gap: 6px;
    padding: 8px 10px; margin-bottom: 14px;
    background: var(--surface-soft); border: 1px solid var(--border-soft); border-radius: 8px;
  }
  .filter-sel {
    padding: 4px 8px; border: 1px solid var(--border); border-radius: 6px;
    background: var(--surface); color: var(--text); font-size: 12.5px; font-family: inherit; cursor: pointer;
    max-width: 190px;
  }
  .kbd-hint { font-size: 11.5px; color: var(--text-muted); margin-left: auto; white-space: nowrap; }

  .kp-mastery-bar { margin-left: auto; display: inline-flex; align-items: center; gap: 4px; }
  .btn-kp-state {
    font-size: 11.5px; padding: 1.5px 8px; border-radius: 999px;
    border: 1px solid var(--border); background: var(--surface-soft); color: var(--text-muted);
    cursor: pointer; font-family: inherit; white-space: nowrap;
  }
  .btn-kp-state.is-mastered { background: #DCFCE7; color: #166534; border-color: #86EFAC; font-weight: 700; }
  .btn-kp-state.is-review { background: #FEF3C7; color: #92400E; border-color: #FCD34D; font-weight: 700; }
  html[data-theme="dark"] .btn-kp-state.is-mastered { background: #0F291E; color: #86EFAC; border-color: #166534; }
  html[data-theme="dark"] .btn-kp-state.is-review { background: #451A03; color: #FCD34D; border-color: #B45309; }

  .q-ctrl-group { display: inline-flex; align-items: center; flex-wrap: wrap; gap: 5px; }
  .btn-grade {
    border: 1px solid var(--border); background: var(--surface); color: var(--text);
    border-radius: 6px; padding: 4px 8px; font-size: 12px; font-weight: 600; cursor: pointer; font-family: inherit;
  }
  .btn-grade-ok.is-active { background: #16A34A; color: #FFFFFF; border-color: #16A34A; }
  .btn-grade-wrong.is-active { background: #DC2626; color: #FFFFFF; border-color: #DC2626; }
  .question-card.state-wrong { border-color: #FCA5A5; border-left-color: #DC2626; box-shadow: 0 0 0 1px #FCA5A5; }
  .question-card.state-mastered { border-color: #86EFAC; }
  .teacher-badge {
    display: inline-block; font-size: var(--fs-sm); font-weight: 700; padding: 0 6px;
    border-radius: 4px; margin-right: 5px; background: #CCFBF1; color: #0F766E;
  }
  html[data-theme="dark"] .teacher-badge { background: #115E59; color: #5EEAD4; }
  .ex-teacher-hint { color: #0F766E; }
  html[data-theme="dark"] .ex-teacher-hint { color: #5EEAD4; }

  body.blind-quiz .answer-panel { display: none; }
  body.blind-quiz .question-card.is-open .answer-panel { display: block; }
  .nav-unit.kbd-focus { outline: 2.5px solid var(--accent); outline-offset: 2px; border-radius: 6px; }
  .is-filtered-out { display: none !important; }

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

  /* ==================== PDF-FIRST STARNOTE PRINT STYLESHEET (FORCE LIGHT) ==================== */
  @page {
    size: A4 portrait;
    margin: 15mm 14mm 16mm 14mm;
  }
  @media print {
    html, html[data-theme="dark"], html[data-theme="sepia"], body {
      --bg: #FFFFFF !important;
      --surface: #FFFFFF !important;
      --surface-soft: #F8FAFC !important;
      --surface-card: #ECFDF5 !important;
      --text: #111827 !important;
      --text-muted: #475569 !important;
      --border: #CBD5E1 !important;
      --border-soft: #E2E8F0 !important;
      --accent: #14532D !important;
      --accent-dark: #14532D !important;
      --accent-soft: #DCFCE7 !important;
      --accent-border: #A7F3D0 !important;
      --core-bg: #FEF3C7 !important;
      --core-fg: #92400E !important;
      --core-bd: #FCD34D !important;
      --warn-bg: #FFFBEB !important;
      --warn-bd: #D97706 !important;
      --warn-fg: #B45309 !important;
      --danger-bg: #FEF2F2 !important;
      --danger-bd: #DC2626 !important;
      --danger-fg: #B91C1C !important;
      --ex-bg: #EFF6FF !important;
      --ex-bd: #1D4ED8 !important;
      --ex-fg: #1E40AF !important;
      --hl-red-fg: #B91C1C !important;
      --hl-red-bg: #FEF2F2 !important;
      --hl-ul-col: #D97706 !important;
      --measure: 100% !important;
      background: #FFFFFF !important;
      color: #111827 !important;
      font-size: 9.2pt;
      line-height: 1.48;
    }
    html[data-theme="dark"] img { filter: none !important; }
    p, li { orphans: 3; widows: 3; }
    .topbar, .progress-line, .sidebar, .sidebar-backdrop, .lightbox,
    .back-top, .resume-toast, .core-banner, .quiz-banner, .toggle-answer-btn,
    .filter-bar, .dash-card, .kp-mastery-bar, .q-ctrl-group, .btn-grade, .no-print {
      display: none !important;
    }
    body.blind-quiz .answer-panel { display: block !important; }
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
    .kp-wrap { margin-bottom: 11px !important; padding-bottom: 8px !important; break-inside: auto; page-break-inside: auto; }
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
    .callout-box.callout-teacher { background: #F0FDFA !important; border-left: 3pt solid #0F766E !important; }
    .callout-box.callout-teacher .callout-head { color: #0F766E !important; }
    .teacher-badge { background: #CCFBF1 !important; color: #0F766E !important; font-size: 8.2pt !important; padding: 0.5px 5px !important; }
    .svg-fig-card { background: #FFFFFF !important; border: 0.8pt solid #A7F3D0 !important; padding: 5px !important; break-inside: avoid; page-break-inside: avoid; }
    .svg-fig-card svg { max-height: 112mm !important; width: auto !important; max-width: 100% !important; }
    .math-display-wrap { background: #F8FAFC !important; padding: 5px 8px !important; margin: 4px 0 6px !important; break-inside: avoid; page-break-inside: avoid; }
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
    .rel-ex-bar, .rel-ex-chip, .rel-kp-chip, .q-type, .syl-pg-link, .ex-ref-box, .ex-ref-src,
    .teacher-badge, .callout-teacher, .svg-fig-card, .math-display-wrap {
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
    <div class="dash-card no-print" id="dashCard">
      <div class="dash-stats"><span id="dashStatText">掌握进度 0/0 (0%)</span><span class="dash-wrong" id="dashWrongCount">错题 0</span></div>
      <div class="prog-track"><div class="prog-fill" id="dashProgFill"></div></div>
      <button type="button" class="dash-export-btn" id="btnExportProgress">💾 导出学习进度 (JSON)</button>
    </div>
    <nav class="sidebar-nav" id="sidebarNav">
      <!--__TOC_NAV__-->
    </nav>
  </aside>

  <main class="main-wrap">
    <div class="content-container" id="contentRoot">
      <div class="filter-bar no-print" id="filterBar">
        <select id="selChapter" class="filter-sel" aria-label="按章节筛选"><!--__CHAPTER_OPTS__--></select>
        <select id="selLevel" class="filter-sel" aria-label="按考纲等级筛选">
          <option value="all">全部考点</option>
          <option value="core">★ 仅核心重点</option>
          <option value="exam">考纲考点(含核心)</option>
        </select>
        <select id="selOrigin" class="filter-sel" aria-label="按题目来源筛选">
          <option value="all">全部题源</option>
          <option value="original">仅【原题】</option>
          <option value="mock">仅【模拟题】</option>
        </select>
        <select id="selStatus" class="filter-sel" aria-label="按掌握状态筛选">
          <option value="all">全部状态</option>
          <option value="unmastered">仅未掌握</option>
          <option value="wrong">仅错题本</option>
        </select>
        <button class="btn" id="btnResetFilters" type="button">重置筛选</button>
        <span class="kbd-hint hide-xs">j/k 跳转 · Space 答案 · m 会了 · w 错题 · / 搜索</span>
      </div>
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

  let state = {
    theme: "light", fs: 15.5, coreOnly: false, quizOnly: false, blindQuiz: false,
    sidebarCollapsed: false, scrollY: 0, lastLabel: "", kp: {}, ex: {}
  };
  try {
    const saved = JSON.parse(localStorage.getItem(STORE_KEY) || "null");
    if (saved) state = Object.assign(state, saved);
    if (!state.kp || typeof state.kp !== "object") state.kp = {};
    if (!state.ex || typeof state.ex !== "object") state.ex = {};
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

  function applyBlindQuiz(on) {
    state.blindQuiz = !!on;
    document.body.classList.toggle("blind-quiz", state.blindQuiz);
    const bb = document.getElementById("blindQuizBtn");
    if (bb) {
      bb.classList.toggle("active", state.blindQuiz);
      bb.textContent = state.blindQuiz ? "🎯 盲刷中" : "🎯 盲刷";
    }
  }

  function refreshMasteryUI() {
    const kpBtns = document.querySelectorAll("[data-kp-mastery]");
    let kpDone = 0;
    kpBtns.forEach((btn) => {
      const id = btn.getAttribute("data-kp-mastery");
      const st = state.kp[id] || "unseen";
      btn.classList.toggle("is-mastered", st === "mastered");
      btn.classList.toggle("is-review", st === "review");
      btn.textContent = st === "mastered" ? "✓ 已掌握" : (st === "review" ? "⚑ 待复习" : "○ 标记掌握");
      if (st === "mastered") kpDone++;
    });

    const exCards = document.querySelectorAll(".question-card[data-ex-id]");
    let exDone = 0, exWrong = 0;
    exCards.forEach((card) => {
      const id = card.getAttribute("data-ex-id");
      const st = state.ex[id] || "unseen";
      card.classList.toggle("state-mastered", st === "mastered");
      card.classList.toggle("state-wrong", st === "wrong");
      card.querySelectorAll("[data-grade-ex]").forEach((b) => {
        b.classList.toggle("is-active", b.getAttribute("data-state") === st);
      });
      if (st === "mastered") exDone++;
      if (st === "wrong") exWrong++;
    });

    const total = kpBtns.length + exCards.length;
    const done = kpDone + exDone;
    const pct = total ? Math.round((done / total) * 100) : 0;
    const statEl = document.getElementById("dashStatText");
    const wrongEl = document.getElementById("dashWrongCount");
    const barEl = document.getElementById("dashProgFill");
    if (statEl) statEl.textContent = `掌握进度 ${done}/${total} (${pct}%)`;
    if (wrongEl) wrongEl.textContent = `错题 ${exWrong}`;
    if (barEl) barEl.style.width = pct + "%";
  }

  function applyFilters() {
    const chVal = (document.getElementById("selChapter") || {}).value || "all";
    const lvlVal = (document.getElementById("selLevel") || {}).value || "all";
    const origVal = (document.getElementById("selOrigin") || {}).value || "all";
    const statusVal = (document.getElementById("selStatus") || {}).value || "all";

    document.querySelectorAll(".chapter-block[data-ch]").forEach((chEl) => {
      const chMatch = (chVal === "all") || (chEl.getAttribute("data-ch") === chVal);
      chEl.classList.toggle("is-filtered-out", !chMatch);
    });

    document.querySelectorAll(".question-card[data-ex-id]").forEach((card) => {
      const exId = card.getAttribute("data-ex-id");
      const orig = card.getAttribute("data-origin") || "";
      const st = state.ex[exId] || "unseen";
      let show = true;
      if (origVal !== "all" && orig !== origVal) show = false;
      if (statusVal === "wrong" && st !== "wrong") show = false;
      if (statusVal === "unmastered" && st === "mastered") show = false;
      card.classList.toggle("is-filtered-out", !show);
    });

    document.querySelectorAll(".kp-wrap[data-kp-id]").forEach((kpEl) => {
      const kpId = kpEl.getAttribute("data-kp-id");
      const kpLvl = kpEl.getAttribute("data-exam-level") || "";
      let show = true;
      if (lvlVal === "core" && kpLvl !== "core") show = false;
      if (lvlVal === "exam" && kpLvl !== "core" && kpLvl !== "exam") show = false;
      if (statusVal === "unmastered" && state.kp[kpId] === "mastered") show = false;
      if (statusVal === "wrong") {
        const hasWrongChild = Array.from(kpEl.querySelectorAll(".question-card[data-ex-id]")).some(
          (c) => state.ex[c.getAttribute("data-ex-id")] === "wrong"
        );
        if (!hasWrongChild) show = false;
      }
      if (origVal !== "all") {
        const hasMatchEx = Array.from(kpEl.querySelectorAll(".question-card[data-origin]")).some(
          (c) => c.getAttribute("data-origin") === origVal
        );
        if (!hasMatchEx) show = false;
      }
      kpEl.classList.toggle("is-filtered-out", !show);
    });
  }

  function resetAllFilters() {
    ["selChapter", "selLevel", "selOrigin", "selStatus"].forEach((id) => {
      const el = document.getElementById(id);
      if (el) el.value = "all";
    });
    applyFilters();
  }

  applyTheme(state.theme);
  applyFontSize(state.fs);
  applyCoreOnly(state.coreOnly);
  applyQuizOnly(state.quizOnly);
  applyBlindQuiz(state.blindQuiz);
  refreshMasteryUI();
  applyFilters();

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
  const blindQuizBtn = document.getElementById("blindQuizBtn");
  if (quizOnlyBtn) quizOnlyBtn.addEventListener("click", () => { applyQuizOnly(!state.quizOnly); saveState(); });
  if (exitQuizBtn) exitQuizBtn.addEventListener("click", () => { applyQuizOnly(false); saveState(); });
  if (blindQuizBtn) blindQuizBtn.addEventListener("click", () => { applyBlindQuiz(!state.blindQuiz); saveState(); });

  ["selChapter", "selLevel", "selOrigin", "selStatus"].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.addEventListener("change", applyFilters);
  });
  const btnResetFilters = document.getElementById("btnResetFilters");
  if (btnResetFilters) btnResetFilters.addEventListener("click", resetAllFilters);

  const btnExportProgress = document.getElementById("btnExportProgress");
  if (btnExportProgress) {
    btnExportProgress.addEventListener("click", () => {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = "course_ppt_v5_progress.json";
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 1500);
    });
  }

  document.getElementById("contentRoot").addEventListener("click", (e) => {
    const kpBtn = e.target.closest("[data-kp-mastery]");
    if (kpBtn) {
      const id = kpBtn.getAttribute("data-kp-mastery");
      const cur = state.kp[id] || "unseen";
      state.kp[id] = cur === "unseen" ? "mastered" : (cur === "mastered" ? "review" : "unseen");
      saveState(); refreshMasteryUI(); applyFilters();
      return;
    }
    const grBtn = e.target.closest("[data-grade-ex]");
    if (grBtn) {
      const id = grBtn.getAttribute("data-grade-ex");
      const nextSt = grBtn.getAttribute("data-state");
      state.ex[id] = (state.ex[id] === nextSt) ? "unseen" : nextSt;
      saveState(); refreshMasteryUI(); applyFilters();
      return;
    }
  });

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
      resetAllFilters();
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

  let focusIdx = -1;
  document.addEventListener("keydown", (e) => {
    if (lb.classList.contains("open")) {
      if (e.key === "Escape") lb.classList.remove("open");
      else if (e.key === "ArrowLeft") showLightbox(curImgIdx - 1);
      else if (e.key === "ArrowRight") showLightbox(curImgIdx + 1);
      return;
    }
    const tag = ((e.target && e.target.tagName) || "").toLowerCase();
    const typing = tag === "input" || tag === "textarea" || tag === "select";
    if ((e.key === "/" && !typing) || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k")) {
      e.preventDefault();
      searchInput.focus();
      searchInput.select();
      return;
    }
    if (e.key === "Escape") {
      searchResults.classList.remove("open");
      if (typing && e.target.blur) e.target.blur();
      return;
    }
    if (typing) return;
    const units = Array.from(document.querySelectorAll(".nav-unit")).filter(
      (u) => !u.classList.contains("is-filtered-out") && u.offsetParent !== null
    );
    if (!units.length) return;
    if (e.key === "j" || e.key === "k") {
      e.preventDefault();
      units.forEach((u) => u.classList.remove("kbd-focus"));
      focusIdx = e.key === "j" ? Math.min(units.length - 1, focusIdx + 1) : Math.max(0, focusIdx - 1);
      const cur = units[focusIdx];
      cur.classList.add("kbd-focus");
      cur.scrollIntoView({ behavior: "smooth", block: "center" });
    } else if (e.key === " " && focusIdx >= 0 && focusIdx < units.length) {
      const cur = units[focusIdx];
      if (cur.classList.contains("question-card")) {
        e.preventDefault();
        const open = cur.classList.toggle("is-open");
        const btn = cur.querySelector(".toggle-answer-btn");
        if (btn) btn.textContent = open ? "收起答案与解析" : "查看参考答案与解析";
      }
    } else if (e.key === "m" && focusIdx >= 0 && focusIdx < units.length) {
      const cur = units[focusIdx];
      if (cur.classList.contains("question-card")) {
        const id = cur.getAttribute("data-ex-id");
        if (id) {
          state.ex[id] = state.ex[id] === "mastered" ? "unseen" : "mastered";
          saveState(); refreshMasteryUI(); applyFilters();
        }
      } else if (cur.classList.contains("kp-wrap")) {
        const id = cur.getAttribute("data-kp-id");
        if (id) {
          state.kp[id] = state.kp[id] === "mastered" ? "unseen" : "mastered";
          saveState(); refreshMasteryUI(); applyFilters();
        }
      }
    } else if (e.key === "w" && focusIdx >= 0 && focusIdx < units.length) {
      const cur = units[focusIdx];
      if (cur.classList.contains("question-card")) {
        const id = cur.getAttribute("data-ex-id");
        if (id) {
          state.ex[id] = state.ex[id] === "wrong" ? "unseen" : "wrong";
          saveState(); refreshMasteryUI(); applyFilters();
        }
      }
    }
  });
})();
</script>
</body>
</html>
"""
