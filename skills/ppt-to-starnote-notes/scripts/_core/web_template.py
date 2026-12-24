#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gemini-frontend-design HTML/CSS/JS template for course ppt v6:
- Rich multi-hue scholarly editorial palette (light / sepia / dark + forced-light A4 print)
  Primary cobalt/indigo anchor + distinct semantic hues; jade/emerald reserved ONLY for mastery
- Runnable code card A/B variants: stone (cool architectural) & ink (deep midnight-slate)
- 100% offline interactivity: 2-tier smart cloze mode, Core Focus Radar, live code theme/wrap,
  MCQ option selection, rAF scroll-spy TOC sync, shortcut modal, progress import/export + toast
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Dict, FrozenSet


def substitute_template(template: str, mapping: Dict[str, str]) -> str:
    """Single-pass regex placeholder replacement so user content is never double-substituted."""
    if not mapping:
        return template
    pat = re.compile("|".join(re.escape(k) for k in mapping.keys()))
    return pat.sub(lambda m: mapping[m.group(0)], template)


STATIC_TEMPLATE_IDS: FrozenSet[str] = frozenset([
    'appToast', 'backTopBtn', 'blindBanner', 'blindCardSlot', 'blindDeckActions',
    'blindDeckBtn', 'blindDeckCounter', 'blindDeckCrumb', 'blindDeckHead',
    'blindDeckProgFill', 'blindDeckWrap', 'blindDoneCard', 'blindDoneExitBtn',
    'blindDoneSummary', 'blindEmptyCard', 'blindEmptyExitBtn', 'blindEmptyResetBtn',
    'blindGridBtn', 'blindGridCells', 'blindGridCloseBtn', 'blindGridPanel',
    'blindHideAnsBtn', 'blindJumpGoBtn', 'blindJumpInput', 'blindListSlot',
    'blindMasterNextBtn', 'blindNextBtn', 'blindOriginJump', 'blindOriginSeg',
    'blindPrevBtn', 'blindQTypeBtn', 'blindQTypeList', 'blindQTypePop',
    'blindQTypeWrap', 'blindQuizBtn', 'blindReshuffleBtn', 'blindRestartBtn',
    'blindRevealBtn', 'blindShuffleBtn', 'blindStage', 'blindStatusText',
    'blindSubOriginBtn', 'blindSubOriginList', 'blindSubOriginPop',
    'blindSubOriginWrap', 'blindWrongNextBtn', 'blindWrongOnlyBtn',
    'btnExportProgress', 'btnImportProgress', 'btnResetFilters', 'chSelAllBtn',
    'chSelClearBtn', 'chSelInvertBtn', 'chapterMultiBtn', 'chapterMultiList',
    'chapterMultiPop', 'chapterMultiWrap', 'chkProgress', 'clozeBanner',
    'clozeCountText', 'clozeResetBtn', 'clozeRevealAllBtn', 'clozeTierSeg',
    'clozeToggleBtn', 'collapseAllBtn', 'contentRoot', 'coreToggleBtn', 'dashCard',
    'dashProgFill', 'dashStatText', 'dashWrongCount', 'exitBlindBtn',
    'exitClozeBtn', 'exitCoreBtn', 'exitQuizBtn', 'expandAllBtn', 'filterBar',
    'focusRadarBtn', 'focusRadarList', 'focusRadarMeta', 'focusRadarPop',
    'focusRadarWrap', 'fontDecBtn', 'fontIncBtn', 'importProgressInput', 'lbClose',
    'lbImg', 'lbNext', 'lbPrev', 'lbStage', 'lbTitle', 'lbZoomIn', 'lbZoomOut',
    'lbZoomReset', 'lightbox', 'menuBtn', 'progressLine', 'qTypeSelAllBtn',
    'qTypeSelClearBtn', 'qTypeSelInvertBtn', 'quizOnlyBtn', 'resumeCloseBtn',
    'resumeGoBtn', 'resumeText', 'resumeToast', 'searchClear', 'searchInput',
    'searchResults', 'selChapter', 'selLevel', 'selOrigin', 'selStatus',
    'shortcutCloseBtn', 'shortcutHelpBtn', 'shortcutModal', 'sidebar',
    'sidebarBackdrop', 'sidebarNav', 'subOrigSelAllBtn', 'subOrigSelClearBtn',
    'subOrigSelInvertBtn', 'themeSeg', 'toggleAllAnsBtn',
])


_ASSETS_DIR = Path(__file__).resolve().parent / "web_assets"


def _load_asset(name: str) -> str:
    return (_ASSETS_DIR / name).read_text(encoding="utf-8")


def _build_template_html() -> str:
    return (
        """<!DOCTYPE html>
<html lang="zh-CN" data-code-theme="stone">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><!--__PAGE_TITLE__--></title>
<style>
"""
        + _load_asset("tokens.css")
        + _load_asset("layout.css")
        + "</style>\n</head>\n"
        + _load_asset("shell.html")
        + "\n<script>\n"
        + _load_asset("app.js")
        + "</script>\n</body>\n</html>\n"
    )


TEMPLATE_HTML: str = _build_template_html()
