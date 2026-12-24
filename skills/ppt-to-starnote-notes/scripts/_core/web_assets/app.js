(function () {
  if (document.body.classList.contains("pdf-export")) return;
  const $ = (id) => document.getElementById(id), on = (id, ev, fn) => { const el = $(id); if (el) el.addEventListener(ev, fn); };
  const STORE_KEY = __STORE_KEY_JS__, CHK_KEY = __CHK_KEY_JS__, FOCUS_TERMS = __FOCUS_TERMS_JS__;
  let state = { theme: "light", codeTheme: "stone", fs: 15.5, coreOnly: false, quizOnly: false, clozeMode: false, clozeTier: "key", blindQuiz: false, blindDeck: true, blindShuffle: false, sidebarCollapsed: false, scrollY: 0, kp: {}, ex: {} };
  try { Object.assign(state, JSON.parse(localStorage.getItem(STORE_KEY) || "{}") || {}); } catch (_) {}
  const saveState = () => { try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (_) {} };
  let toastTimer = null;
  function showToast(msg, isErr) {
    const t = $("appToast"); if (!t) return;
    t.textContent = msg; t.classList.toggle("is-error", !!isErr); t.classList.add("open");
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove("open"), 2200);
  }
  const allKps = Array.from(document.querySelectorAll(".kp-wrap[data-kp-id]"));
  const allExs = Array.from(document.querySelectorAll(".question-card[data-ex-id]"));
  const sIn = $("searchInput"), sRes = $("searchResults"), sClr = $("searchClear"), exHome = new Map();
  allExs.forEach((el) => {
    exHome.set(el.dataset.exId, document.createComment("ex:" + el.dataset.exId));
    const rawT = (el.querySelector(".q-type")?.textContent || "").trim(), mSub = rawT.match(/【([^】]+)】/);
    el.dataset.subOrigin = mSub ? mSub[1] : (el.dataset.origin === "original" ? "原题" : "模拟题");
    el.dataset.qtype = rawT.replace(/【[^】]+】/g, "").trim() || "综合题";
  });
  const clozeSel = (tier) => tier === "core" ? ".hl-red[data-focus-tier='core'], .hl-underline[data-focus-tier='core']"
    : ".hl-red:not([data-focus-tier='aux']), .hl-underline:not([data-focus-tier='aux'])";
  function syncCloze() {
    const tier = state.clozeTier === "core" ? "core" : "key";
    state.clozeTier = tier; document.body.setAttribute("data-cloze-tier", tier);
    document.querySelectorAll("[data-cloze-tier]").forEach((b) => b.classList.toggle("active", b.dataset.clozeTier === tier));
    const els = Array.from(document.querySelectorAll(clozeSel(tier)));
    const rev = els.filter((el) => el.dataset.revealed === "1").length;
    if ($("clozeCountText")) $("clozeCountText").textContent = `已揭晓 ${rev} / ${els.length}`;
  }
  function copyText(txt, btn) {
    const done = () => { const prev = btn.textContent; btn.textContent = "已复制"; btn.classList.add("copied"); showToast("已复制代码到剪贴板"); setTimeout(() => { btn.textContent = prev === "已复制" ? "复制" : prev; btn.classList.remove("copied"); }, 1400); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(done).catch(() => fallbackCopy(txt, done));
    else fallbackCopy(txt, done);
  }
  function fallbackCopy(txt, done) { const ta = document.createElement("textarea"); ta.value = txt; ta.style.cssText = "position:fixed;opacity:0;pointer-events:none;"; document.body.appendChild(ta); ta.select(); try { document.execCommand("copy"); done(); } catch (_) {} ta.remove(); }
  function createMultiSelect(cfg) {
    const wrap = $(cfg.wrap), btn = $(cfg.btn), list = $(cfg.list); let selected = new Set(cfg.options.map((o) => o.value));
    const syncLabel = () => {
      if (!btn) return;
      btn.textContent = (selected.size === cfg.options.length || !selected.size) ? cfg.allLabel + " ▾" : selected.size === 1 ? (cfg.options.find((o) => selected.has(o.value))?.label || "已选 1 项") + " ▾" : `已选 ${selected.size} 项 ▾`;
    };
    const render = () => {
      if (!list) return; list.innerHTML = "";
      cfg.options.forEach((opt) => {
        const lbl = document.createElement("label"); lbl.className = "ch-multi-item";
        const cb = document.createElement("input"); cb.type = "checkbox"; cb.checked = selected.has(opt.value);
        cb.addEventListener("change", () => { cb.checked ? selected.add(opt.value) : selected.delete(opt.value); syncLabel(); cfg.onChange(); });
        lbl.append(cb, document.createTextNode(opt.label)); list.appendChild(lbl);
      }); syncLabel();
    };
    on(cfg.btn, "click", (e) => {
      e.stopPropagation(); const open = !wrap.classList.contains("open");
      document.querySelectorAll(".ch-multi-wrap.open, .radar-wrap.open").forEach((w) => w.classList.remove("open"));
      wrap.classList.toggle("open", open); btn.setAttribute("aria-expanded", String(open));
    });
    const act = (fn) => { fn(); render(); cfg.onChange(); };
    on(cfg.allBtn, "click", () => act(() => { selected = new Set(cfg.options.map((o) => o.value)); }));
    on(cfg.clearBtn, "click", () => act(() => selected.clear()));
    on(cfg.invertBtn, "click", () => act(() => { selected = new Set(cfg.options.filter((o) => !selected.has(o.value)).map((o) => o.value)); }));
    render(); return { has: (v) => !selected.size || selected.has(v), reset: () => { selected = new Set(cfg.options.map((o) => o.value)); render(); } };
  }
  const chOpts = Array.from(($("selChapter") || { options: [] }).options).filter((o) => o.value !== "all").map((o) => ({ value: o.value, label: o.textContent }));
  const chFilter = createMultiSelect({ wrap: "chapterMultiWrap", btn: "chapterMultiBtn", list: "chapterMultiList", allBtn: "chSelAllBtn", clearBtn: "chSelClearBtn", invertBtn: "chSelInvertBtn", allLabel: "全部章节", options: chOpts, onChange: applyAll });
  const subFilter = createMultiSelect({ wrap: "blindSubOriginWrap", btn: "blindSubOriginBtn", list: "blindSubOriginList", allBtn: "subOrigSelAllBtn", clearBtn: "subOrigSelClearBtn", invertBtn: "subOrigSelInvertBtn", allLabel: "全部子来源", options: Array.from(new Set(allExs.map((e) => e.dataset.subOrigin))).map((v) => ({ value: v, label: v })), onChange: () => renderBlind(true) });
  const qtFilter = createMultiSelect({ wrap: "blindQTypeWrap", btn: "blindQTypeBtn", list: "blindQTypeList", allBtn: "qTypeSelAllBtn", clearBtn: "qTypeSelClearBtn", invertBtn: "qTypeSelInvertBtn", allLabel: "全部题型", options: Array.from(new Set(allExs.map((e) => e.dataset.qtype))).map((v) => ({ value: v, label: v })), onChange: () => renderBlind(true) });
  // Core Focus Radar Popover
  const radarCursors = new Map();
  (function initRadar() {
    const list = $("focusRadarList"), meta = $("focusRadarMeta"), items = Array.isArray(FOCUS_TERMS) ? FOCUS_TERMS : [];
    if (!list) return; if (meta) meta.textContent = `${items.length} 项`;
    if (!items.length) { const emp = document.createElement("div"); emp.className = "sr-empty"; emp.textContent = "暂未检测到高频核心词"; list.appendChild(emp); return; }
    items.forEach((it, idx) => {
      const b = document.createElement("button"); b.type = "button"; b.className = "radar-item";
      const tLbl = it.tier === "core" ? "核心" : it.tier === "key" ? "重点" : "提示";
      const top = document.createElement("div"); top.className = "radar-top";
      const rk = document.createElement("span"); rk.className = "sr-crumb"; rk.textContent = String(idx + 1);
      const tm = document.createElement("span"); tm.className = "radar-term"; tm.textContent = it.term || "";
      const tr = document.createElement("span"); tr.className = "radar-tier is-" + (it.tier || "key"); tr.textContent = tLbl;
      const sc = document.createElement("span"); sc.className = "radar-score"; sc.textContent = `${it.score ?? 0}分 · ×${it.count ?? 1}`;
      top.append(rk, tm, tr, sc); b.appendChild(top);
      if (Array.isArray(it.reasons) && it.reasons.length) { const rs = document.createElement("div"); rs.className = "radar-reason"; rs.textContent = it.reasons.join(" · "); b.appendChild(rs); }
      b.addEventListener("click", () => {
        $("focusRadarWrap")?.classList.remove("open"); $("focusRadarBtn")?.setAttribute("aria-expanded", "false");
        if (state.blindQuiz) { state.blindQuiz = false; restoreHome(); applyAll(); }
        const q = String(it.term || "").trim().toLowerCase();
        const spans = Array.from(document.querySelectorAll(".hl-red, .hl-underline")).filter((el) => el.offsetParent !== null && (el.textContent || "").trim().toLowerCase().includes(q));
        let target = null, pos = 0, total = spans.length;
        if (spans.length) { pos = (radarCursors.get(q) || 0) % spans.length; radarCursors.set(q, pos + 1); target = spans[pos]; if (state.clozeMode) { target.dataset.revealed = "1"; syncCloze(); } }
        else if (Array.isArray(it.kp_ids) && it.kp_ids.length) target = allKps.find((k) => (k.dataset.title || "").includes(it.kp_ids[0])) || null;
        if (!target) { showToast(`未在当前筛选视图中找到「${it.term}」`, true); return; }
        target.scrollIntoView({ behavior: "smooth", block: "center" });
        target.classList.remove("is-radar-pulse"); void target.offsetWidth; target.classList.add("is-radar-pulse");
        setTimeout(() => target.classList.remove("is-radar-pulse"), 1800);
        showToast(total ? `定位「${it.term}」（第 ${pos + 1}/${total} 处）` : `定位「${it.term}」关联考点`);
      });
      list.appendChild(b);
    });
  })();
  on("focusRadarBtn", "click", (e) => {
    e.stopPropagation(); const w = $("focusRadarWrap"), open = !w.classList.contains("open");
    document.querySelectorAll(".ch-multi-wrap.open, .radar-wrap.open").forEach((x) => x.classList.remove("open"));
    w.classList.toggle("open", open); $("focusRadarBtn").setAttribute("aria-expanded", String(open));
  });
  function applyTheme() {
    document.documentElement.setAttribute("data-theme", state.theme);
    document.documentElement.setAttribute("data-code-theme", state.codeTheme === "ink" ? "ink" : "stone");
    document.documentElement.style.setProperty("--fs", Math.max(13, Math.min(20, state.fs)) + "px");
    document.querySelectorAll("[data-theme-opt]").forEach((b) => b.classList.toggle("active", b.dataset.themeOpt === state.theme));
    const isInk = state.theme === "dark" || state.codeTheme === "ink";
    document.querySelectorAll(".code-theme-btn").forEach((b) => { b.textContent = isInk ? "浅石" : "午夜"; b.classList.toggle("active", state.codeTheme === "ink" && state.theme !== "dark"); });
  }
  document.querySelectorAll("[data-theme-opt]").forEach((b) => b.addEventListener("click", () => { state.theme = b.dataset.themeOpt; applyTheme(); saveState(); }));
  on("fontDecBtn", "click", () => { state.fs = Math.max(13, state.fs - 1); applyTheme(); saveState(); });
  on("fontIncBtn", "click", () => { state.fs = Math.min(20, state.fs + 1); applyTheme(); saveState(); });
  function updateDashboard() {
    const total = allKps.length + allExs.length;
    const mastered = allKps.filter((k) => state.kp[k.dataset.kpId] === "mastered").length + allExs.filter((e) => state.ex[e.dataset.exId] === "mastered").length;
    const wrong = allExs.filter((e) => state.ex[e.dataset.exId] === "wrong").length, pct = total ? Math.round((mastered / total) * 100) : 0;
    if ($("dashStatText")) $("dashStatText").textContent = `掌握进度 ${mastered}/${total} (${pct}%)`;
    if ($("dashWrongCount")) $("dashWrongCount").textContent = `错题 ${wrong}`;
    if ($("dashProgFill")) $("dashProgFill").style.width = pct + "%";
    allKps.forEach((el) => { const m = state.kp[el.dataset.kpId] === "mastered"; el.classList.toggle("is-mastered", m); const b = el.querySelector("[data-kp-mastery]"); if (b) { b.classList.toggle("mastered", m); b.textContent = m ? "✓ 已掌握" : "○ 标记掌握"; } });
    allExs.forEach((el) => {
      const st = state.ex[el.dataset.exId] || ""; el.classList.toggle("is-mastered", st === "mastered"); el.classList.toggle("is-wrong", st === "wrong");
      el.querySelectorAll("[data-grade-ex]").forEach((b) => { b.classList.toggle("active-ok", st === "mastered" && b.dataset.state === "mastered"); b.classList.toggle("active-wrong", st === "wrong" && b.dataset.state === "wrong"); });
    });
  }
  document.addEventListener("click", (e) => {
    document.querySelectorAll(".ch-multi-wrap.open, .radar-wrap.open").forEach((w) => { if (!w.contains(e.target)) w.classList.remove("open"); });
    if (sRes && !e.target.closest?.(".search-wrap")) sRes.classList.remove("open");
    if (!(e.target instanceof HTMLElement)) return;
    if (state.clozeMode) {
      const hl = e.target.closest(clozeSel(state.clozeTier));
      if (hl) { const rev = hl.dataset.revealed === "1"; if (!rev && hl.closest("a")) e.preventDefault(); hl.dataset.revealed = rev ? "0" : "1"; syncCloze(); return; }
    }
    const copyBtn = e.target.closest(".code-copy-btn");
    if (copyBtn) { const code = copyBtn.closest(".code-card")?.querySelector("pre code"); if (code) copyText(code.textContent || "", copyBtn); return; }
    const wrapBtn = e.target.closest(".code-wrap-btn");
    if (wrapBtn) { const card = wrapBtn.closest(".code-card"); if (card) { const onW = card.classList.toggle("is-wrapped"); wrapBtn.classList.toggle("active", onW); wrapBtn.setAttribute("aria-pressed", String(onW)); } return; }
    const ctBtn = e.target.closest(".code-theme-btn");
    if (ctBtn) { if (state.theme === "dark") { showToast("当前暗色主题固定使用午夜代码卡"); return; } state.codeTheme = state.codeTheme === "ink" ? "stone" : "ink"; applyTheme(); saveState(); showToast(state.codeTheme === "ink" ? "代码卡已切换为午夜深色" : "代码卡已切换为浅石亮色"); return; }
    const optLi = e.target.closest(".q-options li");
    if (optLi && !e.target.closest("a, button")) { optLi.classList.toggle("is-picked"); return; }
    const ansBtn = e.target.closest(".toggle-answer-btn");
    if (ansBtn) { const card = ansBtn.closest(".question-card"); if (card) ansBtn.textContent = card.classList.toggle("show-answer") ? "收起参考答案" : "查看参考答案与解析"; return; }
    const kpBtn = e.target.closest("[data-kp-mastery]");
    if (kpBtn) { const id = kpBtn.dataset.kpMastery; state.kp[id] = state.kp[id] === "mastered" ? "" : "mastered"; saveState(); updateDashboard(); return; }
    const grBtn = e.target.closest("[data-grade-ex]");
    if (grBtn) { const id = grBtn.dataset.gradeEx, val = grBtn.dataset.state; state.ex[id] = state.ex[id] === val ? "" : val; saveState(); updateDashboard(); if (state.blindQuiz) updateBlindGrid(); }
  });
  on("btnExportProgress", "click", () => {
    const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([JSON.stringify(state, null, 2)], { type: "application/json" }));
    a.download = "starnote_progress.json"; a.click(); URL.revokeObjectURL(a.href); showToast("已导出学习进度 JSON");
  });
  on("btnImportProgress", "click", () => $("importProgressInput")?.click());
  on("importProgressInput", "change", (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const d = JSON.parse(String(reader.result || "")); if (!d || typeof d !== "object" || Array.isArray(d)) throw new Error("root");
        const cleanMap = (obj) => { const out = {}; if (obj && typeof obj === "object" && !Array.isArray(obj)) for (const [k, v] of Object.entries(obj)) if (v === "" || v === "mastered" || v === "wrong") out[k] = v; return out; };
        if (["light", "sepia", "dark"].includes(d.theme)) state.theme = d.theme;
        if (["stone", "ink"].includes(d.codeTheme)) state.codeTheme = d.codeTheme;
        if (d.clozeTier === "core" || d.clozeTier === "key" || d.clozeTier === "all") state.clozeTier = d.clozeTier === "core" ? "core" : "key";
        if (typeof d.fs === "number" && Number.isFinite(d.fs)) state.fs = Math.max(13, Math.min(20, d.fs));
        ["coreOnly", "quizOnly", "clozeMode", "sidebarCollapsed"].forEach((k) => { if (typeof d[k] === "boolean") state[k] = d[k]; });
        if (d.kp !== undefined) state.kp = cleanMap(d.kp); if (d.ex !== undefined) state.ex = cleanMap(d.ex);
        document.body.classList.toggle("sidebar-collapsed", state.sidebarCollapsed); applyTheme(); updateDashboard(); applyAll();
        showToast(`已导入进度：掌握 ${Object.values(state.kp).filter((v) => v === "mastered").length + Object.values(state.ex).filter((v) => v === "mastered").length} 项，错题 ${Object.values(state.ex).filter((v) => v === "wrong").length} 题`);
      } catch (_) { showToast("导入失败：请选择有效的进度 JSON 文件", true); }
      e.target.value = "";
    }; reader.readAsText(file, "utf-8");
  });
  function applyAll() {
    document.body.classList.toggle("core-only", state.coreOnly); document.body.classList.toggle("quiz-only", state.quizOnly);
    document.body.classList.toggle("cloze-mode", state.clozeMode); document.body.classList.toggle("blind-quiz", state.blindQuiz);
    if (!state.clozeMode) document.querySelectorAll("[data-revealed]").forEach((el) => el.removeAttribute("data-revealed"));
    $("coreToggleBtn")?.classList.toggle("active", state.coreOnly); $("quizOnlyBtn")?.classList.toggle("active", state.quizOnly);
    $("clozeToggleBtn")?.classList.toggle("active", state.clozeMode); $("blindQuizBtn")?.classList.toggle("active", state.blindQuiz);
    const lvl = $("selLevel")?.value || "all", org = $("selOrigin")?.value || "all", stf = $("selStatus")?.value || "all";
    document.querySelectorAll(".chapter-block[data-ch]").forEach((chEl) => chEl.classList.toggle("is-filtered-out", !chFilter.has(chEl.dataset.ch)));
    allKps.forEach((kp) => {
      const lv = kp.dataset.examLevel || "", kst = state.kp[kp.dataset.kpId] || "";
      kp.classList.toggle("is-filtered-out", !(chFilter.has(kp.dataset.ch) && (lvl === "all" || (lvl === "core" ? lv === "core" : (lv === "core" || lv === "exam"))) && (stf !== "unmastered" || kst !== "mastered")));
    });
    allExs.forEach((ex) => {
      const est = state.ex[ex.dataset.exId] || "";
      ex.classList.toggle("is-filtered-out", !(chFilter.has(ex.dataset.ch) && (org === "all" || ex.dataset.origin === org) && (stf === "all" || (stf === "wrong" ? est === "wrong" : est !== "mastered"))));
    });
    syncCloze(); if (state.blindQuiz) renderBlind(false); saveState();
  }
  let blindQueue = [], blindIdx = 0, blindOrigin = "all";
  const restoreHome = () => allExs.forEach((el) => { const ph = exHome.get(el.dataset.exId); if (ph?.parentNode && el.parentNode !== ph.parentNode) ph.parentNode.replaceChild(el, ph); });
  function buildBlindQueue(reshuffle) {
    const stf = $("selStatus")?.value || "all";
    let list = allExs.filter((ex) => chFilter.has(ex.dataset.ch) && (blindOrigin === "all" || ex.dataset.origin === blindOrigin) && subFilter.has(ex.dataset.subOrigin) && qtFilter.has(ex.dataset.qtype) && (stf !== "wrong" || state.ex[ex.dataset.exId] === "wrong") && (stf !== "unmastered" || state.ex[ex.dataset.exId] !== "mastered"));
    if (state.blindShuffle) { list = list.slice(); for (let i = list.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [list[i], list[j]] = [list[j], list[i]]; } }
    blindQueue = list; if (reshuffle || blindIdx >= blindQueue.length) blindIdx = 0;
  }
  function updateBlindGrid() {
    const cells = $("blindGridCells"); if (!cells) return; cells.innerHTML = "";
    blindQueue.forEach((ex, i) => {
      const b = document.createElement("button"), st = state.ex[ex.dataset.exId] || ""; b.type = "button"; b.textContent = String(i + 1);
      b.className = "blind-grid-cell" + (i === blindIdx ? " is-current" : st === "mastered" ? " is-mastered" : st === "wrong" ? " is-wrong" : "");
      b.addEventListener("click", () => { blindIdx = i; renderBlind(false); }); cells.appendChild(b);
    });
  }
  function renderBlind(rebuild) {
    restoreHome(); if (!state.blindQuiz) return; if (rebuild || !blindQueue.length) buildBlindQueue(rebuild);
    const wrap = $("blindDeckWrap"), done = $("blindDoneCard"), empty = $("blindEmptyCard"), listSlot = $("blindListSlot"), slot = $("blindCardSlot");
    $("blindDeckBtn")?.classList.toggle("active", state.blindDeck); $("blindShuffleBtn")?.classList.toggle("active", state.blindShuffle);
    if ($("blindReshuffleBtn")) $("blindReshuffleBtn").style.display = state.blindShuffle ? "" : "none";
    const show = (w, d, e, l) => { wrap.style.display = w; done.style.display = d; empty.style.display = e; listSlot.style.display = l; };
    if (!blindQueue.length) { show("none", "none", "block", "none"); return; }
    if (!state.blindDeck) {
      show("none", "none", "none", "block"); listSlot.innerHTML = "";
      blindQueue.forEach((ex) => { ex.classList.remove("show-answer"); const ph = exHome.get(ex.dataset.exId); if (ex.parentNode && !ph.parentNode) ex.parentNode.replaceChild(ph, ex); listSlot.appendChild(ex); });
      $("blindStatusText").textContent = `盲刷列表 · 共 ${blindQueue.length} 题`; return;
    }
    if (blindIdx >= blindQueue.length) { show("none", "block", "none", "none"); $("blindDoneSummary").textContent = `共刷完 ${blindQueue.length} 题，其中标错 ${blindQueue.filter((e) => state.ex[e.dataset.exId] === "wrong").length} 题。`; return; }
    show("block", "none", "none", "none"); slot.innerHTML = "";
    const cur = blindQueue[blindIdx], ph = exHome.get(cur.dataset.exId); cur.classList.remove("show-answer");
    if (cur.parentNode && !ph.parentNode) cur.parentNode.replaceChild(ph, cur); slot.appendChild(cur);
    $("blindDeckCrumb").textContent = cur.dataset.crumb || ""; $("blindDeckCounter").textContent = `/ ${blindQueue.length}`;
    $("blindJumpInput").value = String(blindIdx + 1); $("blindDeckProgFill").style.width = `${Math.round(((blindIdx + 1) / blindQueue.length) * 100)}%`;
    $("blindStatusText").textContent = `盲刷卡片 · 第 ${blindIdx + 1} / ${blindQueue.length} 题`;
    $("blindOriginJump").onclick = (e) => { e.preventDefault(); state.blindQuiz = false; restoreHome(); applyAll(); cur.scrollIntoView({ behavior: "smooth", block: "center" }); };
    updateBlindGrid();
  }
  const exitBlind = () => { state.blindQuiz = false; restoreHome(); applyAll(); };
  const toggleCloze = () => { state.clozeMode = !state.clozeMode; applyAll(); showToast(state.clozeMode ? "已开启背诵遮罩：点击遮罩词揭晓" : "已关闭背诵遮罩"); };
  const toggleHelp = (force) => { const m = $("shortcutModal"); if (m) m.classList.toggle("open", force !== undefined ? force : !m.classList.contains("open")); };
  const gradeAndNext = (val) => { const cur = blindQueue[blindIdx]; if (!cur) return; state.ex[cur.dataset.exId] = val; saveState(); updateDashboard(); blindIdx++; renderBlind(false); };
  [
    ["coreToggleBtn", () => { state.coreOnly = !state.coreOnly; applyAll(); }], ["exitCoreBtn", () => { state.coreOnly = false; applyAll(); }],
    ["clozeToggleBtn", toggleCloze], ["exitClozeBtn", toggleCloze],
    ["clozeRevealAllBtn", () => { document.querySelectorAll(clozeSel(state.clozeTier)).forEach((el) => { el.dataset.revealed = "1"; }); syncCloze(); }],
    ["clozeResetBtn", () => { document.querySelectorAll("[data-revealed]").forEach((el) => el.removeAttribute("data-revealed")); syncCloze(); }],
    ["shortcutHelpBtn", () => toggleHelp()], ["shortcutCloseBtn", () => toggleHelp(false)],
    ["quizOnlyBtn", () => { state.quizOnly = !state.quizOnly; if (state.quizOnly) state.blindQuiz = false; restoreHome(); applyAll(); }],
    ["exitQuizBtn", () => { state.quizOnly = false; applyAll(); }],
    ["blindQuizBtn", () => { state.blindQuiz = !state.blindQuiz; if (!state.blindQuiz) restoreHome(); applyAll(); if (state.blindQuiz) renderBlind(true); }],
    ["blindDeckBtn", () => { state.blindDeck = !state.blindDeck; renderBlind(false); saveState(); }],
    ["blindShuffleBtn", () => { state.blindShuffle = !state.blindShuffle; renderBlind(true); saveState(); }], ["blindReshuffleBtn", () => renderBlind(true)],
    ["blindHideAnsBtn", () => allExs.forEach((e) => { e.classList.remove("show-answer"); const b = e.querySelector(".toggle-answer-btn"); if (b) b.textContent = "查看参考答案与解析"; })],
    ["blindPrevBtn", () => { if (blindIdx > 0) { blindIdx--; renderBlind(false); } }], ["blindNextBtn", () => { if (blindIdx < blindQueue.length) { blindIdx++; renderBlind(false); } }],
    ["blindRevealBtn", () => { if (blindQueue[blindIdx]) blindQueue[blindIdx].classList.toggle("show-answer"); }],
    ["blindMasterNextBtn", () => gradeAndNext("mastered")], ["blindWrongNextBtn", () => gradeAndNext("wrong")],
    ["blindRestartBtn", () => { blindIdx = 0; renderBlind(true); }], ["blindWrongOnlyBtn", () => { if ($("selStatus")) $("selStatus").value = "wrong"; blindIdx = 0; renderBlind(true); }],
    ["blindJumpGoBtn", () => { const n = parseInt($("blindJumpInput").value, 10); if (n >= 1 && n <= blindQueue.length) { blindIdx = n - 1; renderBlind(false); } }],
    ["blindGridBtn", () => { const open = $("blindGridPanel").classList.toggle("open"); $("blindGridBtn").setAttribute("aria-expanded", String(open)); }],
    ["blindGridCloseBtn", () => { $("blindGridPanel").classList.remove("open"); $("blindGridBtn").setAttribute("aria-expanded", "false"); }],
  ].forEach(([id, fn]) => on(id, "click", fn));
  document.querySelectorAll("[data-cloze-tier]").forEach((b) => b.addEventListener("click", () => { state.clozeTier = b.dataset.clozeTier; syncCloze(); saveState(); }));
  on("shortcutModal", "click", (e) => { if (e.target === $("shortcutModal")) toggleHelp(false); });
  ["exitBlindBtn", "blindDoneExitBtn", "blindEmptyExitBtn"].forEach((id) => on(id, "click", exitBlind));
  document.querySelectorAll("[data-blind-origin]").forEach((b) => b.addEventListener("click", () => { blindOrigin = b.dataset.blindOrigin; document.querySelectorAll("[data-blind-origin]").forEach((x) => x.classList.toggle("active", x === b)); renderBlind(true); }));
  on("toggleAllAnsBtn", "click", () => {
    const btn = $("toggleAllAnsBtn"), showAll = btn.classList.toggle("active");
    allExs.forEach((e) => { e.classList.toggle("show-answer", showAll); const b = e.querySelector(".toggle-answer-btn"); if (b) b.textContent = showAll ? "收起参考答案" : "查看参考答案与解析"; });
    btn.textContent = showAll ? "收起答案" : "展开答案";
  });
  ["selLevel", "selOrigin", "selStatus"].forEach((id) => on(id, "change", applyAll));
  const resetFilters = () => { chFilter.reset(); subFilter.reset(); qtFilter.reset(); blindOrigin = "all"; document.querySelectorAll("[data-blind-origin]").forEach((x) => x.classList.toggle("active", x.dataset.blindOrigin === "all")); ["selLevel", "selOrigin", "selStatus"].forEach((id) => { if ($(id)) $(id).value = "all"; }); applyAll(); };
  on("btnResetFilters", "click", resetFilters); on("blindEmptyResetBtn", "click", resetFilters);
  on("menuBtn", "click", () => {
    if (window.innerWidth <= 900) document.body.classList.toggle("sidebar-open-mobile");
    else { state.sidebarCollapsed = !state.sidebarCollapsed; document.body.classList.toggle("sidebar-collapsed", state.sidebarCollapsed); $("menuBtn").setAttribute("aria-expanded", String(!state.sidebarCollapsed)); saveState(); }
  });
  on("sidebarBackdrop", "click", () => document.body.classList.remove("sidebar-open-mobile"));
  document.querySelectorAll(".toc-l1").forEach((g) => g.classList.add("open"));
  document.querySelectorAll(".toc-tog").forEach((b) => b.addEventListener("click", () => b.closest(".toc-l1, .toc-l2")?.classList.toggle("open")));
  [["expandAllBtn", true], ["collapseAllBtn", false]].forEach(([id, flag]) => on(id, "click", () => document.querySelectorAll(".toc-l1, .toc-l2").forEach((g) => g.classList.toggle("open", flag))));
  const chks = Array.from(document.querySelectorAll(".ex-chk"));
  if (chks.length) {
    let savedChk = {}; try { savedChk = JSON.parse(localStorage.getItem(CHK_KEY) || "{}"); } catch (_) {}
    const syncChk = () => { if ($("chkProgress")) $("chkProgress").textContent = `已打卡 ${chks.filter((c) => c.checked).length} / ${chks.length}`; };
    chks.forEach((c) => { c.checked = !!savedChk[c.dataset.chkId]; c.addEventListener("change", () => { savedChk[c.dataset.chkId] = c.checked; try { localStorage.setItem(CHK_KEY, JSON.stringify(savedChk)); } catch (_) {} syncChk(); }); }); syncChk();
  }
  const units = Array.from(document.querySelectorAll(".search-unit"));
  function runSearch() {
    const q = (sIn?.value || "").trim().toLowerCase(); if (sClr) sClr.style.display = q ? "block" : "none";
    if (!q) { sRes?.classList.remove("open"); return; }
    const hits = units.filter((u) => (u.textContent || "").toLowerCase().includes(q)).slice(0, 24); sRes.innerHTML = "";
    if (!hits.length) { const emp = document.createElement("div"); emp.className = "sr-empty"; emp.textContent = "未找到匹配内容"; sRes.appendChild(emp); }
    else hits.forEach((u) => { const a = document.createElement("a"); a.className = "sr-item"; a.href = "#" + (u.id || ""); const t = document.createElement("div"); t.className = "sr-title"; t.textContent = u.dataset.title || "定位结果"; const c = document.createElement("div"); c.className = "sr-crumb"; c.textContent = u.dataset.crumb || ""; a.append(t, c); sRes.appendChild(a); });
    sRes.classList.add("open");
  }
  on("searchInput", "input", runSearch); on("searchClear", "click", () => { sIn.value = ""; runSearch(); sIn.focus(); }); on("searchResults", "click", () => sRes.classList.remove("open"));
  const imgs = Array.from(document.querySelectorAll(".fig-card img")); let lbIdx = 0, lbScale = 1;
  const setZoom = (v) => { lbScale = Math.max(0.5, Math.min(3, v)); $("lbImg").style.transform = `scale(${lbScale})`; };
  const openLb = (i) => { if (!imgs.length) return; lbIdx = (i + imgs.length) % imgs.length; setZoom(1); $("lbImg").src = imgs[lbIdx].src; $("lbTitle").textContent = imgs[lbIdx].dataset.cap || imgs[lbIdx].alt || "图片预览"; $("lightbox").classList.add("open"); };
  imgs.forEach((im, i) => im.addEventListener("click", () => openLb(i)));
  [["lbClose", () => $("lightbox").classList.remove("open")], ["lbPrev", () => openLb(lbIdx - 1)], ["lbNext", () => openLb(lbIdx + 1)], ["lbZoomIn", () => setZoom(lbScale + 0.25)], ["lbZoomOut", () => setZoom(lbScale - 0.25)], ["lbZoomReset", () => setZoom(1)]].forEach(([id, fn]) => on(id, "click", fn));
  window.addEventListener("scroll", () => {
    const h = document.documentElement.scrollHeight - window.innerHeight;
    if ($("progressLine")) $("progressLine").style.width = (h > 0 ? Math.min(100, (window.scrollY / h) * 100) : 0) + "%";
    $("backTopBtn")?.classList.toggle("visible", window.scrollY > 360); state.scrollY = window.scrollY;
  }, { passive: true });
  on("backTopBtn", "click", () => window.scrollTo({ top: 0, behavior: "smooth" }));
  if (state.scrollY > 400 && $("resumeToast")) {
    $("resumeToast").classList.add("open");
    on("resumeGoBtn", "click", () => { window.scrollTo({ top: state.scrollY, behavior: "smooth" }); $("resumeToast").classList.remove("open"); });
    on("resumeCloseBtn", "click", () => $("resumeToast").classList.remove("open"));
  }
  let navIdx = -1;
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { toggleHelp(false); $("lightbox")?.classList.remove("open"); sRes?.classList.remove("open"); document.querySelectorAll(".ch-multi-wrap.open, .radar-wrap.open").forEach((w) => w.classList.remove("open")); return; }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") { e.preventDefault(); sIn?.focus(); return; }
    if (e.target instanceof HTMLElement && ["INPUT", "TEXTAREA", "SELECT"].includes(e.target.tagName)) return;
    if (e.key === "/") { e.preventDefault(); sIn?.focus(); return; }
    if (e.key === "?") { e.preventDefault(); toggleHelp(); return; }
    if (e.key === "c" && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); toggleCloze(); return; }
    if (state.blindQuiz && state.blindDeck) { const map = { j: "blindNextBtn", k: "blindPrevBtn", " ": "blindRevealBtn", m: "blindMasterNextBtn", w: "blindWrongNextBtn" }; if (map[e.key]) { e.preventDefault(); $(map[e.key])?.click(); } return; }
    const vis = Array.from(document.querySelectorAll(".nav-unit")).filter((el) => el.offsetParent !== null); if (!vis.length) return;
    if (e.key === "j" || e.key === "k") { e.preventDefault(); navIdx = e.key === "j" ? Math.min(vis.length - 1, navIdx + 1) : Math.max(0, navIdx - 1); vis[navIdx].scrollIntoView({ behavior: "smooth", block: "start" }); vis[navIdx].focus({ preventScroll: true }); }
    else if (navIdx >= 0 && vis[navIdx]) {
      const cur = vis[navIdx];
      if (e.key === " " && cur.classList.contains("question-card")) { e.preventDefault(); cur.classList.toggle("show-answer"); }
      else if (e.key === "m") cur.querySelector("[data-kp-mastery], [data-state='mastered']")?.click();
      else if (e.key === "w") cur.querySelector("[data-state='wrong']")?.click();
    }
  });
  const SYN_RE = /(\/\/[^\n]*|\/\*[\s\S]*?\*\/|<!--[\s\S]*?-->|^\s*#[^\n]*|"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|@[A-Za-z_]\w*|<\/?[A-Za-z][A-Za-z0-9:-]*(?:\s+[^<>]*)?\/?>|\b(?:public|private|protected|class|interface|extends|implements|import|package|return|void|new|static|final|if|else|for|while|try|catch|throws|throw|boolean|int|long|String|var|let|const|function|def|from|async|await|SELECT|FROM|WHERE|INSERT|UPDATE|DELETE|CREATE|TABLE|VALUES|JOIN|AND|OR)\b|\b\d+(?:\.\d+)?\b)/gm;
  document.querySelectorAll(".code-block pre code").forEach((el) => {
    if (el.querySelector(".code-lab-fill, .code-lab-marker")) return;
    const raw = el.textContent || ""; if (!raw || raw.length > 24000) return;
    const frag = document.createDocumentFragment(); let last = 0;
    raw.replace(SYN_RE, (m, _g, off) => {
      if (off > last) frag.appendChild(document.createTextNode(raw.slice(last, off)));
      const sp = document.createElement("span"); sp.textContent = m;
      sp.className = m.startsWith("//") || m.startsWith("/*") || m.startsWith("<!--") || m.trimStart().startsWith("#") ? "syn-com" : m[0] === '"' || m[0] === "'" ? "syn-str" : m[0] === "@" ? "syn-ann" : m[0] === "<" ? "syn-tag" : /^\d/.test(m) ? "syn-num" : "syn-kw";
      frag.appendChild(sp); last = off + m.length; return m;
    });
    if (last < raw.length) frag.appendChild(document.createTextNode(raw.slice(last)));
    el.textContent = ""; el.appendChild(frag);
  });
  const tocLinks = new Map(Array.from(document.querySelectorAll(".toc-link[href^='#']")).map((a) => [a.getAttribute("href").slice(1), a]));
  if ("IntersectionObserver" in window && tocLinks.size) {
    const visible = new Set(); let rafId = 0;
    const syncToc = () => {
      rafId = 0; let bestId = "", bestTop = Infinity;
      visible.forEach((id) => { const r = $(id)?.getBoundingClientRect(); if (r && r.top >= -120 && r.top < bestTop) { bestTop = r.top; bestId = id; } });
      if (!bestId) bestId = visible.values().next().value || "";
      const link = bestId ? tocLinks.get(bestId) : null; if (!link) return;
      document.querySelectorAll(".toc-link.active").forEach((x) => x.classList.remove("active")); link.classList.add("active");
      let p = link.parentElement; while (p && p.id !== "sidebarNav") { if (p.classList.contains("toc-l1") || p.classList.contains("toc-l2")) p.classList.add("open"); p = p.parentElement; }
      if (!state.sidebarCollapsed && window.innerWidth > 900 && $("sidebarNav")) { const nav = $("sidebarNav"), lr = link.getBoundingClientRect(), nr = nav.getBoundingClientRect(); if (lr.top < nr.top) nav.scrollTop -= nr.top - lr.top + 8; else if (lr.bottom > nr.bottom) nav.scrollTop += lr.bottom - nr.bottom + 8; }
    };
    const io = new IntersectionObserver((entries) => { entries.forEach((en) => en.isIntersecting ? visible.add(en.target.id) : visible.delete(en.target.id)); if (!rafId && visible.size) rafId = requestAnimationFrame(syncToc); }, { rootMargin: "-12% 0px -68% 0px" });
    tocLinks.forEach((_a, id) => { const target = $(id); if (target) io.observe(target); });
  }
  if (state.sidebarCollapsed) document.body.classList.add("sidebar-collapsed");
  applyTheme(); updateDashboard(); applyAll();
})();
