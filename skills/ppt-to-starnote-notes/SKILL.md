---
name: ppt-to-starnote-notes
description: >-
  Unified flagship course ppt v6.5 compiler (100% compatible with v4.5/v5/v6 CLI/JSON): converts multi-file
  course PPTX/PPT/PDF decks into Portrait A4 StarNote study PDFs (multi-hue editorial palette,
  knowledge-code interleaving, native python-pptx speaker notes, exact run styles & lossless media,
  PyMuPDF vector diagram clustering, 100% offline LaTeX-to-MathML Core, declarative multi-hue inline
  svg_spec diagrams with anti-redundancy lint, 6-signal core-focus engine, L1-open/L2-collapsed native
  /Outlines) plus an interactive offline quiz web app (--web: 3-tier smart cloze, Core Focus Radar,
  stone/ink code cards, MCQ picking, blind-quiz, localStorage mastery & wrong-question bank, filters,
  shortcuts, dark mode + forced-light print) or optional Word (--with-docx).
  Use when organizing course slides, PPTX/PPTs, or lecture PDFs into structured study notes or review docs.
---

# course ppt v6.5

统一旗舰版课程课件笔记编排器（基于 v4.5/v5/v6 底座 100% 兼容旧 CLI/JSON，升级为**多色系学术讲义配色**、**知识与代码紧邻交替编排**、**六维信号核心重点词识别引擎（`focus_engine.py`）**、三档智能背诵遮罩与核心词雷达、原生 PPTX 解析、PDF 矢量图聚类、100% 离线 LaTeX→MathML Core、声明式内联 SVG 辅助图及反冗余告警、156 页整章锁缓存分片与语义边界吸附，以及交互式离线刷题网页版）。默认产出**多色系学术讲义风格 Portrait A4 StarNote PDF**（`15mm 14mm 16mm 14mm`），按需附单文件离线交互刷题网页版（`--web`）、NotebookLM/Gemini 专用按章 Markdown 包（`--notebooklm`）、速查小册子（`--cheatsheet`）、按章拆分（`--split-chapters`）或 Word（`--with-docx`）。

## 脚本与分层参考索引

`<SKILL_DIR>` 为本 `SKILL.md` 所在目录：
- `scripts/prep_slides.py` — 课件扫描（`--index-only`）、**原生 `python-pptx` 抽取（`!NOTE:` 讲师备注、精确 run 级红字/下划线/加粗、原生 `!TABLE`、无损 `ppt/media/*` 图与复杂页 `!FALLBACK:`）**、旧版 `.ppt` / 复杂 `.pptx` 回退转换（`--auto-convert-ppt` / `--com-fallback`，可选 `--prefer-pdf`）、PyMuPDF 旋转感知裁图 + **矢量图区域聚类紧裁切（`pdf_vector_crop`）**、受控重复母版过滤、1.0–1.25× 紧凑行距下划线与高分宽屏、单 PDF 超页自动拆片与紧凑分片文本（`shards/`）、自适应 3×3 JPEG 审阅拼图及旧 JSON 脱 Base64（`--strip-legacy-dir`/`--strip-only`）
- `scripts/schema_validator.py` — JSON 结构、配图安全路径、页码溯源、习题身份标签/解析、强调密度、`teacher_notes`/`teacher_hint`、**`aux_figures[].svg_spec` 结构校验 + 反“复述正文/对比表”与节点过胖 `[WARN]` 告警**及禁用词校验（`--all` 自动连带校验 `course_config.json` 与 `syllabus_outline` 目标引用；并发单分片支持 `--no-state`）
- `scripts/doc_compiler.py` — **PDF-First 主编译器**（Edge/Chrome Headless 打印 A4 PDF + **100% 离线 MathML Core + 无限缩放内联 SVG** + PyMuPDF 写入 2/3 级 `/Outlines`（L1 展开、L2 折叠、X=0 精确定位）与两阶段大纲页码 `[[PG:...]]`，支持 `--web` / `--notebooklm`（`--notebooklm-dir`）/ `--external-assets` / `--outline-depth auto|2|3` / `--with-global-summary` / `--cheatsheet` / `--split-chapters` / `--only-chapter` / `--with-docx` / `--pdf-img-max-w` / `--pdf-img-quality` / `--verify`）
- `scripts/web_exporter.py` — 统一 HTML/CSS/JS 排版核心（单次模板替换、全局唯一 CSS-safe DOM ID、跨章考点互跳、**盲刷自测 / `localStorage` 掌握度与错题本 / 多维筛选 / 快捷键 `j`/`k`/`Space`/`m`/`w`/`/` / 暗黑切换 + 打印强制浅色**、外链 CDN 零容忍校验 `--verify`）
- `scripts/plot_style.py` — 历史 Matplotlib 自绘辅助图兼容工具与 `make_check_sheet()`（新流程优先直接用 `aux_figures[].svg_spec` 声明式内联 SVG；内部共享模块位于 `scripts/_core/`：`pptx_native.py`、`focus_engine.py`、`svg_diagrams.py`、`rich_text.py`、`web_template.py`、`web_render.py`、`pdf_outline.py`、`docx_export.py`、`imaging.py`、`ppt_convert.py`、`schema_spec.py`、`state_io.py`）
- **分层按需参考**：
  - [WORKER_PROMPT_SPEC.md](references/WORKER_PROMPT_SPEC.md) — **分片子智能体唯一必读**（写作铁律、最小 JSON 骨架、讲师备注、LaTeX 公式、`svg_spec` 反冗余规则、高亮/习题/配图规范与精简回执）
  - [DATA_SCHEMA_SPEC.md](references/DATA_SCHEMA_SPEC.md) — **按需读取**：完整字段表、`svg_spec`、`teacher_notes`、`course_config.json` 与 `appendix.syllabus_outline`
  - [QUOTA_AND_PITFALLS.md](references/QUOTA_AND_PITFALLS.md) — **按需读取**：省流隔离清单、MathML/SVG 与 PDF/Web 排障

## 环境与目录约定

1. **运行依赖**：主路径需 `pymupdf`（`fitz`）、`Pillow`、`pypdf` 与本机 Chrome/Edge；原生 `.pptx` 解析需 `python-pptx`；仅历史 Matplotlib 自绘或 `--engine qt` 回退需 `matplotlib`/`PySide6`（Qt 回退禁设 `QT_QPA_PLATFORM=offscreen`）。
2. **共享临时目录**：中间产物统一存 `<workspace>/.tmp/notes_build/`，验收通过后删除 `.tmp/notes_build/`，保留成品与 `assets/`、`figures/`。若后续计划增量修订大纲附录，可仅清理大体积缓存（`shards/`、`review_sheets/`、`raw_slides/`）并归档保留 `chapters/` 与 `course_config.json`。

## 核心铁律

1. **全量覆盖 + 考纲标注 + 细粒度拆分**：非大纲 PPT 内容绝不删减；`exam_level` 区分 `"core"`/`"exam"`/`""`，大纲点名原题设 `syllabus_named: true`；每份核心课件拆 2–5 个 KP；**原生 `.pptx` 的 `!NOTE:` 讲师备注必须提炼入 `kp.teacher_notes` 或 `ex.teacher_hint`**。
2. **精选原图就近居中 + 辅助图反冗余硬规则**：纯文字页不截图；正文 100% 全宽，原图用 `after` 居中嵌于语义块正下方；仅难懂且无原图时使用 `aux_figures[].svg_spec`（`caption` 须含 `"非原图"`），**严禁把正文段落塞进辅助图复述、严禁画 `compare_table` 代替原生 HTML `tables`（对比一律用 `tables`），仅在表达空间拓扑/分层架构/时序流向/因果流程时绘制（优先 `flow` / `architecture` / `timeline`），且节点只放简短角色/动作/协议标签**。
3. **大白话讲解 + 知识与代码紧邻衔接 + 离线 LaTeX→MathML + 三层克制高亮**：默认采用**零基础大白话讲解**（先 1 句生活类比说透本质与痛点，再挂标准考试术语；**涉及代码的知识点严禁把所有代码堆到最后一起讲**，必须按「讲一个概念/步骤 → 紧跟该段代码与注释」交替编排，优先写进 `mechanism[i].code`、`steps[i].code`、`code: [{..., "after": "mechanism:0"}]` 或有序 `blocks`）。数学公式直接写 LaTeX（行内 `$...$` / 独立 `$$...$$`），编译器 100% 离线转为原生 MathML Core。`++下划线++` 为主力，`**加粗**` 同词 `<= 10` 次/章，`==标红==` `<= 1.2` 处/千字且少于下划线；按 `definition → mechanism(+inline code) → steps(+inline code) → blocks → formulas/code/fields/tables → examples → pitfalls → callouts → teacher_notes → exercises/exercise_refs` 排布，禁块级 Markdown、反引号与偷懒词（`见PPT`/`同上`/`略。`）。
4. **原题就地 + 每节每章模拟题 + 身份标注与考点快跳**：
   - 全书所有题目必须在 `type`/`number` 醒目标出 **`【原题·PPT】`/`【原题·题库】`/`【原题·老师问答】`** 或 **`【模拟题·加强理解】`/`【模拟题·章末巩固】`/`【模拟题·全真模拟卷】`**（亦兼容显式 `origin` 枚举）；
   - PPT 原题就地写 `kp.exercises`（纯文字题 `figures: []`），大纲点名教材题记入 `exercise_refs`（禁编造题干答案）；
   - 默认每小节在 `sec.exercises` 配 **2–3 道**不同题型的 `【模拟题·加强理解】`（顶部 `ppt_source` 注明 `考点定位 X.X.X（见本节上方）`）；每章末在 `chapter.mock_exercises` 汇集本章原题与全题型 `【模拟题·章末巩固】`，**必填 `related_kp`** 自动生成 PDF/网页双向一键快跳；
   - 每道题按 `【大白话秒懂】` + `【逐项排雷 / 逐空上下文推导 / 分步采分点】` + `【考场秒记】` 写透。
5. **无封面无综述 + 精简书末**：第 1 页直入第 1 章正文、禁写章首概述；默认关机械拼凑的「全书精华汇总」（需时 `--with-global-summary`）；有大纲时书末附 `appendix.syllabus_outline`（自动填 `P.xx` 与快跳），只要大纲自带附录专题（横向比较、核心命令、术语表），必须完整展开写入 `appendix.comparisons` / `commands` / `terms`；默认原生 3 级 `/Outlines`（L1 展开、L2 折叠、X=0）。

---

## 上下文精简五阶段工作流

### 阶段 0：快速扫描与对齐
1. 运行 `python "<SKILL_DIR>/scripts/prep_slides.py" --workspace . --index-only`（有旧版 `.ppt` 可加 `--auto-convert-ppt` / `--com-fallback`）。
2. 汇报章节数、PPTX/PDF 份数与总页数，确认：① 是否有《复习大纲》、课程题型配分或历年原题/实验代码；② 讲解与配题档位（默认**大白话讲解 + 每小节 2–3 道巩固模拟题 + 每章全题型模拟题**，可选纯讲义模式）；③ 输出形态（PDF 必选 + 可选 `--web`/`--notebooklm`/`--cheatsheet`/`--split-chapters`/`--with-docx`；需导入 NotebookLM / Gemini 笔记本时优先推 `--notebooklm` 按章 `.md`，无需重复导分章 PDF）。

### 阶段 1：预处理、整章均衡分片与审阅拼图
```bash
python "<SKILL_DIR>/scripts/prep_slides.py" --workspace . [--chapters 1-4] [--assets-mode curated] [--com-fallback]
```
默认 `--shard-max-pages 156 --shard-max-pdfs 0`（单章 `≤ 156` 页无论几份子课件均保持整章 1 分片 `shards/chXX.txt`；仅单章 `> 156` 页才按最少片数均衡切分 + 单文件小节语义边界自动吸附 + 注入 `!CHAPTER_OUTLINE:` 骨架头生成 `chXXa.txt` 等，并在 `manifest.json` 记录每片 `text_lines`/`text_bytes`）。`.pptx` 默认走原生 `python-pptx` 无损抽取（产出 `!NOTE:`/`!RED:`/`!UL:`/`!BOLD:`/`!TABLE`/`!FIG:`/`!FALLBACK:`）；`.pdf` 自动执行旋转感知裁图 + **矢量图区域聚类紧裁切（`pdf_vector_crop`）**；生成 `.tmp/notes_build/shards/manifest.json`、紧凑文本与自适应 3×3 JPEG 审阅图 `review_sheets/chXX_sheet_NN.jpg`。若工作区附带课后作业、编程题或实验源码，按章切片至 `.tmp/notes_build/supplements/chXX_sup.md` 仅喂给对应章节 Worker（无配套材料的课程跳过，零影响）。

### 阶段 2：子智能体整章隔离整理（并发 ≤ 4）
- **整章单 Worker 铁律（最大化前缀缓存命中）**：单章总页数 `≤ 156` 页时固定由 **1 个子智能体**整章干完，严禁主会话人为传更小的 `--shard-max-pages` 或将 `≤ 156` 页单章拆给多个 Worker；仅单章 `> 156` 页时按 `manifest.json` 均衡分片（1 分片 1 Worker）派发；同时严禁把不同章混塞进同一 Worker。
- **全书单分片且 ≤ 30 页**：可由主会话直接内联写 `.tmp/notes_build/chapters/<shard_id>.json`。
- **全书 > 30 页或 ≥ 2 章/分片（强制隔离）**：
  - **主会话禁令**：**严禁**读取 `raw_slides/*.json`、全量 `shards/*.txt` 或批量查看 `review_sheets/*`；主会话**只读** `.tmp/notes_build/shards/manifest.json`。
  - **派发 Worker**：并发 **≤ 4**（默认推荐 3–4 路；若遇平台限流则降回 2）调 `invoke_subagent`（1 分片 1 Worker），**必须**传 `TypeName="self"` 且 **`Model="flash"`**（1× 原价、沿用 Flash 模型，严禁 `define_subagent` 与 `Model="pro"`）。派单 Prompt 传入 `manifest.json` 中的 `text_lines`、`text_bytes` 与 `review_sheets` 精确列表，要求 Worker 首轮并发一次读齐 `<SKILL_DIR>/references/WORKER_PROMPT_SPEC.md` + 完整 `text_file`（若 `text_lines > 800` 或 `text_bytes > 45000` 须按 800 行分段并发一次读齐，严禁漏掉 800 行之后内容）+ 自身全部 `review_sheets`（+ 对应大纲片段）以锁死前缀缓存，写出 `.tmp/notes_build/chapters/<shard_id>.json`，运行 `python "<SKILL_DIR>/scripts/schema_validator.py" --workspace . --no-state "<json_path>"`，**仅返回精简回执**。
  - **与外部路由/审批协同（零冲突边界）**：写 `/plan` 审批卡时直接标明执行轨为「按阶段 2 派发多路内置 `self` + `flash`（1 分片 1 Worker，并发 ≤ 4）」，**严禁升级为 `/swarm`**（分片无跨章对话需求，避免经理/监工管理开销）；审批后若外部轻执行钩子（如 `agy-cmd`）提示“仅派 1 次子智能体”，仅全书单分片 `≤ 30` 页可遵循，**全书 `> 30` 页或 `≥ 2` 章/分片必须以本节「1 分片 1 个 `flash`」隔离要求为准**，禁把多章硬塞进单个子智能体。

### 阶段 3：辅助图巡检（按需）
优先使用声明式 `aux_figures[].svg_spec`（校验阶段自动检测节点过胖与 `compare_table` 滥用并输出 `[WARN]`）；仅当仍有历史 Matplotlib PNG 辅助图时，用 `plot_style.make_check_sheet()` 生成 `.tmp/notes_build/aux_audit_01.png` 核查。

### 阶段 4：合并校验、编译与三层验收
1. 全量校验：`python "<SKILL_DIR>/scripts/schema_validator.py" --workspace . --all`
2. 如有大纲或定制前缀，按 [DATA_SCHEMA_SPEC.md](references/DATA_SCHEMA_SPEC.md) 生成 `.tmp/notes_build/course_config.json`。
3. 编译核验：`python "<SKILL_DIR>/scripts/doc_compiler.py" --workspace . --course-name "<课程名>" --verify [--web] [--notebooklm] [--outline-depth auto] ...`
4. **三层视觉验收**：主会话仅查看 1 张 `.tmp/notes_build/verify_pdf_sheet.png` + CSS 规则兜底 + 验收后删除 `.tmp/notes_build/`，交付可点击链接。
