---
name: ppt-to-starnote-notes
description: >-
  Converts multi-file course PDF/PPT slide decks into Portrait A4 StarNote study notes
  (PDF-first with curated local figures, controlled inline highlights, in-place PPT exercises,
  and native 2/3-level outlines), plus optional offline HTML (--web) or Word (--with-docx).
  Use when organizing course slides, PPTs, or lecture PDFs into structured study notes or review docs.
---

# PPT-to-StarNote 课程笔记编排器（v4.5 · PDF 优先 · 分片隔离）

将多份 PDF/PPT 课件整理为**森绿学术讲义风格、重点克制高亮、体积极轻的 StarNote 主打 PDF**（Portrait A4 `16mm 14mm`），按需附单文件离线刷题网页版（`--web`）、速查小册子（`--cheatsheet`）、按章拆分（`--split-chapters`）或 Word（`--with-docx`）。

## 脚本与分层参考索引

`<SKILL_DIR>` 为本 `SKILL.md` 所在目录：
- `scripts/prep_slides.py` — 课件扫描（`--index-only`）、`.ppt`/`.pptx` 自动转 PDF（`--auto-convert-ppt`，PowerPoint/WPS COM → LibreOffice 回退）、PyMuPDF 文本/强调线索抽取（支持旋转页、1.0–1.25× 行距下划线与高分宽屏）、受控重复母版过滤、局部图裁切（`--assets-mode curated`）、**单 PDF 超页自动按页段拆片与紧凑分片文本（`shards/`）**、**自适应 3×3 JPEG 审阅拼图**及旧 JSON 脱 Base64（`--strip-legacy-dir`/`--strip-only`）
- `scripts/schema_validator.py` — JSON 结构、配图安全路径、页码溯源、习题身份标签/解析、强调密度与禁用词校验（含代码块偷懒注释检查；`--all` 自动连带校验 `course_config.json` 与 `syllabus_outline` 目标引用；并发单分片支持 `--no-state`）
- `scripts/doc_compiler.py` — **PDF-First 主编译器**（Edge/Chrome Headless 打印 A4 PDF + PyMuPDF 写入 2/3 级 `/Outlines`（L1 展开、L2 折叠、X=0 精确定位）与两阶段大纲页码 `[[PG:...]]`，支持 `--web` / `--external-assets` / `--outline-depth auto|2|3` / `--with-global-summary` / `--cheatsheet` / `--split-chapters` / `--only-chapter` / `--with-docx` / `--pdf-img-max-w` / `--pdf-img-quality` / `--verify`）
- `scripts/web_exporter.py` — 统一 HTML/CSS 排版核心（单次模板替换、全局唯一 CSS-safe DOM ID 分配、跨章考点互跳与独立 `--verify` 校验）
- `scripts/plot_style.py` — 自绘 `aux_figures` 统一样式（东亚宽 CJK 精准换行、溢出告警、圆角裁切标题栏、法向量曲线箭头标注）与 `make_check_sheet()`（共享内部模块位于 `scripts/_core/`）
- **分层按需参考**：
  - [WORKER_PROMPT_SPEC.md](references/WORKER_PROMPT_SPEC.md) — **分片子智能体唯一必读**（写作铁律、最小 JSON 骨架、高亮/习题/配图规范与精简回执）
  - [DATA_SCHEMA_SPEC.md](references/DATA_SCHEMA_SPEC.md) — **按需读取**：完整字段表、`course_config.json` 与 `appendix.syllabus_outline`
  - [QUOTA_AND_PITFALLS.md](references/QUOTA_AND_PITFALLS.md) — **按需读取**：省流隔离清单、Matplotlib 绘图与 PDF/Web 排障

## 环境与目录约定

1. **运行依赖**：主路径需 `pymupdf`（`fitz`）、`Pillow`、`pypdf` 与本机 Chrome/Edge；仅自绘辅助图或 `--engine qt` 回退需 `matplotlib`/`PySide6`（Qt 回退禁设 `QT_QPA_PLATFORM=offscreen`）。
2. **共享临时目录**：中间产物统一存 `<workspace>/.tmp/notes_build/`，验收通过后删除 `.tmp/notes_build/`，保留成品与 `assets/`、`figures/`。若后续计划增量修订大纲附录，可仅清理大体积缓存（`shards/`、`review_sheets/`、`raw_slides/`）并归档保留 `chapters/` 与 `course_config.json`。

## v4 核心铁律

1. **全量覆盖 + 考纲标注 + 细粒度拆分**：非大纲 PPT 内容绝不删减；`exam_level` 区分 `"core"`/`"exam"`/`""`，大纲点名原题设 `syllabus_named: true`；每份核心 PDF 拆 2–5 个 KP。
2. **精选原图就近居中**：纯文字页不截图；正文 100% 全宽，原图用 `after` 居中嵌于语义块正下方；仅难懂且无原图时自绘 `aux_figures`（`caption` 须含 `"非原图"`）。
3. **大白话傻瓜式讲解 + 三层克制高亮 + 认知闭环**：默认采用**零基础大白话讲解**（先用 1 句生活类比说透本质与痛点，再自然挂上标准考试术语；理论与实验/代码融合，核心代码拆段配逐行大白话注释与报错避坑，拒绝学术黑话堆砌；用户明确要学术精简风时可切换）。`++下划线++` 为主力，`**加粗**` 同词 `<= 10` 次/章，`==标红==` `<= 1.2` 处/千字且少于下划线；按 `definition → mechanism → steps → formulas/code/fields/tables → examples → pitfalls → callouts → exercises/exercise_refs` 排布，禁块级 Markdown、反引号与偷懒词（`见PPT`/`同上`/`略。`）。
4. **原题就地 + 每节每章模拟题 + 身份标注与考点快跳**：
   - **明确标注身份**：全书所有题目必须在 `type`/`number` 醒目标出 **`【原题·PPT】`/`【原题·题库】`/`【原题·老师问答】`** 或 **`【模拟题·加强理解】`/`【模拟题·章末巩固】`/`【模拟题·全真模拟卷】`**，严禁原题与模拟题混淆；
   - **原题就地 & 防编造**：PPT 原题就地写 `kp.exercises`（纯文字题 `figures: []`），大纲点名教材题记入 `exercise_refs`（禁编造题干答案）；
   - **默认开启「每节 + 每章」分层模拟题（结合课程真实考试题型）**：每小节（如 `1.1`、`1.2`）在 `sec.exercises` 配 **2–3 道**不同题型的 `【模拟题·加强理解】`（顶部 `ppt_source` 注明 `考点定位 X.X.X（见本节上方）`）；每章末在 `chapter.mock_exercises` 汇集本章原题与覆盖课程全部题型（单选/多选/问答/填空/程序设计等）的 `【模拟题·章末巩固】`，**必填 `related_kp`** 自动生成 PDF/网页双向一键快跳（`关联 X.X.X` ↔ `对应练习`）；若用户给出期末试卷题型配分，可按需在书末追加独立压轴章（如 `ch10a`/`ch10b`）1–2 套 100 分全真模拟卷。
   - **零基础保姆级解析**：每道题按 `【大白话秒懂】` + `【逐项排雷 / 逐空上下文推导 / 分步采分点】` + `【考场秒记】` 写透，带代码的题逐行慢动作演清执行过程。
5. **无封面无综述 + 精简书末**：第 1 页直入第 1 章正文、禁写章首概述；默认关脚本机械拼凑的冗余「全书精华汇总」（需时 `--with-global-summary`）；有大纲时书末附 `appendix.syllabus_outline`（自动填 `P.xx` 与快跳，不设打卡表），**只要《复习大纲》自身包含附录专题（跨章横向归纳比较、核心命令与参数、必知术语表等），必须完整展开写入 `course_config.json` 的 `appendix.comparisons` / `commands` / `terms`，严禁压缩成 `syllabus_outline` 末尾几行简略索引或留空**；默认原生 3 级 `/Outlines`（结构简时自动 2 级）。

---

## 上下文精简五阶段工作流

### 阶段 0：快速扫描与对齐
1. 运行 `python "<SKILL_DIR>/scripts/prep_slides.py" --workspace . --index-only`（仅有 `.ppt`/`.pptx` 时可加 `--auto-convert-ppt` 自动调用本机 PowerPoint/WPS/LibreOffice 转为 PDF 后入库）。
2. 汇报章节数、PDF 份数与总页数，确认：① 是否有《复习大纲》、课程题型配分或历年原题/实验代码；② 讲解与配题档位（默认**大白话傻瓜式讲解 + 每小节 2–3 道巩固模拟题 + 每章全题型模拟题（标明原题/模拟题并带考点快跳）**，可选加期末全真模拟卷，或切为纯讲义无模拟题）；③ 输出形态（PDF 必选 + 可选 `--web`/`--cheatsheet`/`--split-chapters`（导入 NotebookLM 推荐）/ `--with-docx`）。

### 阶段 1：预处理、紧凑分片与审阅拼图
```bash
python "<SKILL_DIR>/scripts/prep_slides.py" --workspace . [--chapters 1-4] [--assets-mode curated] [--auto-convert-ppt]
```
生成 `assets/chXX/*_figN.png`、`.tmp/notes_build/shards/manifest.json`、紧凑文本 `shards/chXXa.txt`（按图哈希/xref 智能折叠动画展开页并保留分隔页与颜色线索、去重 `!RED:`/`!UL:`/`!BOLD:`/`!FIG:`；单份超大 PDF 超过 `--shard-max-pages` 时自动按页段拆片）及自适应 3×3 JPEG 审阅图 `review_sheets/chXXa_sheet_NN.jpg`；增量重跑传 `--chapters` 保留已验收章，输入文件或参数变化自动失效缓存，`--force` 自动清理旧分片残留；旧 JSON 瘦身可加 `--strip-legacy-dir <dir> [--strip-only]`。

### 阶段 2：子智能体分片隔离整理（并发 ≤ 2）
- **单分片且 ≤ 30 页**：可由主会话直接内联写 `.tmp/notes_build/chapters/<shard_id>.json`。
- **≥ 2 分片或 > 40 页（强制隔离）**：
  - **主会话禁令**：**严禁**读取 `raw_slides/*.json`、全量 `shards/*.txt` 或批量查看 `review_sheets/*`；主会话**只读** `.tmp/notes_build/shards/manifest.json`。
  - **派发 Worker**：并发 **≤ 2** 调 `invoke_subagent`（1 分片 1 Worker），**必须**传 `TypeName="self"`（1× 原价，严禁 `define_subagent` 与 `Model="pro"`）。**模型选择（用户显式指定策略）**：所有分片统一调用**当前主模型同家族的低思考档**（不再升级/沿用 `Model="inherit"`）——从 `invoke_subagent` 的 `Model` 枚举中显式传对应 `(Low)`（如 `Gemini Neon (Low)`、`Gemini Carbon (Low)`、`Gemini Helium (Low)`、`Gemini Hydrogen (Low)`）；仅当当前宿主枚举不含对应 `(Low)` 项、主模型无独立低思考档或为 `Orchestrator` 时，回退 `Model="flash"`。要求 Worker 仅读 `<SKILL_DIR>/references/WORKER_PROMPT_SPEC.md` + 自身 1 份 `text_file` + 自身 `review_sheets`（+ 对应大纲片段），写出 `.tmp/notes_build/chapters/<shard_id>.json`，运行 `python "<SKILL_DIR>/scripts/schema_validator.py" --workspace . --no-state "<json_path>"`，**仅返回精简回执**。

### 阶段 3：全局辅助图巡检（按需）
若绘制了 `aux_figures`，用 `plot_style.make_check_sheet()` 生成 `.tmp/notes_build/aux_audit_01.png`（超 9 图自动分页）核查重叠与图例；有瑕疵仅用 `edit_file` 局部修正并重绘。

### 阶段 4：合并校验、编译与三层验收
1. 全量校验：`python "<SKILL_DIR>/scripts/schema_validator.py" --workspace . --all`
2. 如有大纲或定制前缀，按 [DATA_SCHEMA_SPEC.md](references/DATA_SCHEMA_SPEC.md) 生成 `.tmp/notes_build/course_config.json`（注意区分 `--with-global-summary` 机械汇总与大纲原生附录：大纲自带的横向比较、主要命令、术语表须完整展开写入 `appendix.comparisons` / `commands` / `terms`，严禁压缩成 `syllabus_outline` 末尾几行简略索引或留空）。
3. 编译核验：`python "<SKILL_DIR>/scripts/doc_compiler.py" --workspace . --course-name "<课程名>" --verify [--web] [--outline-depth auto] ...`
4. **三层视觉验收**：主会话仅查看 1 张 `.tmp/notes_build/verify_pdf_sheet.png`（底线防错）+ CSS 规则兜底版式 + 验收后删除 `.tmp/notes_build/`（若后续计划增量修订大纲附录，可仅清理大体积缓存 `shards/`、`review_sheets/`、`raw_slides/` 并归档保留 `chapters/` 与 `course_config.json`），交付可点击链接并提示用户快速翻阅抽检。
