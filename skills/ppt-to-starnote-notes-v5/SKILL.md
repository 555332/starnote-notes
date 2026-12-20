---
name: ppt-to-starnote-notes-v5
description: >-
  Next-generation v5.0 StarNote course notes compiler: native python-pptx speaker notes &
  emphasis extraction, PyMuPDF vector diagram clustering, typed polymorphic v5 schema with
  lossless v4 migration, 100% offline LaTeX-to-MathML Core math rendering, declarative inline
  SVG diagrams, Portrait A4 StarNote PDF with L1-open/L2-collapsed native /Outlines, and a
  self-contained interactive offline study web app (wrong-question bank, blind-quiz mode,
  localStorage mastery, keyboard shortcuts). Use when organizing course PPTX/PPT/PDF decks
  into next-gen study notes or comparing v5.0 against v4.5.
---

# PPT-to-StarNote 课程笔记编排器（v5.0 · 原生 PPTX · 离线 MathML · 矢量 SVG · 交互刷题）

将多份 `.pptx` / `.ppt` / `.pdf` 课程课件整理为**森绿学术讲义风格、100% 离线原生 MathML 公式与矢量 SVG 图示的 Portrait A4 StarNote PDF**，并可一键导出**带错题本、盲测刷题模式与 `localStorage` 掌握度的单文件离线交互学习 Web 应用**。

## v5.0 架构与统一 CLI（`<SKILL_DIR>/scripts/starnote_v5_cli.py`）

```bash
python "<SKILL_DIR>/scripts/starnote_v5_cli.py" --help
```

| 子命令 | 核心能力 | 对应模块 |
| :--- | :--- | :--- |
| `prep` | 原生 `python-pptx` 抽取（**演讲者备注 speaker notes**、精确 run 级加粗/红字/下划线、原生表格、无损 `ppt/media/*` 原图、复杂页回退标记）+ PyMuPDF 旋转感知裁图 + **矢量图区域聚类裁切** + 动画去重 + 页段自动分片 + Windows PowerPoint COM 转换（`--com-fallback`） | `starnote_v5/ingest/pptx_native.py`<br>`starnote_v5/ingest/pdf_ingest.py` |
| `validate` | `schema_version: 5` 严格结构、路径防穿越、多态块类型、显式枚举（`origin`/`kind`）、数学/代码隔离禁用词、强调密度与跨章 `related_kp` 校验（支持 `--auto-migrate`） | `starnote_v5/schema/model.py`<br>`starnote_v5/schema/validator.py` |
| `migrate` | **无损 v4 → v5 自动迁移**（支持单文件或整目录，自动将 v4 的 `original_images`/`aux_figures` `after` 锚点落位为有序多态 `blocks`，并推断 `exercise.origin` 与 `figure.kind`） | `starnote_v5/schema/migrate.py` |
| `diagram` | 声明式 JSON 规范（`card_grid` / `flow` / `compare_table` / `architecture` / `timeline`）→ 零溢出 CJK 换行的 Crisp SVG（可选 `--format png`） | `starnote_v5/render/svg_diagrams.py` |
| `compile` | 编译 Portrait A4 StarNote PDF（L1 展开 / L2 折叠 / X=0 目标原生 `/Outlines`、两阶段 `[[PG:...]]` 大纲页码、跨章 KP↔习题双向快跳）与 `--web` 离线刷题 Web 应用（支持 `--verify`） | `starnote_v5/export/pdf_compiler.py`<br>`starnote_v5/export/web_app.py` |

- **按需参考文档**：
  - [WORKER_PROMPT_SPEC.md](references/WORKER_PROMPT_SPEC.md) — 分片写手唯一必读（v5 多态块写法、LaTeX 公式、SVG 图表与精简回执）
  - [V5_SCHEMA_SPEC.md](references/V5_SCHEMA_SPEC.md) — `schema_version: 5` 完整字段契约、枚举表与无损 v4 迁移说明

## v5 核心工作流

1. **阶段 0（扫描对齐）**：运行 `python "<SKILL_DIR>/scripts/starnote_v5_cli.py" prep --workspace . --index-only`，确认课件结构、大纲/题型需求及输出形态（PDF / `--web`）。
2. **阶段 1（原生抽取与分片）**：运行 `python "<SKILL_DIR>/scripts/starnote_v5_cli.py" prep --workspace . [--com-fallback]`，生成 `assets/chXX/*` 与 `.tmp/notes_build/shards/manifest.json`（含 `!NOTE:` 讲师备注、`!RED:`/`!UL:`/`!BOLD:`、`!TABLE:`、`!FIG:`）。
3. **阶段 2（分片隔离写作与校验）**：
   - 多分片时按 `manifest.json` 并发 **≤ 2** 调 `invoke_subagent` 派发分片 Worker，**必须**传 `TypeName="self"` 且 **`Model="flash"`**（1× 原价、沿用 Flash 模型，严禁 `define_subagent` 与 `Model="pro"`；每分片仅读 `WORKER_PROMPT_SPEC.md` + 自身 `text_file` + 自身 `review_sheets`），输出 `schema_version: 5` JSON 至 `.tmp/notes_build/chapters/<shard_id>.json`。
   - 已有 v4 JSON 时可直接 `migrate` 或直接 `compile`（自动无损迁移，支持与 v4.5 同源 A/B 对比）。
   - 单分片校验：`python "<SKILL_DIR>/scripts/starnote_v5_cli.py" validate --workspace . "<json_path>"`。
4. **阶段 3（全量校验与编译验收）**：
   ```bash
   python "<SKILL_DIR>/scripts/starnote_v5_cli.py" validate --workspace . --all [--config course_config.json]
   python "<SKILL_DIR>/scripts/starnote_v5_cli.py" compile --workspace . --course-name "<课程名>" --web --verify
   ```
   核查 `.tmp/notes_build/verify_pdf_sheet.png` 后清理 `.tmp/notes_build/` 临时缓存并交付 PDF 与离线网页版。
