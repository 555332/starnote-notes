# 省流上下文隔离与工程避坑速查（v4）

> 本文档供按需查阅上下文优化清单、Matplotlib 绘图防重叠与 PDF/Web 排障细节；主流程见 [SKILL.md](../SKILL.md)，写作规范见 [WORKER_PROMPT_SPEC.md](WORKER_PROMPT_SPEC.md)。

---

## 一、上下文与额度压降核心清单

1. **子智能体分片隔离（最大降本点）**：
   - `prep_slides.py` 自动按 `--shard-max-pdfs 4 --shard-max-pages 60` 将大章拆片，在 `shards/manifest.json` 注册每个分片的 `shards/<shard_id>.txt` 与 `review_sheets/<shard_id>_sheet_*.jpg`。
   - **主会话绝不读取 `raw_slides/*.json`、全量分片文本或大批量审阅图**：仅读 `shards/manifest.json` 调度并发 `<= 2` 的 Worker；每个 Worker 仅消费自己的 1 份紧凑文本 + 自己的审阅拼图，跑完 `--no-state` 校验后仅返回 5 行回执。
2. **紧凑分片文本与动画折页**：
   - `shards/chXXa.txt` 自动将同份 PDF 中“前页非空行是后页真子集且无独立新增图”的动画展开页折叠为 `[Pxx] (动画展开，完整见Pyy)`，仅保留去重后的 `!RED:`、`!UL:`、`!BOLD:` 与 `!FIG: path (WxH)`，体积较带缩进 `raw_slides/*.json` 降低 65–80%。
3. **自适应 3×3 JPEG 审阅拼图**：
   - `prep_slides.py` 默认 `--review-grid auto --review-format jpg`：≤ 4 张图用 2×2，> 4 张图自动切换 3×3（560×360 单元格，JPEG q=85），审阅图张数减少 ~55%，单张体积缩至 PNG 的 1/6 左右。
4. **三层务实视觉验收 + 局部 `edit_file`**：
   - 仅查看自动生成的 1 张 `verify_pdf_sheet.png`（若有自绘辅助图则加看 `aux_audit_*.png`），不逐页传图核验；发现单章或辅助图小错时，仅用 `edit_file` 局部修改并使用 `doc_compiler.py --only-chapter N --verify` 秒级复验，严禁整篇重写。
5. **增量重跑与旧 JSON 脱脂**：仅重跑指定章传 `--chapters` 保留已验收章；复用含 Base64 的历史 JSON 时，用 `prep_slides.py --strip-legacy-dir <dir> --strip-only` 剥离后输出至 `<meta_dir>/legacy_stripped/`。

---

## 二、技术踩坑与内置防护速查

### 1. PDF-First HTML→PDF 引擎与体积控制
- `doc_compiler.py` 默认 `--engine auto`：统一舒适 HTML/CSS → Chrome/Edge Headless（内置 `--no-pdf-header-footer` 消除默认 URL/日期页眉）→ PyMuPDF（`fitz`）写入原生 2/3 级 `/Outlines`、干净页眉页脚、两阶段回填 `[[PG:...]]` 大纲页码并做字体子集化。
- 图片经 Pillow 自动压为 JPEG（辅助图 `max_w=1600, q=88`，原图 `max_w=1300, q=84`，可通过 `--pdf-img-max-w`/`--pdf-img-quality` 调优），700 页课程 PDF 稳定在 **5–15 MB**。
- 缺浏览器或 PyMuPDF 时回退 `--engine qt`，此时**严禁**设置 `QT_QPA_PLATFORM=offscreen`（防中文豆腐块）。

### 2. 行内强调边界、PPT 降噪与校验阈值
- **表达式保护**：`render_rich_inline()` 与 `schema_validator.py` 自动保护 `C++`/`g++`/`VC++`/`Dev-C++`/`clang++`/`Notepad++`、`i++`/`++i`、`a == b`、`2 ** 3` 及中英混排紧邻（如 `IPv4++首部长度++`）；若遇 `10万+` 紧挨 `++` 等极端情形，改用全角加号 `++10万＋++` 或 `<span class="hl-underline">10万+</span>`。
- **PPT 提取防误判**：`prep_slides.py` 已内置页眉/页脚区域过滤（`repeated_lines` 仅统计 `y0 < 0.14*ph` 或 `y1 > 0.88*ph`）、分数线/表格横线与下划线区分、全页加粗 `> 60%` 清零，以及 `page.get_pixmap(clip=...)` WYSIWYG 裁图（防 WPS/PPT 负纵向矩阵导致原图倒置）。
- **非阻断质量告警（`[WARN]`）**：`schema_validator.py` 按合并章统计：单章同加粗短语 `> 10` 次、标红 `>= 5` 处且多于下划线、标红密度 `> 1.2` 处/千字（`plain_chars >= 500`）、单条标红/下划线重复 `> 3` 次时输出 `[WARN]` 提示收敛。

### 3. Matplotlib 自绘辅助图规范（`plot_style.py`）
- 必须在 `import matplotlib` 前设置 `os.environ.setdefault("MPLCONFIGDIR", tempfile.gettempdir())`。
- 微软雅黑缺失箭头字形（`↔` `⇒` `⇐` `⇔` `▶` `◀` `⇄` `⟶` `⟵`）使用 ASCII 箭头或由 `plot_style.sanitize_text()` 清洗。
- 分组大框必须传 `zorder=1`；优先复用 `plot_style.draw_card()`、`draw_table_grid()`、`draw_arrow()`、`save_fig()`。

### 4. 离线网页版（`--web`）排障
- 默认内嵌压缩 WebP（无编码器时回退 JPEG）为单个 `.html` 文件；仅需要外置资源目录时传 `--external-assets`。
- 验收时核验 `verify_web_output()` 0 死链、DOM ID 唯一，并用 `node --check` 复核内嵌 `<script>` 语法正确。
