# 省流上下文隔离与工程避坑速查（course ppt v6.5）

> 本文档供按需查阅上下文优化清单、Matplotlib 绘图防重叠与 PDF/Web 排障细节；主流程见 [SKILL.md](../SKILL.md)，写作规范见 [WORKER_PROMPT_SPEC.md](WORKER_PROMPT_SPEC.md)。

---

## 一、上下文与额度压降核心清单

1. **子智能体分片隔离（最大降本点）**：
   - `prep_slides.py` 默认按 `--shard-max-pages 156 --shard-max-pdfs 0` 调度：单章 `≤ 156` 页时整章合为 1 个分片交由 **1 个 Worker** 完整消化，最大化锁死前缀缓存命中并消除跨片加粗计数与 `related_kp` 漂移；仅单章超过 `156` 页时按最少片数均衡切分（多文件采用最小 `K` 均衡 DP 打包，单文件按小节语义边界自动吸附并避开动画展开/续页，同时注入 `!SHARD_SPAN:` 与 `!CHAPTER_OUTLINE:` 骨架头），在 `shards/manifest.json` 注册 `shards/<shard_id>.txt`（含 `text_lines`/`text_bytes`）与 `review_sheets/<shard_id>_sheet_*.jpg`；仅有 `.ppt`/`.pptx` 时支持 `--auto-convert-ppt` 自动转 PDF。
   - **主会话绝不读取 `raw_slides/*.json`、全量分片文本或大批量审阅图**：仅读 `shards/manifest.json` 调度并发 `<= 4`（遇限流降回 `2`）的 Worker；每个 Worker 仅消费自己的 1 份紧凑文本 + 自己的审阅拼图，**首轮并发一次读齐输入（超 800 行 / 45 KB 长分片按 800 行分段并发一次读齐以锁死前缀缓存）、严格控好字段类型与高亮密度力争 1 次过检，若遇多条告警必须单次 `edit_file(Edits=[...])` 一次性批量修清**（避免写出大 JSON 后在 80k–140k 高水位上下文上多轮返工），跑完 `--no-state` 校验后仅返回 5 行回执。
2. **紧凑分片文本与动画折页**：
   - `shards/chXXa.txt` 自动将同份 PDF 中“去除页码噪点后前页非空行是后页真子集、图片内容哈希/xref 为子集且不丢失 `!RED:`/`!UL:` 强调线索（同时保护单行章节分隔页）”的动画展开页折叠为 `[Pxx] (动画展开，完整见Pyy)`，仅保留去重后的 `!RED:`、`!UL:`、`!BOLD:` 与 `!FIG: path (WxH)`，体积较带缩进 `raw_slides/*.json` 降低 65–80%。
3. **自适应 3×3 JPEG 审阅拼图**：
   - `prep_slides.py` 默认 `--review-grid auto --review-format jpg`：≤ 4 张图用 2×2，> 4 张图自动切换 3×3（560×360 单元格，JPEG q=85），审阅图张数减少 ~55%，单张体积缩至 PNG 的 1/6 左右。
4. **三层务实视觉验收 + 局部 `edit_file`**：
   - 仅查看自动生成的 1 张 `verify_pdf_sheet.png`（若有自绘辅助图则加看 `aux_audit_*.png`），不逐页传图核验；发现单章或辅助图小错时，仅用 `edit_file` 局部修改并使用 `doc_compiler.py --only-chapter N --verify` 秒级复验，严禁整篇重写。
5. **增量重跑与旧 JSON 脱脂**：仅重跑指定章传 `--chapters` 保留已验收章；复用含 Base64 的历史 JSON 时，用 `prep_slides.py --strip-legacy-dir <dir> --strip-only` 剥离后输出至 `<meta_dir>/legacy_stripped/`。

---

## 二、技术踩坑与内置防护速查

### 1. PDF-First HTML→PDF 引擎与体积控制
- `doc_compiler.py` 默认 `--engine auto`：统一舒适 HTML/CSS（单次模板替换 + 全局唯一 DOM ID）→ Chrome/Edge Headless（内置 `--no-pdf-header-footer` 消除默认 URL/日期页眉）→ PyMuPDF（`fitz`）写入原生 2/3 级 `/Outlines`（`collapse=2` 保持 L1 展开、L2 折叠，书签 X=0 精确定位）、实测右对齐页码页脚、两阶段回填 `[[PG:...]]` 大纲页码并做字体子集化（子集化异常会输出至 `stderr` 告警）。
- 图片经 Pillow 自动压为 JPEG（辅助图 `max_w=1600, q=88`，原图 `max_w=1300, q=84`，可通过 `--pdf-img-max-w`/`--pdf-img-quality` 调优），700 页课程 PDF 稳定在 **5–15 MB**。
- 缺浏览器或 PyMuPDF 时回退 `--engine qt`，此时**严禁**设置 `QT_QPA_PLATFORM=offscreen`（防中文豆腐块）。

### 2. 行内强调边界、PPT 降噪与校验阈值
- **表达式保护**：`scripts/_core/rich_text.py` 统一驱动 `render_rich_inline()`、`strip_rich_markup()` 与 `collect_emphasis_stats()`，自动保护 `C++`/`g++`/`VC++`/`Dev-C++`/`clang++`/`Notepad++`、`i++`/`++i`/`++obj.val`/`ptr->cnt++`/`++i++`、`a==b`/`a == b`、`2**3`/`2 ** 3`、非白名单尖括号（`x < 10 且 y > 5`、`vector<int>`）及递归非交错嵌套（`**++核心++**`）。
- **PPT 提取防误判**：`prep_slides.py` 已内置旋转页 `rotation_matrix` 坐标变换、受控重复母版过滤（仅过滤位置一致的小图标/边缘角标/整页背景，保留中央动画图示）、页眉/页脚空白规范化过滤、1.0–1.25× 紧凑行距下划线与 `"re"` 细矩形识别、按页高缩放标题字号阈值、全页加粗 `> 60%` 清零，以及 `page.get_pixmap(clip=...)` WYSIWYG 裁图。
- **非阻断质量告警（`[WARN]`）**：`schema_validator.py` 按合并章统计：单章同加粗短语 `> 10` 次、标红 `>= 5` 处且多于下划线、标红密度 `> 1.2` 处/千字（`plain_chars >= 500`）、单条标红/下划线重复 `> 3` 次及习题缺少 `【原题/模拟题】` 身份标签时输出 `[WARN]` 提示收敛；`build_state.json` 采用原子落盘。

### 3. Matplotlib 自绘辅助图规范（`plot_style.py`）
- 已在 `import matplotlib` 前自动将 `MPLCONFIGDIR` 隔离至独立临时子目录 `starnote_mplconfig`。
- 支持跨平台 CJK 字体回退 + TrueType cmap 检查、基于 `unicodedata.east_asian_width` 的 CJK 视觉列宽换行与溢出 `stderr` 告警、圆角卡片标题栏裁切及曲线箭头法向量标注。
- 分组大框必须传 `zorder=1`；优先复用 `plot_style.draw_card()`、`draw_table_grid()`、`draw_arrow()`、`save_fig()`。

### 4. 离线网页版（`--web`）排障
- **离线网页版（`--web`）排障与交互能力**：默认内嵌压缩 WebP（无编码器时回退 JPEG）为单个 `.html` 文件（零外链 CDN），内置盲刷自测、`localStorage` 掌握度与错题本、多维筛选栏、快捷键（`j`/`k`/`Space`/`m`/`w`/`/`）、暗黑模式及打印强制浅色 `@media print`；仅需要外置资源目录时传 `--external-assets`。
- **原生 PPTX 与矢量聚类**：`.pptx` 默认走 `python-pptx` 原生无损抽取（含 `!NOTE:` 讲师备注、`!TABLE` 与无损原图），同名 `.pdf` 存在时可用 `--prefer-pdf` 切回 PDF；PDF 矢量图自动执行旋转感知区域聚类紧裁切（`pdf_vector_crop`）。
- 验收时核验 `verify_web_output()` 0 死链、DOM ID 唯一，并用 `node --check` 复核内嵌 `<script>` 语法正确。
