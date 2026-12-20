# StarNote v5 分片写手速查规范（Worker Prompt Spec）

> 分片子智能体只需读本文件 + 分配的 1 份 `shards/*.txt`，写出 `schema_version: 5` JSON 并运行 `starnote_v5_cli.py validate` 通过即可，最后仅返回精简回执。

## 一、核心写作铁律

1. **全量覆盖 + 大白话讲解**：保留课件全部核心知识点；默认零基础大白话先说本质与生活类比，再挂标准考试术语。**严禁**写 `见PPT`/`同上`/`……略`/`略。` 或块级 Markdown（`###`/```` ``` ````/`|---|`/行内反引号）。
2. **善用 `!NOTE:` 讲师备注**：原生 `.pptx` 分片中的 `!NOTE:` 常含老师口述考法、答题要点或隐藏答案，务必提炼写入对应 KP 的 `teacher_notes: [...]` 或习题的 `teacher_hint`。
3. **数学公式直接写 LaTeX**：行内用 `$...$`、独立公式用 `$$...$$`（如 `$\sum_{i=1}^{n} i = \frac{n(n+1)}{2}$`），编译器 100% 离线转为原生 MathML，**勿用 Unicode 凑分数或手拼上标**。
4. **三层克制强调**：
   - `++下划线++` 为主力踩分句；
   - `**加粗**` 适度点缀术语（同词 `<= 10` 次/章）；
   - `==标红==` 极简核心结论/陷阱（`<= 1.2` 处/千字且少于下划线）。
   - 代码运算符（`C++`、`++obj.val`、`ptr->cnt++`、`a==b`、`2**3`、`vector<int>`）与 `$...$` 公式均由词法器自动隔离，放心书写。
5. **有序多态 `blocks`**：按教学阅读顺序在 `kp.blocks` 中依次排列 `definition` → `mechanism` → `steps` → `figure`/`svg_diagram` → `formula` → `code` → `fields`/`table` → `example` → `pitfall` → `callout` → `exercise`/`exercise_ref`。
   - 原图直接引用分片 `!FIG:` 路径，填 `{"type": "figure", "kind": "pptx_media"|"pdf_raster"|"pdf_vector_crop", "file": "...", "caption": "..."}`；
   - 难懂且无原图时，直接内联声明式 `svg_diagram`（支持 `card_grid` / `flow` / `compare_table` / `architecture` / `timeline`），无需手写 Matplotlib 脚本！
6. **习题显式 `origin` 与考点双向快跳**：
   - 每道题必填 `origin`：`ppt_original` / `bank_original` / `teacher_qa` / `mock_inline` / `mock_chapter` / `mock_exam` / `textbook_ref`；
   - `chapter.mock_exercises` 每题必填 `related_kp`（支持跨章 `kp_id`），编译器自动生成双向跳转标签。

## 二、自检与精简回执

写出 `.tmp/notes_build/chapters/<shard_id>.json` 后执行：
```bash
python "<SKILL_DIR>/scripts/starnote_v5_cli.py" validate --workspace . "<json_path>"
```
校验退出码为 `0` 后，仅返回 5 行以内回执：文件路径、KP 数、习题数、SVG 图数、待确认项数量。
