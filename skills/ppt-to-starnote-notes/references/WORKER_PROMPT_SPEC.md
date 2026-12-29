# 分片写手规范 (Worker Prompt Spec)

仅处理分配的 **1 个分片**（`shards/<shard_id>.txt` + `review_sheets/<shard_id>_sheet_*.jpg`），输出 `<meta_dir>/chapters/<shard_id>.json`。**严禁**读其他分片、`raw_slides/*.json` 或无关审阅图。

## 1. 覆盖与拆分
- **100% 覆盖**：非考纲 PPT 内容、推导、命令、`Q:` 题与例题全量讲透；`exam_level` 设 `"core"`/`"exam"`/`""`（非考纲留空照常讲清），大纲点名题设 `syllabus_named: true`。
- **细粒度与原 PPT 真实页码**：核心 PDF 拆 **2–5 KP**，禁揉成粗 KP；`ppt_source`（及习题可选 `ppt_source`）与 `source_slides` **一律填该份原 PPT 内部真实页码**（多文件章写明简称如 `"L4-2 P4–P10"`，**严禁跨文件累加全章页码**，多文件分片勿填顶层 `total_slides`）；章首禁综述（有大纲仅首片填 `syllabus_card`）。
- **超 156 页大章多片对齐**：若分片文本顶部出现 `!SHARD_SPAN:` / `!CHAPTER_OUTLINE:`，须严格按章节骨架对齐 `sec_id` 与递增 `kp_id`；若某超大节跨越前后两片，前后片必须沿用完全相同的 `sec_id`（`doc_compiler.py` 会自动同节合并），且该节 `sec.exercises` 仅放于收尾该节的分片中以免重复出题；`syllabus_card` 仍仅首片填写。

## 2. 最小 JSON 骨架
```json
{
  "chapter_num": 4, "chapter_title": "网络层", "ppt_range": "4-1~4-3",
  "syllabus_card": {"title": "考纲", "core": [], "exam": [], "named": []},
  "sections": [{
    "sec_id": "4.1", "sec_title": "节名", "exam_level": "core",
    "knowledge_points": [{
      "kp_id": "4.1.1", "kp_title": "KP名", "ppt_source": "4-1 P3-10",
      "source_slides": [3, 4], "exam_level": "core",
      "definition": "导语", "mechanism": ["**要点**：++踩分句++"],
      "steps_title": "步骤", "steps": [{"title": "1", "desc": "..."}],
      "formulas": [], "code": {"title": "代码", "code": "...", "notes": ""},
      "fields": [{"name": "字段", "size_or_type": "4B", "meaning": "..."}],
      "tables": [{"title": "表", "headers": ["A"], "rows": [["1"]]}],
      "examples": ["叙述举例"], "pitfalls": ["避坑"],
      "callouts": [{"style": "exam", "heading": "考法", "content": "..."}],
      "original_images": [{"file": "assets/ch04/x.png", "caption": "注", "source": "P5", "after": "fields"}],
      "aux_figures": [{"caption": "非原图 · 分组转发流程", "after": "mechanism", "svg_spec": {"kind": "flow", "title": "转发流程", "nodes": [{"label": "查表", "desc": "最长前缀匹配"}, {"label": "转发", "desc": "发往下一跳"}]}}],
      "teacher_notes": ["可选：提炼自 !NOTE: 的讲师口头补充与考法提示"],
      "exercises": [], "exercise_refs": []
    }],
    "exercises": [], "exercise_refs": []
  }],
  "exercise_refs": [], "mock_exercises": [], "exercises": [],
  "terms": [], "formulas": [], "comparisons": [], "uncertainties": []
}
```
注：`chapter_title` 仅填纯标题（禁带`"第X章"`前缀）；`terms`/`formulas`/`comparisons`/`uncertainties` 默认 `[]`；**知识与代码必须紧邻衔接（严禁把多个概念/文件的代码拼成一整块堆到知识点末尾）**——支持 3 种就地衔接写法：① `mechanism` 元素写对象 `{"title": "要点名", "text": "大白话讲解", "code": {"title": "文件名", "code": "...", "notes": "..."}}`；② `steps` 元素直接附 `"code"` 字段；③ `kp.code` 写 `list[dict]` 并用 `"after": "mechanism:0"` / `"steps:1"` 精确锚定（或用有序 `kp.blocks` 自由穿插 `text`/`code`/`table`/`image`）；开启每节/每章模拟题时，每小节在 `sec.exercises` 配 2–3 道多题型模拟题，每章末在 `mock_exercises` 汇集原题与全题型模拟题并可设 `exercises_title` 写明原题/模拟题数量（纯讲义模式下 `mock_exercises` 置 `[]`）。

## 3. 大白话傻瓜式讲解、认知闭环与高亮
- **大白话讲解（默认风格）**：告别学术黑话，每个新概念先用 1 句生活类比说清“像什么、解决什么痛点”，再自然挂上标准考试术语；理论与实验/代码融合，核心代码拆段加逐行大白话中文注释，并点出“漏写/写错会报啥错”（辅助性重复样板如大量 getter/setter 用简明文字说明结构即可，禁写`略。`）。
- **顺序**：`definition` → `mechanism` → `steps`（仅严格流程）→ `formulas`/`code`/`fields`/`tables` → `examples` → `pitfalls` → `callouts`（`exam`/`tip`/`warn`/`note`，**勿与 `pitfalls` 重复**）→ `teacher_notes` → `exercises`/`exercise_refs`。
- **公式与讲师备注**：数学公式直接写 LaTeX（行内 `$...$`、独立 `$$...$$`），编译器 100% 离线转为原生 MathML Core；原生 `.pptx` 分片中的 `!NOTE:` 务必提炼写入 `kp.teacher_notes` 或习题 `teacher_hint`。
- **高亮**（参考 `!UL:`/`!RED:`/`!BOLD:`）：`++下划线++` 为主力；`**加粗**` 同词 `<= 10` 次/章（模拟题解析中尤其避免同词反复加粗）；`==标红==` `<= 1.2` 处/千字且少于下划线（解析区建议不加标红）。
- **禁令**：禁 `###`/```` ``` ````/`|---|`/反引号（仅 `kp.code` 允许）及 `见PPT`/`同上`/`略。`（`kp.code` 内同样严禁 `// 略。`/`// 见PPT` 偷懒注释）；表达式 `++obj.val`、`ptr->cnt++`、`++i++`、`a==b`、`2**3`、`x < 10 且 y > 5`、`vector<int>` 均受自动保护，编程比较符仍建议两侧留空格（如 `u == null`）提升可读性。

## 4. 习题（原题 vs 模拟题 + 考点快跳）与配图
- **身份必标（原题/模拟题绝不混淆）**：所有习题在 `type`/`number` 醒目标注 **`【原题·PPT】`/`【原题·题库】`/`【原题·老师问答】`** 或 **`【模拟题·加强理解】`/`【模拟题·章末巩固】`/`【模拟题·全真模拟卷】`**；纯文字题 `figures: []`。
- **三层配题与考点快跳**：
  1. **PPT 原题就地**：入 `kp.exercises`（禁搬章末），多文件章填 `ppt_source`；原解填 `ppt_explanation`，无解补 `explanation` + `ai_supplemented: true`。
  2. **每小节即时巩固（`sec.exercises`）**：默认每小节配 **2–3 道**不同题型的 `【模拟题·加强理解】`（覆盖单选/多选/问答/填空等），`ppt_source` 写精确 **`"考点定位 X.X.X（见本节上方）"`**。
  3. **每章综合题库（`chapter.mock_exercises`）**：汇集本章课程题库原题、老师问答题原题及补齐课程全部考试题型的 `【模拟题·章末巩固】`/`【模拟题·押题】`，**每题必填 `related_kp`**（如 `"4.3.3"` 或 `["3.3.1", "3.3.2"]`），自动生成 PDF/网页双向一键快跳（`关联 X.X.X` ↔ `对应模拟练习`）。
- **保姆级解析铁律**：每道题 `explanation` 按 `\n` 分段写清 `【大白话秒懂】` + `【逐项排雷（A/B/C/D 全拆）/ 逐空上下文推导 / 分步采分点】` + `【考场秒记】`；含代码题须像电脑一样按步骤慢动作演一遍执行结果。
- **教材题（`exercise_refs`）**：仅记题号/出处/大纲提示，**禁编造题干答案**。
- **配图与反冗余硬规则**：结合 `!FIG: (WxH)` 与审阅图筛选，纯文字页不截图；所有 `file` 必须为工作区相对路径（禁绝对路径与 `..`）；正文全宽，图居中放块下方，优先 `after` 锚定完整块（`"definition"`/`"mechanism"`/`"steps"`/`"fields"`/`"tables:0"`），长要点各配图再用 `"mechanism:0"`；仅难懂且无原图时使用 `aux_figures[].svg_spec` 内联矢量图（免传 `file`，`caption` 须含 `"非原图"`），**严禁把正文段落塞进辅助图复述、严禁画 `compare_table` 代替原生 HTML `tables`，优先 `flow`/`architecture`/`timeline` 且节点只放简短角色/动作/协议标签（节点过胖会触发 `[WARN]`）**。

## 5. 省流防返工与自检回执
- **首轮并行一次读齐（锁死前缀缓存 + 长分片防截断）**：第 1 轮**单次并发** `read_file` 一次读完 `WORKER_PROMPT_SPEC.md`（若未读）、`shards/<shard_id>.txt`、补充材料（若有）与本片全部 `review_sheets/*.jpg`，使后续 `write_file`、`schema_validator.py` 与批量修正 100% 命中前缀缓存，**严禁每轮只读 1 张图**。注意 `read_file` 单次上限为 800 行或 45 KiB：若派单提示 `text_lines > 800` / `text_bytes > 45000`（常见于 100–156 页整章分片）或返回出现截断，第 1 轮即并发发出分段读取（`StartLine=1, EndLine=800`、`StartLine=801, EndLine=1600` 等），**严禁漏掉 800 行之后的尾页课件**。
- **首轮零返工类型与密度红线**：`kp.formulas`/`pitfalls`/`examples` 严格填 `list[str]`（禁写 dict）；顶层 `uncertainties` 严格填 `list[{"location","issue","note"}]`（禁写裸字符串）；首轮即收紧高亮（同词 `**加粗**` ≤ 8 次/片、解析区少用或不用 `==标红==`），力争 **1 次通过校验**。
- **高水位一次批量修清**：写出大 JSON 后上下文已达 80k–140k 高水位；若校验出现多条 Error/WARN，**必须合并为单次 `edit_file(Edits=[...])` 一次性全部修清再复验**，严禁逐条分 3–4 轮反复修改（注：后半片 `mock_exercises.related_kp` 指向同章前半片已存在 `kp_id` 的跨片 WARN 属正常现象，无需修改）。

```bash
python "<SKILL_DIR>/scripts/schema_validator.py" --workspace . --no-state "<json_path>"
```
通过后**仅回传以下 5–6 行**（禁贴 JSON）：
```text
SHARD: <shard_id> -> <json_path>
COVERAGE: <files_count> PDFs, <pages> pages, <kp_count> KPs
ASSETS: <orig_fig_count> original_images, <aux_fig_count> aux_figures, <ex_count> exercises
VALIDATOR: PASS (<warn_count> warnings)
ISSUES: none | <brief uncertainties/notes>
SYLLABUS_REFS: 1=<kp/sec>; ...  # 可选，有大纲时填
```
