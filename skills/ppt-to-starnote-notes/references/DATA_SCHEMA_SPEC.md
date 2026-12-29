# course ppt v6.5 数据与配置规范（按需参考 · 100% 兼容 v4.5/v5/v6）

> 分片写手核心写作规则、三层高亮语法与习题/配图铁律见 [WORKER_PROMPT_SPEC.md](WORKER_PROMPT_SPEC.md)（本文件提供完整字段契约、`course_config.json` 与 `appendix.syllabus_outline` 参考，供全书配置及主会话核对使用）。

---

## 一、正文文本通用规则速览

- **离线 LaTeX → MathML Core**：所有正文与公式支持行内 `$...$` 与独立 `$$...$$`（原子词法器先隔离公式与 `<code>...</code>`，再解析强调），零外部 CDN/JS 依赖。
- **受控行内强调**：`++下划线++`（主力踩分句，自动保护 `C++`/`g++`/`i++`/`++i`/`++obj.val`/`ptr->cnt++`/`++i++`）｜`**加粗**`（适度术语点缀，同章同词 `<= 10` 次，自动保护 `2**3`/`x**n`）｜`==标红==`（极简结论/陷阱，`<= 1.2` 处/千字且少于下划线，自动保护 `a==b`/`a == b`）；亦兼容白名单标签 `<strong>`、`<span class="hl-underline">`、`<span class="hl-red">`、`<sub>`、`<sup>`、`<code>`（非标签尖括号如 `x < 10 且 y > 5`、`vector<int>` 原样保留）。
- **结构化列表**：文本字段均支持 `str` 或 `list[str]`；连续 `- ` / `• ` / `* ` 自动转无序列表，连续 `1. ` / `1、`（顿号后可不加空格）自动转有序列表，连续 `(1)` / `（1）` / `（一）` / `①`–`⑳` / `一、` 自动转子编号列表。
- **禁令**：禁 `###` / ```` ``` ```` / `|---|` / 行内反引号 `` `...` ``（`kp.code` 除外，且允许 `# include` 预处理指令）；禁 `见PPT` / `同上` / `……略` / `略。`（含 `kp.code` 内的 `// 略。`/`// 见PPT` 偷懒注释；`战略。/方略。/缩略。` 及 `uncertainties`/`exercise_refs` 备注不误报）及 `【图表 / 图示文字化】` 等套话。
- **图片路径安全**：所有 `file` 必须为工作区相对路径，严禁绝对路径或 `..` 路径穿越。

---

## 二、分章 JSON 规范（`chapters/chXX.json` / `chXXa.json`）

大章可按分片拆为 `ch04a.json`、`ch04b.json`（填相同整数 `chapter_num`，编译器按章自动合并 `sections`、`mock_exercises`、`exercise_refs`、`exercises`、`syllabus_card` 等）。

### 顶层字段

| 字段名 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `chapter_num` | `int` | **是** | 章节编号（如 `1`、`4`、`12`） |
| `chapter_title` | `str` | **是** | 章节主标题（纯标题，勿带"第X章"前缀） |
| `ppt_range` | `str` | **是** | 对应课件范围（如 `"4-1 ~ 4-3（共45页）"`） |
| `sections` | `list[Section]` | **是** | 本章各小节结构化内容（非空） |
| `terms` / `formulas` / `comparisons` | `list[dict]` | **是** | 默认留 `[]`；仅 `--with-global-summary` 或 `--cheatsheet` 时汇总 |
| `uncertainties` | `list[dict]` | **是** | 待确认疑问清单（`location`/`issue`/`note`），无则 `[]` |
| `exercise_refs` | `list[str \| ExerciseRef]` | 可选 | 大纲点名但非 PPT 原题的教材自查引用（禁编造题干答案） |
| `mock_exercises` | `list[Exercise]` | 可选 | **默认开启**：章末原题与全题型模拟题库（每题必填 `related_kp` 生成双向考点快跳，并在 `type` 标注 `【原题·...】` 或 `【模拟题·...】`）；纯讲义模式置 `[]` |
| `exercises_title` | `str` | 可选 | 自定义章末题库节标题（如 `"本章原题与模拟押题库（共 20 题：12 原题 + 8 全题型模拟题）"`） |
| `exercises` | `list[Exercise]` | 可选 | 向后兼容章末题库别名，**默认 `[]`**（禁搬运 PPT 原题到此） |
| `total_slides` | `int` | 可选 | 仅**单份 PDF 整章**时填写，配合 `source_slides` 与 `excluded_slides` 触发 100% 连续页码校验；多份 PDF 合成一章时勿填，保持各文件自身真实页码 |
| `excluded_slides` | `dict \| list[int]` | 可选 | 封面/目录/过渡页码说明（如 `{"1": "cover"}`） |
| `syllabus_card` | `dict` | 可选 | 仅在有《复习大纲》时用：`{"title": "...", "core": [...], "exam": [...], "named": [...]}` |
| `protocols` / `mechanisms` | `list[dict]` | 可选 | 协议/核心机制汇总（全局汇总模式用） |
| `knowledge_framework` / `learning_objectives` / `key_points_and_pitfalls` | `str / list` | 兼容 | 历史兼容字段，**默认不渲染**（章首直奔正文） |

### `Section` 与 `KP` 核心字段

- **`Section`**：`sec_id`（`"4.1"`）、`sec_title`、`exam_level`（`"core"`/`"exam"`/`""`）、`named_exercises`（可选 `list[str]`）、`summary`（可选）、`knowledge_points`（非空 `list[KP]`）、`exercises`（本节随堂巩固模拟题，默认 2–3 道不同题型，标明 `【模拟题·加强理解】` 与 `ppt_source: "考点定位 X.X.X（见本节上方）"`）、`exercise_refs`、`source_slides`（可选）。
- **`KP` 必填**：`kp_id`（`"4.1.1"`）、`kp_title`、`ppt_source`（**优先渲染在页码徽标中**，一律写原 PPT 简称 + 该文件内部真实页码如 `"L4-2 P3–P10"`，禁跨文件累加）、`source_slides`（原 PPT 内部真实整数页码 `list[int]`）、`exam_level`（`"core"`/`"exam"`/`""`），以及至少一项内容体。
- **`KP` 内容体（按认知闭环渲染）**：
  1. `definition`（`str | list[str]`）：直出首段导语，不套 `核心定义` 固定标签；
  2. `mechanism`（`str | list[str | {"title", "text", "code"}]`）+ 可选 `mechanism_title`：每条要点可直接挂内联 `code` 实现「讲解紧跟代码」；
  3. `steps`（`list[str | {"title", "desc", "code"}]`）+ 可选 `steps_title`（默认 `执行步骤`）：每一步可直接挂内联 `code`；
  4. `blocks`（可选 `list[dict]`）：有序图文代码混排流（`type`: `"heading"`/`"text"`/`"code"`/`"table"`/`"formula"`/`"image"`/`"callout"`/`"pitfall"`），用于复杂编码章节自由交替讲解与代码；
  5. `formulas`（`list[str]`）、`code`（`str | {"title", "code", "notes", "after"} | list[dict | str]`，支持 `"after": "mechanism:0"` / `"steps:1"` 锚定紧跟对应要点）、`fields`（`list[{"name", "size_or_type", "meaning"}]`）、`tables`（`list[{"title", "headers", "rows"}]`）；
  5. `examples`（`list[str]`）：纯叙述举例（非习题）；
  6. `pitfalls`（`list[str]`）：简短避坑提醒；
  7. `callouts`（`list[{"style": "exam"|"tip"|"warn"|"note", "heading": "...", "content": str|list[str]}]`）：专题点拨，勿与 `pitfalls` 重复；
  8. `teacher_notes`（可选 `str | list[str]`）：提炼自原生 `.pptx` `!NOTE:` 的讲师备注与课堂提示；
  9. `exercises`（PPT 原题就地排布）& `exercise_refs`（教材自查引用）。
- **`KP` 配图（`original_images` / `aux_figures`）**：
  - 每项含 `file`（`aux_figures` 提供 `svg_spec` 时可省）、`caption`（`aux_figures` 须含 `"非原图"`）、可选 `source` / `legend` / `is_dir_slide` / `svg_spec`；
  - **`svg_spec` 内联矢量图（推荐替代 Matplotlib 文本卡片）**：支持 `kind`: `"flow"` / `"architecture"` / `"timeline"` / `"card_grid"` / `"compare_table"`（**反冗余硬规则**：文字对比优先原生 HTML `tables`，`compare_table`、>4 张卡片、节点 `label > 26字` / `desc > 55字` / 总字数 `> 320字` 均触发校验器 `[WARN]`）；
  - `after`（默认紧跟核心原理/步骤后）：优先锚定完整语义块 `"definition"` / `"mechanism"` / `"steps"` / `"formulas"` / `"code"` / `"fields"` / `"tables"` / `"tables:0"` / `"examples"`，仅多条长要点各自配图时用 `"mechanism:0"`；
  - `layout`：`"inline"`（默认居中，单张方/竖图 `w/h <= 1.35` 自动收窄，同锚点 2 张常规图双列并排）| `"full"`（超宽图 `w/h > 2.3` 与 `aux_figures` 整栏独占）；历史 `"side"` 自动退化为 `"inline"`。

### `KP` 最小结构示例

```json
{
  "kp_id": "4.1.1",
  "kp_title": "IPv4 分组首部格式与核心字段",
  "ppt_source": "4-1 P3-P10",
  "source_slides": [3, 4, 5, 6, 7, 8, 9, 10],
  "exam_level": "core",
  "definition": "**IPv4 分组**由首部和数据两部分组成，++固定首部长度为 20 字节++。",
  "mechanism": ["**长度单位差异（高频计算陷阱）**：首部长度以 ==4 字节== 为单位，总长度以 ==1 字节== 为单位，片偏移以 ==8 字节== 为单位。"],
  "fields": [{"name": "TTL（生存时间）", "size_or_type": "8 位", "meaning": "每经过一个路由器减 1，为 0 时丢弃分组。"}],
  "pitfalls": ["片偏移必须是 8 字节的整数倍，除最后一片外每片数据长度必须能被 8 整除。"],
  "callouts": [{"style": "exam", "heading": "考法点拨｜分片计算", "content": "先算首部占用字节（默认 20 B），再算最大数据荷载向下取 8 的倍数。"}],
  "original_images": [{"file": "assets/ch04/4_1_p005_fig1.png", "caption": "IPv4 数据报首部格式", "source": "4-1 P5", "after": "fields"}],
  "exercises": []
}
```

### `Exercise` 与 `ExerciseRef` 结构

**`Exercise`**（`kp.exercises` / `sec.exercises` / 可选 `chapter.mock_exercises`）：

| 字段名 | 类型 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| `id` / `number` / `type` | `str` | 推荐 | 唯一锚点（如 `"ex-ch04-01"`）、展示题号、题型（**必标原题/模拟题身份**，如 `"【原题·题库】单选题"`、`"【模拟题·加强理解】多选题"`） |
| `syllabus_named` | `bool` | 可选 | 大纲点名 PPT 原题置 `true`（渲染 `★ 大纲点名`） |
| `ppt_source` / `source_slides` | `str` / `list[int]` | 可选 | 原 PPT 来源与真实页码（如 `"L4-2 P6"` 与 `[6]`），或模拟题的精确考点定位（如 `"考点定位 4.3.3（见本节上方）"` / `"考点定位 第6章 6.3.2"`） |
| `related_kp` | `str \| list[str]` | 章末题必填 | `chapter.mock_exercises` 中每题填 `kp_id`（支持跨章引用，如书末全真模拟卷关联前章考点）自动生成 PDF/网页双向快跳（`关联 X.X.X` ↔ `对应模拟练习`） |
| `exam_level` | `str` | 可选 | `""` / `"core"` / `"exam"` |
| `stem` / `answer` | `str` | **是** | 题干与参考答案（`ref_only: true` 时免填，改填 `title`/`number`） |
| `options` | `list[str]` | 可选 | 选择题选项；非选择题省略或 `[]` |
| `figures` | `list[dict]` | 可选 | `{"file", "caption"}`；**纯文字题强制 `[]`** |
| `ppt_explanation` / `explanation` | `str` | 二选一 | 原 PPT 讲解为主；无原解时写透 `explanation` 并设 `ai_supplemented: true` |
| `supplement_explanation` | `str` | 可选 | 补充原 PPT 跳步与易错点（渲染 `【补充解析】`） |
| `teacher_hint` / `origin` | `str` | 可选 | `teacher_hint` 展示讲师口述提示；`origin` 可选显式枚举（`ppt_original`/`bank_original`/`teacher_qa`/`mock_inline`/`mock_chapter`/`mock_exam`/`textbook_ref`） |

**`ExerciseRef`**（`kp.exercise_refs` / `sec.exercise_refs` / `chapter.exercise_refs`）：
支持纯字符串 `"习题 4-10（教材 P152）"` 或 `{"title": "必填题号/名称", "source": "教材 P152", "syllabus_note": "★ 大纲点名", "note": "可选定位提示"}`（严禁填臆测题干与答案）。

---

## 三、课程配置文件（`course_config.json`）

放置在工作区根目录或 `<meta-dir>/course_config.json`（不提供时用通用默认值）：

```json
{
  "course_name": "计算机网络",
  "subtitle": "精选配图 · 重点高亮 · 教练合一 StarNote 复习笔记",
  "author": "ppt-to-starnote-notes",
  "out_prefix": "计算机网络复习笔记",
  "appendix": {
    "title": "复习大纲专题（含页码索引与快跳）",
    "intro": "保留课程《复习大纲》正文逐条考点并自动标注本 PDF 精确页码与快速跳转。",
    "syllabus_outline": [
      {
        "chapter": "第 4 章 网络层",
        "items": [
          {
            "num": "1",
            "text": "**IPv4 首部格式与分片计算**：理解首部长度、总长度、片偏移单位差异",
            "targets": [{"ref": "4.1.1", "label": "4.1.1"}]
          }
        ]
      }
    ],
    "checklist": [],
    "comparisons": [
      {
        "title": "1. TCP 与 UDP 核心对比",
        "headers": ["比较维度", "TCP", "UDP"],
        "rows": [
          ["连接与可靠性", "**面向连接**，++可靠交付++", "**无连接**，尽最大努力交付"],
          ["首部开销", "20–60 字节", "固定 8 字节"]
        ]
      }
    ],
    "commands": [
      {
        "category": "连通性测试",
        "command": "ping -n <次数> -l <字节数> -t",
        "usage": "基于 ICMP 回送请求/回答测试连通性与 RTT（-n 次数，-l 载荷大小，-t 持续探测）"
      }
    ],
    "terms": [
      {
        "term": "MTU",
        "full_name": "Maximum Transmission Unit 最大传输单元",
        "meaning": "链路层帧数据载荷（即整个 IP 数据报）的最大长度，以太网标准为 1500 B"
      }
    ]
  }
}
```
- `appendix.syllabus_outline`：每条 `targets[].ref` 支持 `sec_id` 或 `kp_id`，`schema_validator.py --all` 会自动校验目标引用有效性，`doc_compiler.py` 两阶段自动替换为精确页码 `P.xx` 并生成 PDF 内跳与网页平滑锚点。
- `appendix.comparisons` / `commands` / `terms` 触发条件：**课程《复习大纲》带附录专题（横向归纳比较、主要命令、网络术语等）时必填**，必须完整展开写入对应字段（`comparisons`: `[{"title", "headers", "rows"}]`；`commands`: `[{"category", "command", "usage"}]` 或 `{"headers", "rows"}`；`terms`: `[{"term", "full_name", "meaning"}]`），严禁压缩进 `syllabus_outline` 末尾几行简略索引或留空；**仅当大纲本身无附录专题时才留空 `[]`**。
- `appendix.checklist` 默认留空 `[]`（仅用户明确要考前打卡表时填写）。
- 主 PDF 与网页版默认不生成脚本机械拼凑的冗余「全书精华汇总」，需要时传 `--with-global-summary`（注意：此开关与大纲自带的 `appendix` 专题相互独立）。
