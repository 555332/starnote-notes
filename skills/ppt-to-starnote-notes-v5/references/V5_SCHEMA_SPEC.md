# StarNote v5 数据契约与 Schema 规范（`schema_version: 5`）

## 一、核心升级亮点（对比 v4）

1. **版本化显式契约**：章节 JSON 与 `course_config.json` 均携带 `"schema_version": 5`。
2. **有序多态内容块（`kp.blocks`）**：告别 v4 固定字段 + `after` 锚点拼接，文字、公式、代码、表格、原图、内联 SVG 图、随堂原题按教学讲述顺序线性排布，零错位。
3. **原生 LaTeX → 离线 MathML Core**：所有文本与 `formula` 块均支持行内 `$...$` 与块级 `$$...$$`，由原子词法器在强调解析前保护，彻底根绝 `++obj.val`、`ptr->cnt++`、`a==b`、`2**3`、`vector<int>` 误触发。
4. **演讲者备注一等公民（`teacher_notes`）**：原生 `.pptx` 抽取的讲师备注直接落位为 KP/Section 的 `teacher_notes` 洞察卡或习题 `teacher_hint`。
5. **显式枚举**：`exercise.origin` 区分原题/模拟题来源，`figure.kind` 区分无损媒体/矢量裁图/辅助图。
6. **无损 v4 自动迁移**：`starnote_v5.schema.migrate.migrate_v4_to_v5()` 可将任意 v4 章节 JSON 与 `course_config.json` 无损转为 v5（`compile` 亦自动兼容）。

---

## 二、显式枚举表

- **`exam_level`**：`""` | `"core"`（★ 考纲核心重点）| `"exam"`（考纲考点）
- **`exercise.origin`**：
  - 原题组：`"ppt_original"`（【原题·PPT】）、`"bank_original"`（【原题·题库】）、`"teacher_qa"`（【原题·老师问答】）
  - 模拟题组：`"mock_inline"`（【模拟题·加强理解】）、`"mock_chapter"`（【模拟题·章末巩固】）、`"mock_exam"`（【模拟题·全真模拟卷】）
  - 自查引用：`"textbook_ref"`（`ref_only: true`）
- **`figure.kind`**：`"pptx_media"` | `"pdf_raster"` | `"pdf_vector_crop"` | `"svg_diagram"` | `"aux_image"`（`caption` 须含 `"非原图"`）| `"slide_fallback"`
- **`callout.style`**：`"exam"` | `"tip"` | `"warn"` | `"note"` | `"teacher"`

---

## 三、有序多态内容块（`kp.blocks`）

每个元素为含 `"type"` 的对象，支持 14 种块：

| `type` | 必填/核心字段 | 说明 |
| :--- | :--- | :--- |
| `definition` | `content: str \| list[str]` | 首段导语 / 核心定义（大白话先导） |
| `mechanism` | `content: str \| list[str]`, `title?: str` | 原理与要点 |
| `steps` | `items: list[str \| {title, desc}]`, `title?: str` | 编号执行流程 |
| `formula` | `items: list[str]`, `title?: str` | 公式列表（支持 `$...$` / `$$...$$` LaTeX） |
| `code` | `code: str`, `title?: str`, `language?: str`, `notes?: str` | 代码块（支持 `[[RED]]...[[/RED]]` 实验必填高亮） |
| `fields` | `items: list[{name, size_or_type, meaning}]`, `title?: str` | 协议/结构字段表 |
| `table` | `headers: list[str]`, `rows: list[list[str]]`, `title?: str` | 通用对比/汇总表 |
| `example` | `content: str \| list[str]`, `title?: str` | 叙述型案例说明 |
| `pitfall` | `items: list[str]`, `title?: str` | 高频易错避坑提醒 |
| `callout` | `style`, `content: str \| list[str]`, `heading?: str` | 考法/讲师点拨卡片 |
| `figure` | `kind`, `file`, `caption`, `source?: str`, `layout?: "inline"\|"full"` | 本地精选原图/矢量裁图（连续 inline 图自动双列并排） |
| `svg_diagram` | `caption`, `spec: {kind, ...}` | 声明式矢量辅助图（`card_grid` / `flow` / `compare_table` / `architecture` / `timeline`） |
| `exercise` | `exercise: Exercise` | 就地随堂原题/例题 |
| `exercise_ref` | `refs: list[str \| {title, source, syllabus_note, note}]` | 大纲点名教材自查题（严禁臆造题干） |

---

## 四、最小 v5 章节 JSON 示例

```json
{
  "schema_version": 5,
  "chapter_num": 1,
  "chapter_title": "算法复杂度与递推分析",
  "ppt_range": "L01 P1-P18",
  "sections": [
    {
      "sec_id": "1.1",
      "sec_title": "渐近复杂度与主定理",
      "exam_level": "core",
      "knowledge_points": [
        {
          "kp_id": "1.1.1",
          "kp_title": "主定理（Master Theorem）",
          "ppt_source": "L01 P5-P9",
          "source_slides": [5, 6, 7, 8, 9],
          "exam_level": "core",
          "teacher_notes": ["讲师备注强调：期末必考 Case 2 带 log 因子情形。"],
          "blocks": [
            {"type": "definition", "content": "**主定理**用于直接求解分治递推式 $T(n) = a T(n/b) + f(n)$ 的渐近上界，++省去反复展开递推树++。"},
            {"type": "formula", "items": ["$$T(n) = a T\\left(\\frac{n}{b}\\right) + f(n), \\quad a \\ge 1, b > 1$$", "临界指数：$c_{\\text{crit}} = \\log_b a$"]},
            {
              "type": "svg_diagram",
              "caption": "主定理三种情形速判流程（非原图）",
              "spec": {
                "kind": "flow",
                "title": "主定理三情形快速判定",
                "direction": "horizontal",
                "nodes": [
                  {"label": "算临界值", "desc": "计算 n^(log_b a)"},
                  {"label": "比大小", "desc": "对比 f(n) 与临界值"},
                  {"label": "写结论", "desc": "大者主导，相等乘 log n"}
                ]
              }
            }
          ]
        }
      ],
      "exercises": []
    }
  ],
  "terms": [],
  "formulas": [],
  "comparisons": [],
  "uncertainties": [],
  "mock_exercises": []
}
```
