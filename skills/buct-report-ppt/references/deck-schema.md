# Declarative Deck JSON Schema (`deck.json`)

`scripts/build_deck.py` compiles a UTF-8 JSON file into a BUCT `.pptx` deck,
enforcing `Microsoft YaHei` + `Arial` typography, strictly **even** font sizes,
uncropped figures, and concise `"Experiment → Conclusion"` discipline.

## Top-Level Structure

```json
{
  "meta": {
    "report_mode": "literature",
    "title": "文献汇报主标题",
    "author": "汇报人姓名",
    "date": "2026年12月",
    "show_slide_numbers": true,
    "number_format": "{num:02d}"
  },
  "slides": [
    { "type": "cover", "...": "..." },
    { "type": "paper_overview", "...": "..." },
    { "type": "background_problem", "...": "..." }
  ]
}
```

- `meta.report_mode`:
  - `"literature"` (default for paper/group-meeting reports): validator checks
    that Slide 2 is `paper_overview` and Slide 3 is `background_problem` (or
    covers background/scientific questions), and enforces strict conciseness.
  - `"general"`: flexible course/project/defense presentation mode (still
    enforces YaHei/Arial, even font sizes, and no-crop figures).

### Common Fields on Content Slides (Layout 2)

| Field | Required | Description |
| :--- | :--- | :--- |
| `type` | Yes | Archetype identifier (16 built-in types below) |
| `title` | Yes | Single-line slide title (`20 pt`, ≤22 Chinese chars); top-left blue tab stays blank by default |
| `takeaway` | Optional | 1-sentence core conclusion (`14 pt`) below header |
| `footnote` | Optional | Compact citation / DOI / source (`10 pt`) above bottom rule |
| `notes` | Optional | Detailed spoken script written into PowerPoint speaker notes (keeps slides clean!) |

> **Inline formatting**:
> - Wrap emphasis phrases in `**...**` for bold navy/accent text.
> - Chemical formulas & units (`CO2`, `H2O`, `CH4`, `Fe-N4`, `Fe1`, `Fe3O4`, `g-C3N4`, `Fe3+`, `SO4^2-`, `H2-D2`, `cm-1`, `m2 g-1`, `R2`) automatically render as native PowerPoint subscripts/superscripts (Arial + even pt). For custom variables/isotopes, use explicit `_{...}` / `^{...}` (e.g., `E_{a}`, `10^{-3}`, `^{13}C`).

---

## Core Literature Report Archetypes (Recommended Primary Set)

### 1. `cover` (Layout 0 — Slide 1)
```json
{
  "type": "cover",
  "tag": "课题组文献汇报 · 2026秋季",
  "title": "论文中文精炼标题（建议 ≤ 24 字）",
  "subtitle": "Original English Paper Title or Subtopic",
  "meta_items": [
    { "label": "汇 报 人", "value": "张三（化学工程学院）" },
    { "label": "论文期刊", "value": "Journal of the American Chemical Society, 2026" },
    { "label": "汇报日期", "value": "2026年12月" }
  ]
}
```

### 2. `paper_overview` (Layout 2 — **Mandatory Slide 2 in Literature Mode**)
Combines **paper bibliographic info screenshot** (NO redundant bibliographic text — the screenshot speaks for itself!), **complete intact Scheme / TOC**, and concise **Research Background & Core Scientific Questions** on a single pure-white slide.

- `layout`:
  - `"auto"` (default): inspects `scheme_image_path` aspect ratio.
    - Standard/multi-part Scheme (`aspect <= 1.85`): **Left (~54%)** full-height intact Scheme | **Right (~46%)** top paper header screenshot + bottom Research Background & Scientific Questions.
    - Wide horizontal Scheme (`aspect > 1.85`): **Top (~40%)** left paper header screenshot + right Research Background & Scientific Questions | **Bottom (~60%)** full-width intact Scheme.
  - Explicit `"left_scheme"` or `"bottom_scheme"` also supported.

```json
{
  "type": "paper_overview",
  "section_tag": "背景与方案",
  "title": "研究背景、科学问题与整体方案 (Scheme)",
  "header_image_path": "assets/paper_header.png",
  "scheme_image_path": "assets/scheme_1.png",
  "scheme_caption": "Scheme 1：整体设计思路与作用机制（完整原图）",
  "background_title": "研究背景",
  "background_points": [
    "**现状痛点**：传统诊疗探针肿瘤靶向性弱、扩散清除快",
    "**非共价短板**：原位自组装依赖单体浓度，易发生解聚失活"
  ],
  "questions_title": "核心科学问题",
  "questions": [
    { "num": "Q1", "question": "如何将酶响应自组装与邻近共价标记协同，构建稳定网状支架？" },
    { "num": "Q2", "question": "模块化功能替换能否同时提升肿瘤长效成像与免疫治疗效果？" }
  ]
}
```

### 3. `background_problem` (Layout 2 — Optional Standalone Background Slide)
Presents concise **Research Background** (left) paired with prominent **Scientific Questions** (right) — plus an optional compact **Work Strategy** footer strip.

```json
{
  "type": "background_problem",
  "section_tag": "研究背景",
  "title": "研究背景与核心科学问题",
  "background_title": "研究背景与现状局限",
  "background_points": [
    "**应用需求**：该反应为高附加值化学品合成的关键路线",
    "**现有瓶颈**：传统催化剂需高温高压，且副反应选择性高",
    "**机理盲区**：活性位点构效关系与决速步中间体尚不明确"
  ],
  "questions_title": "本文聚焦的科学问题",
  "questions": [
    {
      "num": "Q1",
      "question": "如何调控活性中心电子结构以降低关键键断裂能垒？"
    },
    {
      "num": "Q2",
      "question": "双位点协同如何抑制深度氧化副反应并保持长效稳定？"
    }
  ],
  "strategy_note": "**本文思路**：设计 Fe-N4 / 团簇界面结构，结合原位谱学与 DFT 揭示协同催化机制。"
}
```

### 4. `figure_full` (Layout 2 — **Primary Results Archetype: Intact Figure + Experiment → Conclusion**)
**Never crops or splits the figure.** Automatically preserves exact aspect ratio and displays concise structured `"实验 → 结论"` cards alongside or below the intact figure.

```json
{
  "type": "figure_full",
  "section_tag": "Fig. 1",
  "title": "Fig. 1：催化剂形貌结构与原子级分散表征",
  "image_path": "figures/fig1_full.png",
  "image_caption": "Fig. 1：催化剂原子级 STEM 形貌（a–b）、XRD/EDS（c–d）及 EXAFS 配位表征（e–f）",
  "layout": "auto",
  "image_ratio": 0.62,
  "panel_title": "实验与结论",
  "findings": [
    {
      "tag": "Fig. 1a-b",
      "experiment": "TEM & AC-HAADF-STEM",
      "conclusion": "活性组分呈单原子与 1.8 nm 团簇共存，无大颗粒团聚"
    },
    {
      "tag": "Fig. 1c-d",
      "experiment": "XRD & EDS Mapping",
      "conclusion": "载体晶型完整，Fe/N/C 元素在纳米尺度均匀分布"
    },
    {
      "tag": "Fig. 1e-f",
      "experiment": "XANES & EXAFS 拟合",
      "conclusion": "确认 Fe-N4 与 Fe-Fe 双配位结构，存在明显界面电子转移"
    }
  ]
}
```

- `layout`:
  - `"auto"` (default): inspects the actual image's aspect ratio (`width / height`). If `aspect > 1.55` (wide multi-panel figure), renders **`top`** (full-width intact figure on top, compact horizontal `实验 → 结论` cards along the bottom). Otherwise renders **`left`** (large intact figure on left, vertical `实验 → 结论` panel on right).
  - `"left"` / `"right"`: side-by-side intact figure (`image_ratio` default `0.62`, range `0.50–0.70`).
  - `"top"`: full-width intact figure on top (`image_ratio` controls vertical share, default `0.64`, range `0.52–0.72`) + 2–4 concise `实验 → 结论` cards across the bottom.
- `findings`: list of `{ "tag": "Fig. 1a", "experiment": "...", "conclusion": "..." }` (recommended **2–4 items** per figure slide; keep each `experiment` ≤ 18 chars and `conclusion` ≤ 30 chars!).

---

## General & Auxiliary Slide Archetypes

All archetypes below also strictly enforce `Microsoft YaHei` + `Arial` and **even** font sizes.

### 5. `toc` (Layout 2)
`{ "type": "toc", "section_tag": "目录", "title": "汇报目录", "items": [{ "num": "01", "title": "...", "desc": "..." }] }`

### 6. `section` (Layout 1)
`{ "type": "section", "num": "01", "label": "PART", "title": "章节标题", "subtitle": "English Subtitle", "preview": ["..."] }`

### 7. `cards` (Layout 2 — 2–4 vertical cards or `layout: "grid"` 2×2)
`{ "type": "cards", "section_tag": "...", "title": "...", "takeaway": "...", "cards": [{ "badge": "01", "title": "...", "accent": "navy|steel|teal|gold|crimson", "bullets": ["..."] }] }`

### 8. `two_column` (Layout 2 — Flexible left/right cards)
`{ "type": "two_column", "section_tag": "...", "title": "...", "ratio": 0.5, "left": { "title": "...", "bullets": [...] }, "right": { "title": "...", "bullets": [...] } }`

### 9. `comparison` (Layout 2 — Dimension-aligned contrast table)
`{ "type": "comparison", "section_tag": "...", "title": "...", "left_header": "...", "right_header": "...", "rows": [{ "dimension": "...", "left": "...", "right": "..." }] }`

### 10. `process_flow` (Layout 2 — 3–5 horizontal stage pipeline)
`{ "type": "process_flow", "section_tag": "...", "title": "...", "steps": [{ "num": "01", "title": "...", "desc": "...", "bullets": [...] }], "bottom_note": "..." }`

### 11. `timeline` (Layout 2 — Horizontal milestones)
`{ "type": "timeline", "section_tag": "...", "title": "...", "milestones": [{ "date": "...", "title": "...", "desc": "..." }] }`

### 12. `kpi_metrics` (Layout 2 — Highlight stat boxes + concise findings)
`{ "type": "kpi_metrics", "section_tag": "...", "title": "...", "metrics": [{ "value": "96.2%", "label": "目标产物选择性", "delta": "+18% vs. 参比", "accent": "teal" }], "insights_title": "实验结论", "insights": ["..."] }`

### 13. `table` (Layout 2 — Styled academic comparison table + brief conclusion)
`{ "type": "table", "section_tag": "...", "title": "...", "headers": [...], "rows": [[...]], "highlight_row": 3, "col_widths": [...], "summary_box": "..." }`

### 14. `figure_split` (Layout 2 — General intact figure + bullets)
Alias/complement to `figure_full` when using free-form bullet points instead of `{experiment, conclusion}` pairs (still strictly uncropped).

### 15. `summary` (Layout 2 — Core conclusions + takeaways/inspiration)
`{ "type": "summary", "section_tag": "总结", "title": "全文总结与课题启发", "conclusions_title": "核心结论", "conclusions": [...], "next_steps_title": "对本课题的启发", "next_steps": [...] }`

### 16. `ending` (Layout 3 — Closing / Q&A)
`{ "type": "ending", "title": "感 谢 聆 听  ·  敬 请 指 正", "subtitle": "Thank You for Your Attention  |  Q & A", "contact_lines": ["..."] }`
