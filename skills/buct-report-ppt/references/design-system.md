# BUCT Academic Presentation Design System

This guide defines the **pure-white minimalist academic visual language** built
for the Beijing University of Chemical Technology (`#263F69`) master template.

## 1. Pure-White Canvas & Color Discipline (严禁色块底板)

- **Zero Colored Background Blocks**: Do **NOT** place filled rectangles, shaded
  cards, tinted callout banners, colored badge pills, or shaded table cells
  behind text. All content rests directly on the template's white canvas.
- **Structural Separation via Lines & Typography Only**:
  - Use crisp thin vector lines (`1.0–1.5 pt` straight connectors, no fills) for
    horizontal heading underlines, column dividers, and **three-line academic
    tables (三线表)**.
  - Use restrained text colors for hierarchy:

| Token | Hex | Text / Line Role (No Background Fills!) |
| :--- | :--- | :--- |
| `navy` | `#263F69` | Primary brand color: slide titles, section headings, thick table rules, bold emphasis |
| `navy_dark` | `#1A2D4D` | High-contrast conclusions, primary lead-ins |
| `steel` | `#3B6EA5` | Secondary accent: experiment method tags (`Fig. 1a-b`), sub-headers, step labels |
| `border` | `#C7D3E3` | Subtle `1.0 pt` thin divider lines and hairline separators |
| `text_primary` | `#1E293B` | Main body text |
| `text_secondary` | `#475569` | Experiment descriptions, figure captions, metadata |
| `text_muted` | `#7B8CA3` | Footnotes, DOI, draft dashed placeholder borders |
| `crimson` | `#B83B3B` | Sparing text/line accent: scientific questions (`Q1`, `Q2`), critical bottlenecks |
| `teal` | `#2A7B76` | Positive metrics, verified conclusions, strategy/inspiration highlights |
| `gold` | `#C6862A` | Key highlights / secondary accents |
| `white` | `#FFFFFF` | Text placed directly on the master template's built-in navy bands |

## 2. Strict Typography Rules

1. **Font Family**:
   - **Chinese / East Asian (`a:ea`)**: `Microsoft YaHei` (`微软雅黑`)
   - **English / Numbers (`a:latin`, `a:cs`)**: `Arial`
2. **Font Sizes — Strictly Even Integers Only (`pt % 2 == 0`)**:
   Allowed scale: `10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 38, 54 pt`.
3. **Vertical Alignment — Top Aligned Only**:
   **Every** textbox sets `vertical_anchor = MSO_ANCHOR.TOP`.
4. **Line Spacing — Uniform 1.5×**:
   **Every** paragraph in textboxes sets `line_spacing = 1.5`.
5. **Chemical Formulas & Scientific Units (Native DrawingML Sub/Superscripts)**:
   - Automatic via `scripts/components/chem_format.py`: `CO2` → CO₂, `Fe-N4` → Fe-N₄,
     `Fe1` → Fe₁, `Fe3+` → Fe³⁺, `SO4^2-` → SO₄²⁻, `H2-D2` → H₂-D₂, `cm-1` → cm⁻¹,
     `m2 g-1` → m² g⁻¹, `R2` → R²; explicit `_{...}` / `^{...}` supported for
     variables like `E_{a}`, `T_{50}`, `10^{-3}`, `^{13}C`.
   - Uses native DrawingML `baseline` (`-25000` / `30000`) instead of Unicode
     sub/superscript glyphs so fonts stay 100% `Arial` + `Microsoft YaHei` with
     even point sizes. Non-chemical codes (`Fig. 1`, `Q1`, `ZSM-5`, `SBA-15`,
     `UiO-66`, DOIs, years) are automatically preserved verbatim.

| Role | Size (Even) | Weight | Color | Notes |
| :--- | :---: | :--- | :--- | :--- |
| Cover Main Title | `36 / 32 / 28 pt` | Bold | `#FFFFFF` | Top-aligned, visually positioned inside master band |
| Cover Subtitle | `16 pt` | Regular | `#DCE6F5` | Inside master band |
| Section Number (`01`) | `54 pt` | Bold | `#263F69` | Inside Layout 1 master white circle |
| Section Title | `32 pt` | Bold | `#FFFFFF` | Inside Layout 1 master navy ribbon |
| Content Slide Title | `20 pt` | Bold | `#263F69` | Single line to right of blank top-left tab (≤22 chars) |
| Lead Takeaway Line | `14 pt` | Reg/Bold | `#1A2D4D` | Pure text + bottom hairline (no shaded box) |
| Column / Section Header | `16 pt` / `14 pt` | Bold | `#263F69` / accent | Underlined with `1.5 pt` accent rule |
| Experiment Label (`实验`) | `12 pt` | Bold/Reg | `#3B6EA5` / `#475569` | Compact method name |
| Conclusion Text (`结论`) | `14 pt` (or `12 pt` compact) | Reg/Bold | `#1A2D4D` | Concrete result/finding |
| Body Bullet | `14 pt` (min `12 pt`) | Regular | `#1E293B` | `1.5×` line spacing, top-aligned |
| KPI Big Number | `38 pt` / `32 pt` | Bold | `#263F69` / accent | Pure typography + top accent rule |
| Three-Line Table | `12 pt` | Bold / Reg | `#263F69` / `#1E293B` | Transparent cells, navy top/mid/bottom rules only |
| Figure Caption / Page Num | `12 pt` | Reg / Bold | `#475569` / `#263F69` | Top-aligned |
| Footnote / DOI | `10 pt` | Regular | `#7B8CA3` | Bottom strip above footer rule |

## 3. Whole-Figure & "Experiment → Conclusion" Discipline

1. **Whole Figure Integrity (严禁切割 Figure)**:
   - Never crop or split paper subpanels (`a, b, c, d`).
   - Embed the complete image directly on the white canvas (`crop_* == 0`, exact
     aspect ratio, no backdrop fill box).
   - For wide figures (`aspect > 1.55`), `figure_full` (`layout: "auto"`) places
     the intact figure across the top and concise horizontal `实验 → 结论` entries
     below; otherwise it places the intact figure on the left (`62%` width) and
     the findings list on the right.
2. **Concise "Experiment → Conclusion" Text (拒绝长篇大论)**:
   - State only **what experiment was run** and **what conclusion was obtained**.
   - Keep bullets and findings concise (1–2 lines at `1.5×` spacing); put oral
     derivations and extended discussion in speaker notes (`notes`).
3. **Mandatory Literature Opening Flow**:
   - **Slide 1**: `cover`
   - **Slide 2**: `paper_overview` (**文献基本信息截图（不写多余文字介绍）+ 完整 Scheme + 研究背景与核心科学问题**同页呈现)
   - **Slides 3+**: Intact `figure_full` slides + brief `summary` + `ending`.

## 4. Anti-Patterns to Avoid

- Do **not** generate any solid/tinted color-block shapes behind text or tables.
- Do **not** use middle or bottom vertical alignment in textboxes (`MSO_ANCHOR.MIDDLE` / `BOTTOM`).
- Do **not** use line spacing other than `1.5` in textboxes.
- Do **not** split/crop figures or use non-even font sizes or fonts outside `Microsoft YaHei` / `Arial`.
- Do **not** put white text inside Layout 2's top-left blue trapezoid tab (keep it clean/blank).
- Do **not** write meta-filler captions like `"完整整图，未切割"` — figure captions must describe substantive scientific content.
