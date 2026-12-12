# BUCT Master Template Specification (`template.pptx`)

All coordinates below were measured directly from rendered slides of
`resources/template.pptx` (16:9 widescreen).

## Canvas & Master Properties

| Property | Value |
| :--- | :--- |
| Slide Dimensions | `13.333" × 7.500"` (`33.87 cm × 19.05 cm`, 16:9) |
| Primary Brand Color | `#263F69` (BUCT Deep Navy, RGB `38, 63, 105`) |
| Accent Crimson (in master) | `#C00000` (used sparingly; softened to `#B83B3B` in content UI) |
| Background | `#FFFFFF` (Pure White) |
| Custom Branded Layouts | Indices `0`, `1`, `2`, `3` (Layouts `4–10` are default blank Office layouts; **do not use `4–10`**) |

> **Important**: Custom Layouts `0–3` store decorative branding directly on the
> slide layout (`slideLayout1–4.xml`) and intentionally contain **no body text
> placeholders** (only `SLIDE_NUMBER` `idx=12` on Layouts `0` and `2`). All
> content elements must be placed via explicit safe-zone coordinates.

---

## Layout Map & Exact Safe Zones

### Layout `0` — `标题幻灯片` (Cover Slide / 封面页)

Visual anatomy:
- Top accent rule: `y = 0.60"`, `x = 0.00" .. 10.89"` (`#263F69`)
- Top-right logo + dotted world map: `x = 10.76" .. 13.33"`, `y = 0.00" .. 1.48"`
- Center navy band (solid inner fill): `y = 2.37" .. 4.21"` (outer pinstripes `2.28" .. 4.30"`)
- Left circular BUCT emblem: `x = 0.01" .. 2.71"`, `y = 1.91" .. 4.67"`
- Bottom-left calligraphy motto (`宏德博学 化育天工`): `x = 0.12" .. 2.02"`, `y = 6.53" .. 7.37"`
- Bottom accent rule: `y = 6.90"`, `x = 2.12" .. 13.33"`

**Placement Safe Zones**:
- **Cover Title & Subtitle (White text inside navy band)**:
  `x = 3.10" .. 12.75"` (`w = 9.65"`), `y = 2.48" .. 4.10"` (`h = 1.62"`)
- **Course / Presenter Metadata (Dark navy/slate text on white)**:
  `x = 3.10" .. 12.60"` (`w = 9.50"`), `y = 4.65" .. 6.45"` (`h = 1.80"`)
- **Top-left Optional Tag (above band, below top rule)**:
  `x = 0.55" .. 9.80"`, `y = 0.85" .. 1.40"` (e.g., course code / semester badge)
- **Page Number**: Hide / leave empty on cover slide.

---

### Layout `1` — `节标题` (Section Divider / 章节过渡页)

Visual anatomy:
- Same top/bottom accent frame, top-right logo, and bottom-left motto as Layout `0`.
- Left circular white ring badge (navy outline):
  - Inner circle: `x = 1.57" .. 3.75"`, `y = 2.20" .. 4.38"`
  - Exact center: `cx = 2.66"`, `cy = 3.29"`, diameter `2.18"`
- Right-extending navy ribbon (solid inner fill): `x = 3.80" .. 13.33"`, `y = 2.37" .. 4.21"`

**Placement Safe Zones**:
- **Section Number (Inside white circle, centered `#263F69`)**:
  `x = 1.74" .. 3.58"` (`w = 1.84"`), `y = 2.45" .. 4.13"` (`h = 1.68"`)
- **Section Title & Subtitle (White text inside navy ribbon)**:
  `x = 4.20" .. 12.75"` (`w = 8.55"`), `y = 2.48" .. 4.10"` (`h = 1.62"`)
- **Optional Chapter Preview Bullets (Below ribbon on white)**:
  `x = 4.20" .. 12.60"` (`w = 8.40"`), `y = 4.68" .. 6.45"` (`h = 1.77"`)

---

### Layout `2` — `标题和内容` (Content Slide / 正文内容页)

Visual anatomy:
- Top-left navy trapezoid tab: `x = 0.00" .. 2.69"` (top) / `2.95"` (bottom), `y = 0.04" .. 0.59"`
  - Circular BUCT emblem occupies `x = 0.24" .. 0.85"` inside the tab.
- Full-width header divider line: `y = 0.61" .. 0.63"`, `x = 0.00" .. 13.33"`
- Center watermark: Very faint BUCT circular emblem (`95%` white wash), `x = 1.67" .. 11.66"`, `y = 0.93" .. 6.92"`.
- Bottom-left compact BUCT wordmark: `x = 0.08" .. 1.65"`, `y = 6.99" .. 7.45"`
- Bottom horizontal rule: `y = 7.21"`, `x = 1.78" .. 12.78"`

**Placement Safe Zones**:
- **Top-Left Navy Tab**: Keep **clean/blank** (no white text placed inside the blue tab; the BUCT emblem alone frames the header cleanly).
- **Slide Title (Navy bold text to the right of the tab, above top rule)**:
  `x = 3.15" .. 12.85"` (`w = 9.70"`), `y = 0.06" .. 0.58"` (`h = 0.52"`)
  - *Constraint*: Single line, ≤ 22 Chinese characters (18–21pt bold).
- **Optional Takeaway / Lead Strip (Right below top rule)**:
  `x = 0.55" .. 12.78"` (`w = 12.23"`), `y = 0.78" .. 1.24"` (`h = 0.46"`)
- **Main Content Body Safe Zone**:
  - Without lead strip: `x = 0.55" .. 12.78"` (`w = 12.23"`), `y = 0.88" .. 6.78"` (`h = 5.90"`)
  - With lead strip: `x = 0.55" .. 12.78"` (`w = 12.23"`), `y = 1.38" .. 6.78"` (`h = 5.40"`)
- **Optional Source / Footnote Strip**:
  `x = 0.55" .. 12.78"`, `y = 6.62" .. 6.90"` (shrink body bottom to `6.55"` when used)
- **Page Number (Right of bottom rule)**:
  `x = 12.80" .. 13.28"` (`w = 0.48"`), `y = 7.03" .. 7.39"` (`h = 0.36"`), centered `#263F69` bold `11pt`.
  (Clear or remove the default empty `idx=12` placeholder to prevent duplicate page numbers.)

---

### Layout `3` — `两栏内容` (Closing / Full-Band Banner Slide / 致谢封底页)

Visual anatomy:
- Same top/bottom frame, top-right logo, and bottom-left motto as Layout `0`.
- Full-width solid navy band (`x = 0.00" .. 13.33"`, inner solid `y = 2.38" .. 4.22"`) with **no left emblem**.

**Placement Safe Zones**:
- **Primary Banner Message (Centered white text inside navy band)**:
  `x = 1.00" .. 12.33"` (`w = 11.33"`), `y = 2.48" .. 4.12"` (`h = 1.64"`)
- **Contact / Closing Metadata (Centered dark slate text below band)**:
  `x = 2.00" .. 11.33"` (`w = 9.33"`), `y = 4.65" .. 6.40"` (`h = 1.75"`)
