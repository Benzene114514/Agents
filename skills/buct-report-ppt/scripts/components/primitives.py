"""Pure-white minimalist drawing primitives (ZERO colored background blocks).

Strict guarantees:
- Zero solid-fill shapes/cards/badges behind text (pure vector hairlines only).
- All textboxes top-aligned (MSO_ANCHOR.TOP) with 1.5x line spacing.
- Microsoft YaHei + Arial typography with strictly even integer font sizes.
- Uncropped aspect-ratio-preserving figures (crop_* == 0).
- Classic three-line academic tables (三线表) with transparent cells.
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional, Sequence, Tuple

from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from .theme import (
    COLORS,
    REQUIRED_LINE_SPACING,
    ZONES,
    add_chem_runs,
    add_rich_runs,
    configure_text_frame,
    disable_shadow,
    enforce_even_pt,
    resolve_accent,
    set_line_spacing,
    set_run_font,
)


def strip_slide_placeholders(slide) -> None:
    """Remove unused default placeholders (like ghost slide-number boxes)."""
    for ph in list(slide.placeholders):
        el = ph._element
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def set_speaker_notes(slide, notes_text: Optional[str]) -> None:
    """Write optional presenter notes into the slide's speaker notes pane."""
    if not notes_text:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = notes_text


def resolve_image_path(image_path: Optional[str], base_dir: Optional[Path] = None) -> Optional[Path]:
    """Resolve an image path relative to base_dir if needed."""
    if not image_path:
        return None
    cand = Path(image_path)
    if not cand.is_absolute() and base_dir is not None:
        cand = base_dir / cand
    return cand if cand.exists() and cand.is_file() else None


def probe_image_aspect(image_path: Optional[str], base_dir: Optional[Path] = None) -> Optional[float]:
    """Return width/height aspect ratio of an existing image, or None."""
    resolved = resolve_image_path(image_path, base_dir)
    if resolved is None:
        return None
    with Image.open(resolved) as im:
        iw, ih = im.size
    return (iw / ih) if ih > 0 else None


def add_hline(
    slide,
    x: float,
    y: float,
    w: float,
    color: RGBColor = COLORS["border"],
    width_pt: float = 1.0,
):
    """Add a crisp horizontal vector hairline (no fill block)."""
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y)
    )
    disable_shadow(conn)
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    return conn


def add_vline(
    slide,
    x: float,
    y: float,
    h: float,
    color: RGBColor = COLORS["border"],
    width_pt: float = 1.0,
):
    """Add a crisp vertical vector hairline (no fill block)."""
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x), Inches(y + h)
    )
    disable_shadow(conn)
    conn.line.color.rgb = color
    conn.line.width = Pt(width_pt)
    return conn


def add_outline_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    line_color: RGBColor = COLORS["border"],
    line_pt: float = 1.0,
    dashed: bool = False,
):
    """Add a strictly transparent (no-fill) outline frame (used only for draft figure placeholders)."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    disable_shadow(sh)
    sh.fill.background()
    sh.line.color.rgb = line_color
    sh.line.width = Pt(line_pt)
    if dashed:
        ln = sh._element.spPr.find(qn("a:ln"))
        if ln is not None:
            prstDash = OxmlElement("a:prstDash")
            prstDash.set("val", "dash")
            ln.append(prstDash)
    return sh


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str = "",
    size_pt: int = 14,
    color: RGBColor = COLORS["text_primary"],
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    margin_lr: float = 0.04,
    margin_tb: float = 0.02,
    rich: bool = False,
    bold_color: Optional[RGBColor] = None,
):
    """Add a positioned textbox enforcing TOP alignment, 1.5x line spacing, YaHei/Arial, even pt."""
    even_pt = enforce_even_pt(size_pt)
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    configure_text_frame(tf, margin_lr=margin_lr, margin_tb=margin_tb)
    lines = (text or "").split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        set_line_spacing(p, REQUIRED_LINE_SPACING)
        if rich:
            add_rich_runs(p, line, even_pt, color, bold_color=bold_color, base_bold=bold)
        else:
            add_chem_runs(p, line, even_pt, color, bold=bold)
    return tb


def add_rich_bullets(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    bullets: Sequence[str],
    size_pt: int = 14,
    color: RGBColor = COLORS["text_primary"],
    bullet_char: str = "▪",
    bullet_color: RGBColor = COLORS["navy"],
    bold_color: Optional[RGBColor] = None,
    space_after_pt: float = 4.0,
):
    """Render top-aligned, 1.5x-spaced bullets supporting inline **bold** lead-ins."""
    even_pt = enforce_even_pt(size_pt)
    bullet_pt = max(10, even_pt - 2) if even_pt >= 14 else even_pt

    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    configure_text_frame(tf, margin_lr=0.04, margin_tb=0.02)

    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        set_line_spacing(p, REQUIRED_LINE_SPACING)
        if idx < len(bullets) - 1 and space_after_pt > 0:
            p.space_after = Pt(space_after_pt)

        if bullet_char:
            rb = p.add_run()
            rb.text = f"{bullet_char}  "
            set_run_font(rb, bullet_pt, bullet_color, bold=True)

        add_rich_runs(p, item, even_pt, color, bold_color=bold_color or bullet_color)
    return tb


def add_content_chrome(
    slide,
    section_tag: str = "",
    title: str = "",
    takeaway: str = "",
    footnote: str = "",
    slide_num: Optional[int] = None,
    number_format: str = "{num:02d}",
    show_slide_numbers: bool = True,
    show_header_tag: bool = False,
) -> Tuple[float, float]:
    """Populate Layout 2 slide title, optional takeaway line, footnote, and page number.

    Top-left BUCT navy trapezoid tab stays clean/blank by default (no white text).
    All textboxes strictly use TOP alignment, 1.5x spacing, YaHei/Arial, even point sizes.
    Returns (body_top, body_bottom) in inches.
    """
    strip_slide_placeholders(slide)

    # 1. Top-left BUCT navy trapezoid tab kept clean/blank by default
    if show_header_tag and section_tag:
        tx, ty, tw, th = ZONES["header_tag"]
        add_textbox(
            slide,
            tx,
            ty,
            tw,
            th,
            text=section_tag,
            size_pt=12,
            color=COLORS["white"],
            bold=True,
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.0,
        )

    # 2. Main slide title to the right of the angled tab (20 pt bold, navy)
    if title:
        hx, hy, hw, hh = ZONES["header_title"]
        add_textbox(
            slide,
            hx,
            hy,
            hw,
            hh,
            text=title,
            size_pt=20,
            color=COLORS["navy"],
            bold=True,
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.0,
        )

    # 3. Optional takeaway line (pure text + crisp left accent line & bottom hairline, NO color block!)
    body_top = ZONES["body_top_default"]
    if takeaway:
        kx, ky, kw, kh = ZONES["takeaway"]
        add_vline(slide, kx, ky + 0.04, kh - 0.08, color=COLORS["navy"], width_pt=2.5)
        add_textbox(
            slide,
            kx + 0.14,
            ky + 0.02,
            kw - 0.16,
            kh,
            text=takeaway,
            size_pt=14,
            color=COLORS["navy_dark"],
            bold=False,
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.0,
            rich=True,
            bold_color=COLORS["navy"],
        )
        add_hline(slide, kx, ky + kh + 0.04, kw, color=COLORS["border"], width_pt=0.75)
        body_top = ZONES["body_top_after_takeaway"]

    # 4. Optional footnote / DOI strip above footer rule (10 pt)
    body_bottom = ZONES["body_bottom_default"]
    if footnote:
        fx, fy, fw, fh = ZONES["footnote"]
        add_textbox(
            slide,
            fx,
            fy,
            fw,
            fh,
            text=footnote,
            size_pt=10,
            color=COLORS["text_muted"],
            bold=False,
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.0,
        )
        body_bottom = ZONES["body_bottom_with_footnote"]

    # 5. Clean page number right beside the end of the bottom rule (12 pt bold)
    if show_slide_numbers and slide_num is not None:
        px, py, pw, ph = ZONES["page_num"]
        label = number_format.format(num=slide_num)
        add_textbox(
            slide,
            px,
            py,
            pw,
            ph,
            text=label,
            size_pt=12,
            color=COLORS["navy"],
            bold=True,
            align=PP_ALIGN.CENTER,
            margin_lr=0.0,
            margin_tb=0.0,
        )

    return body_top, body_bottom


def add_section_column(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    bullets: Optional[Sequence[str]] = None,
    body_text: Optional[str] = None,
    prefix: Optional[str] = None,
    accent: str = "navy",
    header_size_pt: int = 16,
    body_size_pt: int = 14,
) -> None:
    """Render a clean pure-white content block structured with thin top/divider rules (NO color fill)."""
    fg = resolve_accent(accent)
    # Crisp top accent rule
    add_hline(slide, x, y, w, color=fg, width_pt=2.0)

    cur_y = y + 0.12
    # Heading line (optional bold typographic prefix + title in single top-aligned textbox)
    hdr_tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(0.42))
    htf = hdr_tb.text_frame
    configure_text_frame(htf, margin_lr=0.02, margin_tb=0.0)
    hp = htf.paragraphs[0]
    hp.alignment = PP_ALIGN.LEFT
    set_line_spacing(hp, REQUIRED_LINE_SPACING)
    hdr_pt = enforce_even_pt(header_size_pt)
    if prefix:
        rp = hp.add_run()
        rp.text = f"{prefix}  "
        set_run_font(rp, hdr_pt, fg, bold=True)
    add_chem_runs(hp, title, hdr_pt, COLORS["navy_dark"] if prefix else fg, bold=True)

    cur_y += 0.44
    add_hline(slide, x, cur_y, w, color=COLORS["border"], width_pt=0.75)
    cur_y += 0.14

    avail_h = max(0.4, (y + h) - cur_y - 0.04)
    if bullets:
        add_rich_bullets(
            slide,
            x,
            cur_y,
            w,
            avail_h,
            bullets=bullets,
            size_pt=enforce_even_pt(body_size_pt),
            color=COLORS["text_primary"],
            bullet_char="▪",
            bullet_color=fg,
            bold_color=COLORS["navy_dark"],
            space_after_pt=4.0,
        )
    elif body_text:
        add_textbox(
            slide,
            x,
            cur_y,
            w,
            avail_h,
            text=body_text,
            size_pt=enforce_even_pt(body_size_pt),
            color=COLORS["text_primary"],
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.02,
            rich=True,
            bold_color=fg,
        )


def add_finding_item(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    experiment: str,
    conclusion: str,
    tag: str = "",
    accent: str = "navy",
    compact: bool = False,
    show_bottom_rule: bool = True,
) -> None:
    """Render an atomic 'Experiment -> Conclusion' entry on pure white (NO color block)."""
    fg = resolve_accent(accent)
    # Crisp thin left accent line sized cleanly to text height (no fill, never protrudes)
    bar_h = min(max(0.45, h - 0.24), 1.05 if not compact else 0.92)
    add_vline(slide, x, y + 0.06, bar_h, color=fg, width_pt=2.0)

    inner_x = x + 0.14
    inner_w = max(0.5, w - 0.16)
    conc_pt = 12 if compact else 14

    tb = slide.shapes.add_textbox(Inches(inner_x), Inches(y), Inches(inner_w), Inches(max(0.4, h - 0.08)))
    tf = tb.text_frame
    configure_text_frame(tf, margin_lr=0.02, margin_tb=0.02)

    # Paragraph 1: [Tag] + Experiment method (12 pt)
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.LEFT
    set_line_spacing(p1, REQUIRED_LINE_SPACING)
    p1.space_after = Pt(2)
    if tag:
        rt = p1.add_run()
        rt.text = f"[{tag}]  "
        set_run_font(rt, 12, fg, bold=True)
    exp_label = experiment if experiment.startswith("实验") else f"实验：{experiment}"
    add_chem_runs(p1, exp_label, 12, COLORS["text_secondary"], bold=False)

    # Paragraph 2: -> Conclusion (14 pt or 12 pt compact)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    set_line_spacing(p2, REQUIRED_LINE_SPACING)
    ra = p2.add_run()
    ra.text = "→  "
    set_run_font(ra, conc_pt, fg, bold=True)
    add_rich_runs(p2, conclusion, conc_pt, COLORS["navy_dark"], bold_color=fg, base_bold=False)

    if show_bottom_rule:
        add_hline(slide, x, y + h - 0.04, w, color=COLORS["border"], width_pt=0.75)


def _set_cell_no_fill(cell) -> None:
    """Explicitly strip any shading/fill from a table cell for true three-line academic style."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:noFill"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    tcPr.append(OxmlElement("a:noFill"))


def _set_cell_edge(cell, edge: str, color_hex: Optional[str], width_emu: int = 12700) -> None:
    """Configure a single border edge ('lnL', 'lnR', 'lnT', 'lnB') on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn(f"a:{edge}"))
    if old is not None:
        tcPr.remove(old)
    ln = OxmlElement(f"a:{edge}")
    ln.set("w", str(width_emu))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    if color_hex:
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", color_hex)
        sf.append(clr)
        ln.append(sf)
    else:
        ln.append(OxmlElement("a:noFill"))
    tcPr.append(ln)


def add_styled_table(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    highlight_row: Optional[int] = None,
    font_size_pt: int = 12,
) -> None:
    """Render a classic three-line academic table (三线表): NO cell color fills, crisp navy rules."""
    even_pt = enforce_even_pt(font_size_pt)
    n_rows = len(rows) + 1
    n_cols = len(headers)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = shape.table

    # Disable built-in Office table banding/header shading
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        for attr in ("firstRow", "bandRow", "lastRow", "bandCol", "firstCol", "lastCol"):
            tblPr.set(attr, "0")
        style_id = tblPr.find(qn("a:tableStyleId"))
        if style_id is not None:
            tblPr.remove(style_id)

    if col_widths and len(col_widths) == n_cols:
        total = sum(col_widths)
        widths = [w * (cw / total) for cw in col_widths]
    else:
        widths = [w / n_cols] * n_cols
    for ci, cw in enumerate(widths):
        tbl.columns[ci].width = Inches(cw)

    # Header row: thick top navy rule (1.5 pt) + crisp mid navy rule (1.0 pt), NO fill
    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        _set_cell_no_fill(cell)
        cell.vertical_anchor = MSO_ANCHOR.TOP
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.08)
        cell.margin_bottom = Inches(0.06)
        _set_cell_edge(cell, "lnT", "263F69", width_emu=19050)   # 1.5 pt top rule
        _set_cell_edge(cell, "lnB", "263F69", width_emu=12700)   # 1.0 pt mid rule
        _set_cell_edge(cell, "lnL", None)
        _set_cell_edge(cell, "lnR", None)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        set_line_spacing(p, REQUIRED_LINE_SPACING)
        add_chem_runs(p, str(htext), even_pt, COLORS["navy"], bold=True)

    # Data rows: transparent cells, thick bottom navy rule on last row only
    last_ri = len(rows) - 1
    for ri, row in enumerate(rows):
        is_hl = highlight_row is not None and ri == highlight_row
        is_last = ri == last_ri
        for ci in range(n_cols):
            val = str(row[ci]) if ci < len(row) else ""
            cell = tbl.cell(ri + 1, ci)
            _set_cell_no_fill(cell)
            cell.vertical_anchor = MSO_ANCHOR.TOP
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.08)
            cell.margin_bottom = Inches(0.06)
            _set_cell_edge(cell, "lnT", None)
            _set_cell_edge(cell, "lnB", "263F69" if is_last else None, width_emu=19050)
            _set_cell_edge(cell, "lnL", None)
            _set_cell_edge(cell, "lnR", None)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            set_line_spacing(p, REQUIRED_LINE_SPACING)
            add_chem_runs(
                p,
                val,
                even_pt,
                COLORS["navy"] if is_hl else COLORS["text_primary"],
                bold=(is_hl or ci == 0),
            )


def add_image_fit(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    image_path: Optional[str],
    base_dir: Optional[Path] = None,
    placeholder_label: str = "待插入完整原图（严禁切割）",
    pad: float = 0.04,
) -> None:
    """Embed a COMPLETE image preserving aspect ratio with ZERO cropping and NO backdrop fill."""
    resolved = resolve_image_path(image_path, base_dir)

    if resolved is None:
        # Pure no-fill dashed wireframe outline during drafting
        add_outline_box(slide, x, y, w, h, line_color=COLORS["text_muted"], line_pt=1.0, dashed=True)
        hint = f"[ 完整原图占位框 · 不切割 ]\n{placeholder_label}"
        if image_path:
            hint += f"\n(未找到文件: {image_path})"
        # Visually position top-aligned placeholder hint comfortably inside frame
        hint_y = y + max(0.12, (h - 0.72) / 2.0)
        add_textbox(
            slide,
            x + 0.16,
            hint_y,
            max(0.4, w - 0.32),
            max(0.4, h - (hint_y - y) - 0.08),
            text=hint,
            size_pt=12,
            color=COLORS["text_muted"],
            bold=False,
            align=PP_ALIGN.CENTER,
        )
        return

    with Image.open(resolved) as im:
        iw, ih = im.size

    box_w = max(0.2, w - 2 * pad)
    box_h = max(0.2, h - 2 * pad)
    scale = min(box_w / iw, box_h / ih)
    disp_w = iw * scale
    disp_h = ih * scale
    img_x = x + (w - disp_w) / 2.0
    img_y = y + (h - disp_h) / 2.0
    pic = slide.shapes.add_picture(str(resolved), Inches(img_x), Inches(img_y), width=Inches(disp_w), height=Inches(disp_h))
    # Explicitly guarantee zero cropping
    pic.crop_left = 0.0
    pic.crop_right = 0.0
    pic.crop_top = 0.0
    pic.crop_bottom = 0.0
