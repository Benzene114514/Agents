"""Slide archetype renderers mapped cleanly to BUCT master layouts 0–3.

Strict compliance:
- Pure white canvas — ZERO colored background blocks / tinted panels / filled badges.
- All textboxes top-aligned (MSO_ANCHOR.TOP) with uniform 1.5x line spacing.
- Microsoft YaHei (EA) + Arial (Latin) with strictly even integer point sizes.
- Intact uncropped figures (paper_overview, figure_full, figure_split).
- Concise "Experiment -> Conclusion" entries.
"""

from __future__ import annotations

from typing import Any, Callable, Dict

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from .primitives import (
    add_content_chrome,
    add_finding_item,
    add_hline,
    add_image_fit,
    add_rich_bullets,
    add_section_column,
    add_styled_table,
    add_textbox,
    add_vline,
    probe_image_aspect,
    set_speaker_notes,
    strip_slide_placeholders,
)
from .theme import (
    COLORS,
    LAYOUT_IDX,
    REQUIRED_LINE_SPACING,
    ZONES,
    add_chem_runs,
    add_rich_runs,
    configure_text_frame,
    resolve_accent,
    set_line_spacing,
    set_run_font,
    visual_char_len,
)


def _new_slide(prs, layout_key: str):
    return prs.slides.add_slide(prs.slide_layouts[LAYOUT_IDX[layout_key]])


def render_cover(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 0: BUCT Cover Slide (emblem + master navy band + metadata, no added color blocks)."""
    slide = _new_slide(prs, "cover")
    strip_slide_placeholders(slide)

    tag = spec.get("tag", "")
    if tag:
        tx, ty, tw, th = ZONES["cover_tag"]
        add_vline(slide, tx, ty + 0.05, 0.24, color=COLORS["navy"], width_pt=2.5)
        add_textbox(
            slide,
            tx + 0.14,
            ty,
            tw - 0.14,
            th,
            text=tag,
            size_pt=14,
            color=COLORS["steel"],
            bold=True,
            align=PP_ALIGN.LEFT,
        )

    title_text = spec.get("title", ctx.get("meta", {}).get("title", "文献汇报标题"))
    subtitle = spec.get("subtitle", "")
    title_vlen = visual_char_len(title_text)
    sub_vlen = visual_char_len(subtitle)

    # Smart even-pt scaling so Chinese main title + optional long English paper title stay strictly inside the navy band
    if title_vlen <= 15:
        title_sz = 36
    elif title_vlen <= 18:
        title_sz = 32
    elif title_vlen <= 23:
        title_sz = 28
    else:
        title_sz = 24

    sub_sz = 14 if sub_vlen > 42 else 16
    est_title_lines = 1 if (title_vlen * title_sz) <= (9.50 * 72.0 * 0.94) else 2
    est_sub_lines = 0 if not subtitle else (1 if (sub_vlen * sub_sz) <= (9.50 * 72.0 * 0.94) else 2)
    is_tall = (est_title_lines + est_sub_lines) >= 3
    bx, by, bw, bh = ZONES["cover_title_multiline"] if is_tall else ZONES["cover_title"]

    tb = slide.shapes.add_textbox(Inches(bx), Inches(by), Inches(bw), Inches(bh))
    tf = tb.text_frame
    configure_text_frame(tf, margin_lr=0.04, margin_tb=0.02)

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.LEFT
    set_line_spacing(p0, REQUIRED_LINE_SPACING)
    add_chem_runs(p0, title_text, title_sz, COLORS["white"], bold=True)

    if subtitle:
        p1 = tf.add_paragraph()
        p1.alignment = PP_ALIGN.LEFT
        p1.space_before = Pt(4)
        set_line_spacing(p1, REQUIRED_LINE_SPACING)
        add_chem_runs(p1, subtitle, sub_sz, COLORS["ice_deep"], bold=False)

    meta_items = spec.get("meta_items", [])
    if meta_items:
        mx, my, mw, mh = ZONES["cover_meta"]
        mtb = slide.shapes.add_textbox(Inches(mx), Inches(my), Inches(mw), Inches(mh))
        mtf = mtb.text_frame
        configure_text_frame(mtf, margin_lr=0.04, margin_tb=0.02)
        for idx, item in enumerate(meta_items):
            p = mtf.paragraphs[0] if idx == 0 else mtf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            p.space_after = Pt(2)
            set_line_spacing(p, REQUIRED_LINE_SPACING)
            label = item.get("label", "")
            value = item.get("value", "")
            if label:
                rl = p.add_run()
                rl.text = f"{label}： "
                set_run_font(rl, 14, COLORS["navy"], bold=True)
            rv = p.add_run()
            rv.text = value
            set_run_font(rv, 14, COLORS["text_primary"], bold=False)

    set_speaker_notes(slide, spec.get("notes"))


def render_paper_overview(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Mandatory Page 2 in Literature Mode.

    Combines Paper Header Screenshot (no redundant biblio prose!) + Intact Scheme
    + Research Background & Core Scientific Questions on a single pure-white slide.

    Smart layout based on Scheme aspect ratio:
    - Standard/tall Scheme (aspect <= 1.80, e.g. multi-part JACS Scheme):
        Left (~55%): Full-height intact Scheme
        Right (~45%): Top = Paper Header Screenshot | Bottom = Background & Scientific Questions
    - Wide Scheme (aspect > 1.80):
        Top (~38%): Left = Paper Header Screenshot | Right = Background & Scientific Questions
        Bottom (~62%): Full-width intact Scheme
    """
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", "背景与方案"),
        title=spec.get("title", "研究背景、科学问题与整体方案 (Scheme)"),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top

    header_img = spec.get("header_image_path")
    scheme_img = spec.get("scheme_image_path", spec.get("image_path"))
    scheme_cap = spec.get("scheme_caption", "")
    bg_points = spec.get("background_points", [])
    questions = spec.get("questions", [])
    has_bg_panel = bool(bg_points or questions)

    layout_mode = str(spec.get("layout", "auto")).lower()
    if layout_mode == "auto":
        s_aspect = probe_image_aspect(scheme_img, ctx.get("base_dir"))
        layout_mode = "bottom_scheme" if (s_aspect is not None and s_aspect > 1.85) else "left_scheme"

    def _render_bg_questions_panel(px: float, py: float, pw: float, ph: float) -> None:
        """Render concise Research Background + Core Scientific Questions (no color blocks)."""
        cur_y = py
        bottom_y = py + ph

        if bg_points:
            add_hline(slide, px, cur_y, pw, color=COLORS["navy"], width_pt=1.75)
            cur_y += 0.08
            add_textbox(
                slide, px, cur_y, pw, 0.34,
                text=spec.get("background_title", "研究背景"),
                size_pt=14, color=COLORS["navy"], bold=True, margin_lr=0.0, margin_tb=0.0,
            )
            cur_y += 0.34
            bg_h = (bottom_y - cur_y) * (0.52 if questions else 1.0)
            add_rich_bullets(
                slide, px, cur_y, pw, max(0.5, bg_h - 0.06),
                bullets=bg_points,
                size_pt=12,
                color=COLORS["text_primary"],
                bullet_char="▪",
                bullet_color=COLORS["navy"],
                bold_color=COLORS["navy_dark"],
                space_after_pt=2.0,
            )
            cur_y += bg_h

        if questions:
            if bg_points:
                add_hline(slide, px, cur_y - 0.04, pw, color=COLORS["border"], width_pt=0.75)
                cur_y += 0.08
            add_hline(slide, px, cur_y, pw, color=COLORS["crimson"], width_pt=1.75)
            cur_y += 0.08
            add_textbox(
                slide, px, cur_y, pw, 0.34,
                text=spec.get("questions_title", "核心科学问题"),
                size_pt=14, color=COLORS["crimson"], bold=True, margin_lr=0.0, margin_tb=0.0,
            )
            cur_y += 0.36
            q_avail = max(0.5, bottom_y - cur_y)
            q_gap = 0.08
            n = len(questions)
            qh = (q_avail - q_gap * (n - 1)) / n
            for i, qitem in enumerate(questions):
                qy = cur_y + i * (qh + q_gap)
                if isinstance(qitem, str):
                    qnum, qtext = f"Q{i + 1}", qitem
                else:
                    qnum = str(qitem.get("num", f"Q{i + 1}"))
                    qtext = str(qitem.get("question", ""))
                bar_h = min(max(0.32, qh - 0.14), 0.72)
                add_vline(slide, px, qy + 0.04, bar_h, color=COLORS["crimson"], width_pt=2.0)
                qtb = slide.shapes.add_textbox(Inches(px + 0.12), Inches(qy), Inches(pw - 0.14), Inches(max(0.36, qh - 0.02)))
                qtf = qtb.text_frame
                configure_text_frame(qtf, margin_lr=0.02, margin_tb=0.0)
                qp = qtf.paragraphs[0]
                qp.alignment = PP_ALIGN.LEFT
                set_line_spacing(qp, REQUIRED_LINE_SPACING)
                rq = qp.add_run()
                rq.text = f"[{qnum}] "
                set_run_font(rq, 12, COLORS["crimson"], bold=True)
                add_rich_runs(qp, qtext, 12, COLORS["navy_dark"], bold_color=COLORS["crimson"])

    if layout_mode == "bottom_scheme":
        # Wide Scheme on bottom; Top split = Left: Header Screenshot | Right: Background & Questions
        top_ratio = min(0.46, max(0.30, float(spec.get("header_ratio", 0.40))))
        gap_y = 0.16
        top_h = (avail_h - gap_y) * top_ratio
        bot_h = avail_h - gap_y - top_h

        if has_bg_panel and (header_img is not None or "header_image_path" in spec):
            gap_x = 0.30
            hdr_w = (bw - gap_x) * 0.48
            bg_w = bw - gap_x - hdr_w
            add_image_fit(
                slide, bx, body_top, hdr_w, top_h,
                image_path=header_img, base_dir=ctx.get("base_dir"),
                placeholder_label="文献基本信息截图", pad=0.02,
            )
            add_vline(slide, bx + hdr_w + gap_x / 2.0, body_top + 0.04, top_h - 0.08, color=COLORS["border"], width_pt=0.75)
            _render_bg_questions_panel(bx + hdr_w + gap_x, body_top, bg_w, top_h)
        elif has_bg_panel:
            _render_bg_questions_panel(bx, body_top, bw, top_h)
        else:
            add_image_fit(
                slide, bx, body_top, bw, top_h,
                image_path=header_img, base_dir=ctx.get("base_dir"),
                placeholder_label="文献基本信息截图", pad=0.02,
            )

        add_hline(slide, bx, body_top + top_h + gap_y * 0.45, bw, color=COLORS["border"], width_pt=0.75)
        scheme_y = body_top + top_h + gap_y
        cap_h = 0.28 if scheme_cap else 0.0
        img_h = max(0.9, bot_h - cap_h - (0.04 if scheme_cap else 0.0))
        add_image_fit(
            slide, bx, scheme_y, bw, img_h,
            image_path=scheme_img, base_dir=ctx.get("base_dir"),
            placeholder_label=scheme_cap or "Scheme / TOC 完整原图", pad=0.03,
        )
        if scheme_cap:
            add_textbox(
                slide, bx, scheme_y + img_h + 0.04, bw, cap_h,
                text=scheme_cap, size_pt=12, color=COLORS["text_secondary"], align=PP_ALIGN.CENTER, margin_lr=0.0, margin_tb=0.0,
            )
    else:
        # Left: Full-height intact Scheme | Right: Top Paper Header Screenshot + Bottom Background & Questions
        gap_x = 0.34
        s_ratio = min(0.62, max(0.48, float(spec.get("scheme_ratio", 0.54))))
        left_w = (bw - gap_x) * s_ratio
        right_w = bw - gap_x - left_w
        right_x = bx + left_w + gap_x

        cap_h = 0.28 if scheme_cap else 0.0
        img_h = avail_h - cap_h - (0.04 if scheme_cap else 0.0)
        add_image_fit(
            slide, bx, body_top, left_w, img_h,
            image_path=scheme_img, base_dir=ctx.get("base_dir"),
            placeholder_label=scheme_cap or "Scheme / TOC 完整原图", pad=0.03,
        )
        if scheme_cap:
            add_textbox(
                slide, bx, body_top + img_h + 0.04, left_w, cap_h,
                text=scheme_cap, size_pt=12, color=COLORS["text_secondary"], align=PP_ALIGN.CENTER, margin_lr=0.0, margin_tb=0.0,
            )

        add_vline(slide, bx + left_w + gap_x / 2.0, body_top + 0.06, avail_h - 0.12, color=COLORS["border"], width_pt=0.75)

        has_header = (header_img is not None) or ("header_image_path" in spec)
        if has_header and has_bg_panel:
            h_ratio = min(0.42, max(0.28, float(spec.get("header_ratio", 0.36))))
            gap_y = 0.18
            hdr_h = (avail_h - gap_y) * h_ratio
            bg_h = avail_h - gap_y - hdr_h
            # Direct uncropped paper info screenshot (no redundant text intro needed!)
            add_image_fit(
                slide, right_x, body_top, right_w, hdr_h,
                image_path=header_img, base_dir=ctx.get("base_dir"),
                placeholder_label="文献基本信息截图", pad=0.02,
            )
            add_hline(slide, right_x, body_top + hdr_h + gap_y * 0.45, right_w, color=COLORS["border"], width_pt=0.75)
            _render_bg_questions_panel(right_x, body_top + hdr_h + gap_y, right_w, bg_h)
        elif has_bg_panel:
            _render_bg_questions_panel(right_x, body_top, right_w, avail_h)
        else:
            add_image_fit(
                slide, right_x, body_top, right_w, avail_h,
                image_path=header_img, base_dir=ctx.get("base_dir"),
                placeholder_label="文献基本信息截图", pad=0.02,
            )

    set_speaker_notes(slide, spec.get("notes"))


def render_background_problem(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Mandatory Page 3 in Literature Mode — Background & Scientific Questions (pure white)."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", "研究背景"),
        title=spec.get("title", "研究背景与核心科学问题"),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    strategy_note = spec.get("strategy_note", "")
    note_h = 0.56 if strategy_note else 0.0
    main_bottom = body_bottom - (note_h + 0.22 if strategy_note else 0.0)
    avail_h = main_bottom - body_top

    gap = 0.52
    left_w = (bw - gap) * 0.48
    right_w = bw - gap - left_w
    right_x = bx + left_w + gap

    # Left: Research Background & Bottlenecks
    add_section_column(
        slide,
        bx,
        body_top,
        left_w,
        avail_h,
        title=spec.get("background_title", "研究背景与现状局限"),
        bullets=spec.get("background_points", []),
        prefix="01",
        accent="navy",
        header_size_pt=16,
        body_size_pt=14,
    )

    # Center subtle vertical hairline separating background & scientific questions
    add_vline(slide, bx + left_w + gap / 2.0, body_top + 0.10, avail_h - 0.16, color=COLORS["border"], width_pt=0.75)

    # Right: Highlighted Scientific Questions (pure white + crisp crimson top/left lines)
    add_hline(slide, right_x, body_top, right_w, color=COLORS["crimson"], width_pt=2.0)
    cur_y = body_top + 0.12

    hdr_tb = slide.shapes.add_textbox(Inches(right_x), Inches(cur_y), Inches(right_w), Inches(0.42))
    htf = hdr_tb.text_frame
    configure_text_frame(htf, margin_lr=0.02, margin_tb=0.0)
    hp = htf.paragraphs[0]
    hp.alignment = PP_ALIGN.LEFT
    set_line_spacing(hp, REQUIRED_LINE_SPACING)
    rp = hp.add_run()
    rp.text = "02  "
    set_run_font(rp, 16, COLORS["crimson"], bold=True)
    rt = hp.add_run()
    rt.text = spec.get("questions_title", "本文聚焦的核心科学问题")
    set_run_font(rt, 16, COLORS["crimson"], bold=True)

    cur_y += 0.44
    add_hline(slide, right_x, cur_y, right_w, color=COLORS["border"], width_pt=0.75)
    cur_y += 0.18

    questions = spec.get("questions", [])
    if questions:
        q_avail_h = (body_top + avail_h) - cur_y - 0.08
        q_gap = 0.22
        n = len(questions)
        qh = min(1.55, (q_avail_h - q_gap * (n - 1)) / n)
        for i, qitem in enumerate(questions):
            qy = cur_y + i * (qh + q_gap)
            if isinstance(qitem, str):
                qnum, qtext = f"Q{i + 1}", qitem
            else:
                qnum = str(qitem.get("num", f"Q{i + 1}"))
                qtext = str(qitem.get("question", ""))

            qbar_h = min(max(0.45, qh - 0.26), 0.92)
            add_vline(slide, right_x, qy + 0.06, qbar_h, color=COLORS["crimson"], width_pt=2.25)
            qtb = slide.shapes.add_textbox(Inches(right_x + 0.16), Inches(qy), Inches(right_w - 0.18), Inches(qh - 0.08))
            qtf = qtb.text_frame
            configure_text_frame(qtf, margin_lr=0.02, margin_tb=0.02)
            qp = qtf.paragraphs[0]
            qp.alignment = PP_ALIGN.LEFT
            set_line_spacing(qp, REQUIRED_LINE_SPACING)
            rq = qp.add_run()
            rq.text = f"[{qnum}]  "
            set_run_font(rq, 14, COLORS["crimson"], bold=True)
            add_rich_runs(qp, qtext, 14, COLORS["navy_dark"], bold_color=COLORS["crimson"])

            if i < n - 1:
                add_hline(slide, right_x, qy + qh - 0.04, right_w, color=COLORS["border"], width_pt=0.5)

    if strategy_note:
        sy = body_bottom - note_h
        add_hline(slide, bx, sy - 0.08, bw, color=COLORS["border"], width_pt=0.75)
        add_vline(slide, bx, sy + 0.04, note_h - 0.08, color=COLORS["teal"], width_pt=2.5)
        add_textbox(
            slide,
            bx + 0.16,
            sy + 0.02,
            bw - 0.18,
            note_h,
            text=strategy_note,
            size_pt=14,
            color=COLORS["navy_dark"],
            align=PP_ALIGN.LEFT,
            margin_lr=0.02,
            margin_tb=0.0,
            rich=True,
            bold_color=COLORS["teal"],
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_figure_full(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Intact Whole-Figure Presentation + Pure-White 'Experiment -> Conclusion' Findings."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", "Fig."),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top

    img_path = spec.get("image_path")
    caption = spec.get("image_caption", "")
    layout_mode = str(spec.get("layout", "auto")).lower()
    if layout_mode == "auto":
        aspect = probe_image_aspect(img_path, ctx.get("base_dir"))
        layout_mode = "top" if (aspect is not None and aspect > 1.55) else "left"

    findings = spec.get("findings", [])
    bullets = spec.get("bullets", [])
    accents = ["navy", "steel", "teal", "gold"]

    if layout_mode == "top":
        ratio = min(0.68, max(0.50, float(spec.get("image_ratio", 0.60))))
        gap_y = 0.18
        cap_h = 0.28 if caption else 0.0
        img_area_h = (avail_h - gap_y) * ratio
        img_h = img_area_h - cap_h - (0.04 if caption else 0.0)

        add_image_fit(
            slide,
            bx,
            body_top,
            bw,
            img_h,
            image_path=img_path,
            base_dir=ctx.get("base_dir"),
            placeholder_label=caption or "完整宽幅 Figure 原图（严禁切割）",
            pad=0.04,
        )
        if caption:
            add_textbox(
                slide,
                bx,
                body_top + img_h + 0.04,
                bw,
                cap_h,
                text=caption,
                size_pt=12,
                color=COLORS["text_secondary"],
                align=PP_ALIGN.CENTER,
                margin_lr=0.0,
                margin_tb=0.0,
            )

        panel_y = body_top + img_area_h + gap_y
        add_hline(slide, bx, panel_y - gap_y * 0.45, bw, color=COLORS["border"], width_pt=0.75)
        panel_h = max(1.2, body_bottom - panel_y)
        if findings:
            n = len(findings)
            gap_x = 0.26
            fw = (bw - gap_x * (n - 1)) / n
            for i, f in enumerate(findings):
                add_finding_item(
                    slide,
                    bx + i * (fw + gap_x),
                    panel_y,
                    fw,
                    panel_h,
                    experiment=str(f.get("experiment", "")),
                    conclusion=str(f.get("conclusion", "")),
                    tag=str(f.get("tag", "")),
                    accent=f.get("accent", accents[i % len(accents)]),
                    compact=True,
                    show_bottom_rule=False,
                )
        elif bullets:
            add_section_column(
                slide,
                bx,
                panel_y,
                bw,
                panel_h,
                title=spec.get("panel_title", "实验与结论"),
                bullets=bullets,
                accent="navy",
                header_size_pt=14,
                body_size_pt=12,
            )
    else:
        gap_x = 0.34
        ratio = min(0.68, max(0.50, float(spec.get("image_ratio", 0.61))))
        img_w = (bw - gap_x) * ratio
        panel_w = bw - gap_x - img_w

        if layout_mode == "right":
            panel_x = bx
            img_x = bx + panel_w + gap_x
            div_x = bx + panel_w + gap_x / 2.0
        else:
            img_x = bx
            panel_x = bx + img_w + gap_x
            div_x = bx + img_w + gap_x / 2.0

        cap_h = 0.30 if caption else 0.0
        img_h = avail_h - cap_h - (0.04 if caption else 0.0)
        add_image_fit(
            slide,
            img_x,
            body_top,
            img_w,
            img_h,
            image_path=img_path,
            base_dir=ctx.get("base_dir"),
            placeholder_label=caption or "完整 Figure 原图（严禁切割）",
            pad=0.04,
        )
        if caption:
            add_textbox(
                slide,
                img_x,
                body_top + img_h + 0.04,
                img_w,
                cap_h,
                text=caption,
                size_pt=12,
                color=COLORS["text_secondary"],
                align=PP_ALIGN.CENTER,
                margin_lr=0.0,
                margin_tb=0.0,
            )

        # Subtle vertical hairline between intact figure and findings list
        add_vline(slide, div_x, body_top + 0.06, avail_h - 0.12, color=COLORS["border"], width_pt=0.75)

        if findings:
            add_hline(slide, panel_x, body_top, panel_w, color=COLORS["navy"], width_pt=2.0)
            add_textbox(
                slide,
                panel_x,
                body_top + 0.10,
                panel_w,
                0.38,
                text=spec.get("panel_title", "实验 → 结论"),
                size_pt=16,
                color=COLORS["navy"],
                bold=True,
                align=PP_ALIGN.LEFT,
                margin_lr=0.02,
                margin_tb=0.0,
            )
            add_hline(slide, panel_x, body_top + 0.50, panel_w, color=COLORS["border"], width_pt=0.75)

            list_y = body_top + 0.64
            list_h = body_bottom - list_y
            n = len(findings)
            gap_y = 0.16
            fh = min(1.68, (list_h - gap_y * (n - 1)) / n)
            compact = n >= 4
            for i, f in enumerate(findings):
                add_finding_item(
                    slide,
                    panel_x,
                    list_y + i * (fh + gap_y),
                    panel_w,
                    fh,
                    experiment=str(f.get("experiment", "")),
                    conclusion=str(f.get("conclusion", "")),
                    tag=str(f.get("tag", "")),
                    accent=f.get("accent", accents[i % len(accents)]),
                    compact=compact,
                    show_bottom_rule=(i < n - 1),
                )
        else:
            add_section_column(
                slide,
                panel_x,
                body_top,
                panel_w,
                avail_h,
                title=spec.get("panel_title", "实验与结论"),
                bullets=bullets,
                body_text=spec.get("body"),
                accent=spec.get("accent", "navy"),
                header_size_pt=16,
                body_size_pt=14,
            )

    set_speaker_notes(slide, spec.get("notes"))


def render_section(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 1: Section Divider (master white circle + master navy ribbon, top-aligned 1.5x)."""
    slide = _new_slide(prs, "section")
    strip_slide_placeholders(slide)

    nx, ny, nw, nh = ZONES["section_num"]
    ntb = slide.shapes.add_textbox(Inches(nx), Inches(ny), Inches(nw), Inches(nh))
    ntf = ntb.text_frame
    configure_text_frame(ntf, margin_lr=0.02, margin_tb=0.0)

    label = spec.get("label", "PART")
    if label:
        pl = ntf.paragraphs[0]
        pl.alignment = PP_ALIGN.CENTER
        set_line_spacing(pl, REQUIRED_LINE_SPACING)
        rl = pl.add_run()
        rl.text = label
        set_run_font(rl, 14, COLORS["steel"], bold=True)
        pn = ntf.add_paragraph()
    else:
        pn = ntf.paragraphs[0]

    pn.alignment = PP_ALIGN.CENTER
    set_line_spacing(pn, REQUIRED_LINE_SPACING)
    rn = pn.add_run()
    rn.text = str(spec.get("num", "01"))
    set_run_font(rn, 54, COLORS["navy"], bold=True)

    tx, ty, tw, th = ZONES["section_title"]
    ttb = slide.shapes.add_textbox(Inches(tx), Inches(ty), Inches(tw), Inches(th))
    ttf = ttb.text_frame
    configure_text_frame(ttf, margin_lr=0.04, margin_tb=0.0)

    pt = ttf.paragraphs[0]
    pt.alignment = PP_ALIGN.LEFT
    set_line_spacing(pt, REQUIRED_LINE_SPACING)
    add_chem_runs(pt, spec.get("title", "章节标题"), 32, COLORS["white"], bold=True)

    sub = spec.get("subtitle", "")
    if sub:
        ps = ttf.add_paragraph()
        ps.alignment = PP_ALIGN.LEFT
        ps.space_before = Pt(4)
        set_line_spacing(ps, REQUIRED_LINE_SPACING)
        add_chem_runs(ps, sub, 16, COLORS["ice_deep"], bold=False)

    preview = spec.get("preview", [])
    if preview:
        px, py, pw, ph = ZONES["section_preview"]
        add_rich_bullets(
            slide,
            px,
            py,
            pw,
            ph,
            bullets=preview,
            size_pt=14,
            color=COLORS["text_secondary"],
            bullet_char="▸",
            bullet_color=COLORS["steel"],
            bold_color=COLORS["navy"],
            space_after_pt=4.0,
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_toc(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white Table of Contents using crisp hairline-anchored chapter blocks."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", "目录"),
        title=spec.get("title", "汇报目录"),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    items = spec.get("items", [])
    if not items:
        set_speaker_notes(slide, spec.get("notes"))
        return

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    n = len(items)
    cols = 2 if n <= 4 else 3
    rows = (n + cols - 1) // cols
    gap_x = 0.56
    gap_y = 0.42
    tile_w = (bw - gap_x * (cols - 1)) / cols
    tile_h = min(2.20, (avail_h - gap_y * (rows - 1)) / rows)
    total_h = rows * tile_h + (rows - 1) * gap_y
    start_y = body_top + max(0.0, (avail_h - total_h) / 2.0)

    for idx, item in enumerate(items):
        r = idx // cols
        c = idx % cols
        x = bx + c * (tile_w + gap_x)
        y = start_y + r * (tile_h + gap_y)

        num_str = str(item.get("num", f"{idx + 1:02d}"))
        add_section_column(
            slide,
            x,
            y,
            tile_w,
            tile_h,
            title=item.get("title", ""),
            body_text=item.get("desc", ""),
            prefix=num_str,
            accent="navy",
            header_size_pt=18,
            body_size_pt=14,
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_cards(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: 2–4 pure-white hairline-anchored columns (or 2x2 grid), NO color blocks."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    cards = spec.get("cards", [])
    if not cards:
        set_speaker_notes(slide, spec.get("notes"))
        return

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    n = len(cards)
    use_grid = spec.get("layout") == "grid" or n > 4

    if use_grid:
        cols = 2
        rows = (n + 1) // 2
        gap_x, gap_y = 0.48, 0.30
        cw = (bw - gap_x * (cols - 1)) / cols
        ch = (avail_h - gap_y * (rows - 1)) / rows
        for i, card in enumerate(cards):
            r, c = divmod(i, cols)
            add_section_column(
                slide,
                bx + c * (cw + gap_x),
                body_top + r * (ch + gap_y),
                cw,
                ch,
                title=card.get("title", ""),
                bullets=card.get("bullets"),
                body_text=card.get("body"),
                prefix=card.get("badge"),
                accent=card.get("accent", "navy"),
                header_size_pt=16,
                body_size_pt=12,
            )
    else:
        gap = 0.42
        cw = (bw - gap * (n - 1)) / n
        body_sz = 14 if n <= 3 else 12
        for i, card in enumerate(cards):
            cx = bx + i * (cw + gap)
            add_section_column(
                slide,
                cx,
                body_top,
                cw,
                avail_h,
                title=card.get("title", ""),
                bullets=card.get("bullets"),
                body_text=card.get("body"),
                prefix=card.get("badge"),
                accent=card.get("accent", "navy"),
                header_size_pt=16 if n <= 3 else 14,
                body_size_pt=body_sz,
            )
            if i < n - 1:
                add_vline(slide, cx + cw + gap / 2.0, body_top + 0.14, avail_h - 0.24, color=COLORS["border"], width_pt=0.75)

    set_speaker_notes(slide, spec.get("notes"))


def render_two_column(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white two-column layout with center hairline divider."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    gap = 0.50
    ratio = min(0.68, max(0.32, float(spec.get("ratio", 0.50))))
    left_w = (bw - gap) * ratio
    right_w = bw - gap - left_w

    left = spec.get("left", {})
    right = spec.get("right", {})
    add_section_column(
        slide,
        bx,
        body_top,
        left_w,
        avail_h,
        title=left.get("title", ""),
        bullets=left.get("bullets"),
        body_text=left.get("body"),
        prefix=left.get("badge"),
        accent=left.get("accent", "navy"),
        header_size_pt=16,
        body_size_pt=14,
    )
    add_vline(slide, bx + left_w + gap / 2.0, body_top + 0.10, avail_h - 0.18, color=COLORS["border"], width_pt=0.75)
    add_section_column(
        slide,
        bx + left_w + gap,
        body_top,
        right_w,
        avail_h,
        title=right.get("title", ""),
        bullets=right.get("bullets"),
        body_text=right.get("body"),
        prefix=right.get("badge"),
        accent=right.get("accent", "steel"),
        header_size_pt=16,
        body_size_pt=14,
    )
    set_speaker_notes(slide, spec.get("notes"))


def render_comparison(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white dimension-aligned contrast matrix using crisp hairlines (NO color blocks)."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    rows = spec.get("rows", [])

    dim_w = 2.00
    gap = 0.28
    side_w = (bw - dim_w - 2 * gap) / 2.0
    left_x = bx + dim_w + gap
    right_x = left_x + side_w + gap

    left_fg = resolve_accent(spec.get("left_accent", "crimson"))
    right_fg = resolve_accent(spec.get("right_accent", "teal"))

    # Top thick rules + header titles (no filled header banners!)
    add_hline(slide, bx, body_top, dim_w, color=COLORS["navy"], width_pt=2.0)
    add_hline(slide, left_x, body_top, side_w, color=left_fg, width_pt=2.0)
    add_hline(slide, right_x, body_top, side_w, color=right_fg, width_pt=2.0)

    hdr_y = body_top + 0.10
    hdr_h = 0.40
    add_textbox(slide, bx, hdr_y, dim_w, hdr_h, text="对比维度", size_pt=14, color=COLORS["navy"], bold=True, align=PP_ALIGN.LEFT)
    add_textbox(slide, left_x, hdr_y, side_w, hdr_h, text=spec.get("left_header", "传统方案"), size_pt=14, color=left_fg, bold=True, align=PP_ALIGN.LEFT)
    add_textbox(slide, right_x, hdr_y, side_w, hdr_h, text=spec.get("right_header", "本文方案"), size_pt=14, color=right_fg, bold=True, align=PP_ALIGN.LEFT)

    mid_rule_y = hdr_y + hdr_h + 0.06
    add_hline(slide, bx, mid_rule_y, bw, color=COLORS["navy"], width_pt=1.0)

    if not rows:
        set_speaker_notes(slide, spec.get("notes"))
        return

    row_top = mid_rule_y + 0.14
    n = len(rows)
    row_gap = 0.14
    row_h = min(1.22, (body_bottom - row_top - row_gap * (n - 1)) / n)

    for i, row in enumerate(rows):
        ry = row_top + i * (row_h + row_gap)
        add_textbox(slide, bx, ry, dim_w, row_h - 0.08, text=row.get("dimension", ""), size_pt=14, color=COLORS["navy_dark"], bold=True, align=PP_ALIGN.LEFT)
        add_textbox(slide, left_x, ry, side_w, row_h - 0.08, text=row.get("left", ""), size_pt=14, color=COLORS["text_primary"], align=PP_ALIGN.LEFT, rich=True, bold_color=left_fg)
        add_textbox(slide, right_x, ry, side_w, row_h - 0.08, text=row.get("right", ""), size_pt=14, color=COLORS["text_primary"], align=PP_ALIGN.LEFT, rich=True, bold_color=right_fg)
        rule_c = COLORS["navy"] if i == n - 1 else COLORS["border"]
        rule_w = 1.5 if i == n - 1 else 0.75
        add_hline(slide, bx, ry + row_h - 0.04, bw, color=rule_c, width_pt=rule_w)

    set_speaker_notes(slide, spec.get("notes"))


def render_process_flow(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white horizontal stage flow connected by typographic arrows (NO color blocks)."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    steps = spec.get("steps", [])
    if not steps:
        set_speaker_notes(slide, spec.get("notes"))
        return

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    bottom_note = spec.get("bottom_note", "")
    note_h = 0.56 if bottom_note else 0.0
    flow_bottom = body_bottom - (note_h + 0.22 if bottom_note else 0.0)
    flow_h = flow_bottom - body_top

    n = len(steps)
    arrow_w = 0.36
    step_w = (bw - arrow_w * (n - 1)) / n

    stage_accents = ["navy", "steel", "navy", "teal", "steel"]
    for i, st in enumerate(steps):
        sx = bx + i * (step_w + arrow_w)
        fg = resolve_accent(st.get("accent", stage_accents[i % len(stage_accents)]))

        add_hline(slide, sx, body_top, step_w, color=fg, width_pt=2.5)
        add_textbox(
            slide, sx, body_top + 0.10, step_w, 0.30,
            text=f"STEP {st.get('num', f'{i + 1:02d}')}", size_pt=12, color=fg, bold=True, align=PP_ALIGN.LEFT, margin_lr=0.02, margin_tb=0.0,
        )
        add_textbox(
            slide, sx, body_top + 0.42, step_w, 0.42,
            text=st.get("title", ""), size_pt=16 if n <= 4 else 14, color=COLORS["navy_dark"], bold=True, align=PP_ALIGN.LEFT, margin_lr=0.02, margin_tb=0.0,
        )
        add_hline(slide, sx, body_top + 0.88, step_w, color=COLORS["border"], width_pt=0.75)

        body_y = body_top + 1.02
        body_h = max(1.0, flow_bottom - body_y)
        bullets = st.get("bullets")
        if bullets:
            add_rich_bullets(
                slide, sx, body_y, step_w, body_h,
                bullets=bullets, size_pt=12, bullet_color=fg, space_after_pt=4.0,
            )
        else:
            add_textbox(
                slide, sx, body_y, step_w, body_h,
                text=st.get("desc", ""), size_pt=14 if n <= 4 else 12, color=COLORS["text_primary"],
                align=PP_ALIGN.LEFT, rich=True, bold_color=fg,
            )

        if i < n - 1:
            add_textbox(
                slide, sx + step_w, body_top + 0.38, arrow_w, 0.44,
                text="→", size_pt=18, color=COLORS["steel"], bold=True, align=PP_ALIGN.CENTER, margin_lr=0.0, margin_tb=0.0,
            )

    if bottom_note:
        ny = body_bottom - note_h
        add_hline(slide, bx, ny - 0.08, bw, color=COLORS["border"], width_pt=0.75)
        add_vline(slide, bx, ny + 0.04, note_h - 0.08, color=COLORS["steel"], width_pt=2.5)
        add_textbox(
            slide, bx + 0.16, ny + 0.02, bw - 0.18, note_h,
            text=bottom_note, size_pt=12, color=COLORS["text_primary"],
            align=PP_ALIGN.LEFT, rich=True, bold_color=COLORS["navy"],
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_timeline(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white horizontal milestone timeline (hairline spine, NO filled circles/boxes)."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    milestones = spec.get("milestones", [])
    if not milestones:
        set_speaker_notes(slide, spec.get("notes"))
        return

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    n = len(milestones)
    gap = 0.36
    col_w = (bw - gap * (n - 1)) / n

    track_y = body_top + 0.62
    add_hline(slide, bx, track_y, bw, color=COLORS["steel"], width_pt=1.5)

    for i, m in enumerate(milestones):
        cx = bx + i * (col_w + gap)
        accent_name = m.get("accent", "navy" if i % 2 == 0 else "steel")
        fg = resolve_accent(accent_name)

        add_textbox(
            slide, cx, body_top + 0.10, col_w, 0.38,
            text=m.get("date", f"阶段 {i + 1}"), size_pt=14, color=fg, bold=True, align=PP_ALIGN.LEFT, margin_lr=0.02, margin_tb=0.0,
        )
        add_vline(slide, cx + 0.04, track_y - 0.08, 0.24, color=fg, width_pt=2.5)

        card_y = track_y + 0.32
        card_h = body_bottom - card_y
        add_section_column(
            slide,
            cx,
            card_y,
            col_w,
            card_h,
            title=m.get("title", ""),
            bullets=m.get("bullets"),
            body_text=m.get("desc"),
            accent=accent_name,
            header_size_pt=16,
            body_size_pt=14,
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_kpi_metrics(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white KPI figures (top accent rule + typography) + experimental conclusions."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    metrics = spec.get("metrics", [])
    insights = spec.get("insights", [])

    kpi_h = 2.05 if insights else min(3.2, avail_h)
    if metrics:
        n = len(metrics)
        gap = 0.42
        mw = (bw - gap * (n - 1)) / n
        for i, m in enumerate(metrics):
            mx = bx + i * (mw + gap)
            fg = resolve_accent(m.get("accent", "navy"))
            add_hline(slide, mx, body_top, mw, color=fg, width_pt=2.5)

            add_textbox(
                slide, mx, body_top + 0.16, mw, 0.86,
                text=str(m.get("value", "")), size_pt=38 if n <= 3 else 32, color=fg, bold=True, align=PP_ALIGN.CENTER,
            )
            add_textbox(
                slide, mx, body_top + 1.04, mw, 0.38,
                text=str(m.get("label", "")), size_pt=14, color=COLORS["text_primary"], bold=True, align=PP_ALIGN.CENTER,
            )
            delta = m.get("delta", "")
            if delta:
                add_textbox(
                    slide, mx, body_top + 1.44, mw, 0.34,
                    text=delta, size_pt=12, color=fg, bold=False, align=PP_ALIGN.CENTER,
                )
            if i < n - 1:
                add_vline(slide, mx + mw + gap / 2.0, body_top + 0.18, kpi_h - 0.34, color=COLORS["border"], width_pt=0.75)

    if insights:
        iy = body_top + kpi_h + 0.18
        ih = body_bottom - iy
        add_section_column(
            slide,
            bx,
            iy,
            bw,
            ih,
            title=spec.get("insights_title", "关键实验结论"),
            bullets=insights,
            accent="navy",
            header_size_pt=16,
            body_size_pt=14,
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_table(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Classic Three-Line Academic Table (三线表) + pure-white conclusion strip."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", ""),
        title=spec.get("title", ""),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    summary_box = spec.get("summary_box", "")
    sum_h = 0.80 if summary_box else 0.0
    gap = 0.32 if summary_box else 0.0
    tbl_max_h = avail_h - sum_h - gap

    headers = spec.get("headers", [])
    rows = spec.get("rows", [])
    est_h = min(tbl_max_h, max(1.8, (len(rows) + 1) * 0.60)) if headers else 0.0
    total_h = est_h + gap + sum_h
    start_y = body_top + max(0.0, (avail_h - total_h) / 2.0)

    if headers:
        add_styled_table(
            slide,
            bx,
            start_y,
            bw,
            est_h,
            headers=headers,
            rows=rows,
            col_widths=spec.get("col_widths"),
            highlight_row=spec.get("highlight_row"),
            font_size_pt=12,
        )

    if summary_box:
        sy = start_y + est_h + gap
        add_vline(slide, bx, sy + 0.04, sum_h - 0.10, color=COLORS["navy"], width_pt=2.5)
        add_textbox(
            slide, bx + 0.16, sy, bw - 0.18, sum_h,
            text=summary_box, size_pt=14, color=COLORS["text_primary"],
            align=PP_ALIGN.LEFT, rich=True, bold_color=COLORS["navy"],
        )

    set_speaker_notes(slide, spec.get("notes"))


def render_figure_split(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Intact figure + caption paired with concise bullet conclusions."""
    mapped = dict(spec)
    mapped.setdefault("layout", spec.get("image_side", "left"))
    render_figure_full(prs, mapped, ctx)


def render_summary(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 2: Pure-white synthesis pairing core conclusions with inspiration/next steps."""
    slide = _new_slide(prs, "content")
    body_top, body_bottom = add_content_chrome(
        slide,
        section_tag=spec.get("section_tag", "总结"),
        title=spec.get("title", "全文总结与课题启发"),
        takeaway=spec.get("takeaway", ""),
        footnote=spec.get("footnote", ""),
        slide_num=ctx.get("slide_num"),
        number_format=ctx.get("number_format", "{num:02d}"),
        show_slide_numbers=ctx.get("show_slide_numbers", True),
    )

    bx, bw = ZONES["body_x"], ZONES["body_w"]
    avail_h = body_bottom - body_top
    gap = 0.50
    left_w = (bw - gap) * 0.56
    right_w = bw - gap - left_w

    add_section_column(
        slide,
        bx,
        body_top,
        left_w,
        avail_h,
        title=spec.get("conclusions_title", "核心结论"),
        bullets=spec.get("conclusions", []),
        prefix="01",
        accent="navy",
        header_size_pt=16,
        body_size_pt=14,
    )
    add_vline(slide, bx + left_w + gap / 2.0, body_top + 0.10, avail_h - 0.18, color=COLORS["border"], width_pt=0.75)
    add_section_column(
        slide,
        bx + left_w + gap,
        body_top,
        right_w,
        avail_h,
        title=spec.get("next_steps_title", "启发与展望"),
        bullets=spec.get("next_steps", []),
        prefix="02",
        accent="teal",
        header_size_pt=16,
        body_size_pt=14,
    )
    set_speaker_notes(slide, spec.get("notes"))


def render_ending(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Layout 3: Full-width master navy band closing / Thank You / Q&A slide."""
    slide = _new_slide(prs, "ending")
    strip_slide_placeholders(slide)

    bx, by, bw, bh = ZONES["ending_banner"]
    tb = slide.shapes.add_textbox(Inches(bx), Inches(by), Inches(bw), Inches(bh))
    tf = tb.text_frame
    configure_text_frame(tf, margin_lr=0.04, margin_tb=0.02)

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    set_line_spacing(p0, REQUIRED_LINE_SPACING)
    r0 = p0.add_run()
    r0.text = spec.get("title", "感 谢 聆 听  ·  敬 请 指 正")
    set_run_font(r0, 38, COLORS["white"], bold=True)

    sub = spec.get("subtitle", "Thank You for Your Attention  |  Q & A")
    if sub:
        p1 = tf.add_paragraph()
        p1.alignment = PP_ALIGN.CENTER
        p1.space_before = Pt(4)
        set_line_spacing(p1, REQUIRED_LINE_SPACING)
        r1 = p1.add_run()
        r1.text = sub
        set_run_font(r1, 16, COLORS["ice_deep"], bold=False)

    contact_lines = spec.get("contact_lines", [])
    if contact_lines:
        cx, cy, cw, ch = ZONES["ending_contact"]
        ctb = slide.shapes.add_textbox(Inches(cx), Inches(cy), Inches(cw), Inches(ch))
        ctf = ctb.text_frame
        configure_text_frame(ctf, margin_lr=0.04, margin_tb=0.02)
        for i, line in enumerate(contact_lines):
            p = ctf.paragraphs[0] if i == 0 else ctf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            p.space_after = Pt(2)
            set_line_spacing(p, REQUIRED_LINE_SPACING)
            r = p.add_run()
            r.text = line
            set_run_font(r, 14, COLORS["text_secondary"], bold=(i == 0))

    set_speaker_notes(slide, spec.get("notes"))


LAYOUT_REGISTRY: Dict[str, Callable[[Any, Dict[str, Any], Dict[str, Any]], None]] = {
    "cover": render_cover,
    "paper_overview": render_paper_overview,
    "background_problem": render_background_problem,
    "figure_full": render_figure_full,
    "toc": render_toc,
    "section": render_section,
    "cards": render_cards,
    "two_column": render_two_column,
    "comparison": render_comparison,
    "process_flow": render_process_flow,
    "timeline": render_timeline,
    "kpi_metrics": render_kpi_metrics,
    "table": render_table,
    "figure_split": render_figure_split,
    "summary": render_summary,
    "ending": render_ending,
}


def render_slide(prs, spec: Dict[str, Any], ctx: Dict[str, Any]) -> None:
    """Dispatch a single slide spec dict to its registered archetype renderer."""
    stype = spec.get("type", "").strip().lower()
    if stype not in LAYOUT_REGISTRY:
        raise ValueError(
            f"Unknown slide type {stype!r}. Available types: {', '.join(sorted(LAYOUT_REGISTRY))}"
        )
    LAYOUT_REGISTRY[stype](prs, spec, ctx)
