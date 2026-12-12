"""BUCT design tokens, YaHei/Arial even-size typography, top-align + 1.5x spacing constants."""

from __future__ import annotations

import re
from typing import Iterable, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from .chem_format import parse_chem_segments, strip_chem_markup

# Native DrawingML baseline offsets (thousandths of a percent)
BASELINE_SUB = "-25000"
BASELINE_SUP = "30000"

# Slide canvas dimensions (16:9 widescreen)
SLIDE_W = 13.3333
SLIDE_H = 7.5000

# Mandatory vertical alignment and line spacing for ALL textboxes
REQUIRED_LINE_SPACING = 1.5
REQUIRED_ANCHOR = MSO_ANCHOR.TOP

# Template master layout indices (verified against resources/template.pptx)
LAYOUT_IDX = {
    "cover": 0,    # 标题幻灯片 (BUCT emblem + full navy band)
    "section": 1,  # 节标题 (Left circle badge + right navy ribbon)
    "content": 2,  # 标题和内容 (Top-left navy tab + subtle emblem watermark + footer)
    "ending": 3,   # 两栏内容 (Full-width navy band without left emblem)
}

# Measured safe-zone coordinates in inches (x, y, w, h) calibrated for MSO_ANCHOR.TOP + 1.5x spacing
ZONES = {
    # Layout 0: Cover (inner navy band y=2.37..4.21, center=3.29)
    "cover_tag": (0.55, 0.96, 9.60, 0.42),
    "cover_title": (3.12, 2.58, 9.60, 1.56),
    "cover_title_multiline": (3.12, 2.46, 9.60, 1.68),
    "cover_meta": (3.12, 4.66, 9.45, 1.88),
    # Layout 1: Section divider (white circle y=2.20..4.38, band y=2.37..4.21)
    "section_num": (1.74, 2.62, 1.84, 1.52),
    "section_title": (4.20, 2.78, 8.55, 1.36),
    "section_preview": (4.20, 4.68, 8.40, 1.85),
    # Layout 2: Content (top tab y=0.04..0.59, header rule y=0.61..0.63, bottom line y=7.21)
    "header_tag": (0.94, 0.13, 1.62, 0.36),
    "header_title": (3.14, 0.07, 9.72, 0.46),
    "takeaway": (0.55, 0.78, 12.23, 0.44),
    "body_x": 0.55,
    "body_w": 12.23,
    "body_top_default": 0.86,
    "body_top_after_takeaway": 1.34,
    "body_bottom_default": 6.72,
    "body_bottom_with_footnote": 6.44,
    "footnote": (0.55, 6.56, 12.23, 0.30),
    "page_num": (12.79, 7.05, 0.50, 0.32),
    # Layout 3: Ending / Full-band banner (inner navy band y=2.38..4.22)
    "ending_banner": (1.00, 2.72, 11.33, 1.42),
    "ending_contact": (1.80, 4.72, 9.73, 1.75),
}

# Cohesive BUCT Academic Text & Line Color Palette (No background fill blocks!)
COLORS = {
    "navy": RGBColor(0x26, 0x3F, 0x69),
    "navy_dark": RGBColor(0x1A, 0x2D, 0x4D),
    "steel": RGBColor(0x3B, 0x6E, 0xA5),
    "ice_deep": RGBColor(0xDC, 0xE6, 0xF5),
    "border": RGBColor(0xC7, 0xD3, 0xE3),
    "text_primary": RGBColor(0x1E, 0x29, 0x3B),
    "text_secondary": RGBColor(0x47, 0x55, 0x69),
    "text_muted": RGBColor(0x7B, 0x8C, 0xA3),
    "crimson": RGBColor(0xB8, 0x3B, 0x3B),
    "teal": RGBColor(0x2A, 0x7B, 0x76),
    "gold": RGBColor(0xC6, 0x86, 0x2A),
    "white": RGBColor(0xFF, 0xFF, 0xFF),
}

ACCENT_MAP = {
    "navy": "navy",
    "steel": "steel",
    "teal": "teal",
    "gold": "gold",
    "crimson": "crimson",
}

# Strictly enforced BUCT typography: Microsoft YaHei (Chinese) + Arial (English/Numbers)
FONT_EA = "Microsoft YaHei"
FONT_LATIN = "Arial"
ALLOWED_FONTS = {FONT_EA, FONT_LATIN, "微软雅黑"}

_BOLD_TOKEN_RE = re.compile(r"\*\*(.+?)\*\*")


def enforce_even_pt(size_pt: float) -> int:
    """Normalize any point size to a strictly even integer (>= 10 pt)."""
    rounded = int(round(size_pt / 2.0) * 2)
    return max(10, rounded)


def resolve_accent(name: str | None) -> RGBColor:
    """Return foreground accent color for text or thin divider lines."""
    key = (name or "navy").lower()
    return COLORS[ACCENT_MAP.get(key, "navy")]


def set_run_font(
    run,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
    latin: str = FONT_LATIN,
    ea: str = FONT_EA,
    script: str = "normal",
) -> None:
    """Apply Microsoft YaHei (EA) + Arial (Latin), even point size, and native sub/superscript."""
    even_pt = enforce_even_pt(size_pt)
    font = run.font
    font.name = latin
    font.size = Pt(even_pt)
    font.bold = bold
    font.italic = italic
    font.color.rgb = color

    rPr = run._r.get_or_add_rPr()
    if script == "sub":
        rPr.set("baseline", BASELINE_SUB)
    elif script == "sup":
        rPr.set("baseline", BASELINE_SUP)
    elif "baseline" in rPr.attrib:
        del rPr.attrib["baseline"]

    for tag, typeface in (("a:latin", latin), ("a:ea", ea), ("a:cs", latin)):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", typeface)


def add_chem_runs(
    paragraph,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
    latin: str = FONT_LATIN,
    ea: str = FONT_EA,
    auto_chem: bool = True,
) -> None:
    """Append runs with automatic chemical/unit native DrawingML sub/superscripts."""
    even_pt = enforce_even_pt(size_pt)
    segs = parse_chem_segments(text, auto_detect=auto_chem)
    for seg_text, script in segs:
        r = paragraph.add_run()
        r.text = seg_text
        set_run_font(r, even_pt, color, bold=bold, italic=italic, latin=latin, ea=ea, script=script)


def disable_shadow(shape) -> None:
    """Prevent inherited PowerPoint theme drop-shadows on vector lines/frames."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    effectLst = spPr.find(qn("a:effectLst"))
    if effectLst is None:
        effectLst = OxmlElement("a:effectLst")
        spPr.append(effectLst)


def set_line_spacing(paragraph, multiple: float = REQUIRED_LINE_SPACING) -> None:
    """Set uniform 1.5x line spacing on a paragraph."""
    paragraph.line_spacing = multiple


def add_rich_runs(
    paragraph,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold_color: RGBColor | None = None,
    base_bold: bool = False,
    latin: str = FONT_LATIN,
    ea: str = FONT_EA,
    auto_chem: bool = True,
) -> None:
    """Populate a paragraph supporting inline **bold** emphasis + native chemical sub/superscripts."""
    even_pt = enforce_even_pt(size_pt)
    pos = 0
    b_color = bold_color or COLORS["navy"]
    for m in _BOLD_TOKEN_RE.finditer(text):
        if m.start() > pos:
            add_chem_runs(
                paragraph, text[pos : m.start()], even_pt, color, bold=base_bold, latin=latin, ea=ea, auto_chem=auto_chem
            )
        add_chem_runs(
            paragraph, m.group(1), even_pt, b_color, bold=True, latin=latin, ea=ea, auto_chem=auto_chem
        )
        pos = m.end()
    if pos < len(text) or not text:
        add_chem_runs(
            paragraph, text[pos:], even_pt, color, bold=base_bold, latin=latin, ea=ea, auto_chem=auto_chem
        )


def configure_text_frame(
    tf,
    margin_lr: float = 0.04,
    margin_tb: float = 0.02,
) -> None:
    """Enforce word-wrap and mandatory TOP vertical alignment on every text frame."""
    tf.word_wrap = True
    tf.vertical_anchor = REQUIRED_ANCHOR
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)


def visual_char_len(text: str) -> float:
    """Estimate visual character width in CJK-equivalent characters."""
    clean = strip_chem_markup(_BOLD_TOKEN_RE.sub(r"\1", text or ""))
    total = 0.0
    for ch in clean:
        total += 1.0 if ord(ch) > 127 else 0.54
    return total


def estimate_wrapped_lines(texts: Iterable[str], box_width_in: float, font_pt: float) -> int:
    """Roughly estimate total wrapped lines for QA text-overflow heuristics."""
    chars_per_line = max(4.0, (box_width_in * 72.0) / (font_pt * 1.08))
    lines = 0
    for t in texts:
        for seg in (t or "").split("\n"):
            vlen = visual_char_len(seg)
            lines += max(1, int((vlen - 0.01) // chars_per_line) + 1)
    return lines
