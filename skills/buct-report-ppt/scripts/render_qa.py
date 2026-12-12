#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10,<3.14"
# dependencies = [
#   "python-pptx>=1.0.0",
#   "pymupdf>=1.24.0",
#   "pillow>=10.0.0",
# ]
# ///
"""Visual QA & 7-gate rule-compliance audit pipeline for BUCT report PPTX decks.

Audits:
1. typography      : Microsoft YaHei (EA) + Arial (Latin) only.
2. even_size       : Every text run MUST have a strictly even integer point size.
3. no_crop         : Every picture MUST have zero cropping (crop_* == 0).
4. no_color_blocks : Zero solid/gradient-filled shapes or shaded table cells.
5. top_align       : Every textbox & table cell MUST use MSO_ANCHOR.TOP.
6. line_spacing    : Every non-empty paragraph MUST use 1.5x line spacing.
7. geometry        : Safe-zone boundaries & per-paragraph vertical overflow checks.
8. Renders per-slide PNGs (`slide_01.png`, ...) and `contact_sheet.png` via LibreOffice + PyMuPDF.
"""

from __future__ import annotations

import argparse
import json
import math
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List

import pymupdf
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from components.theme import (
    ALLOWED_FONTS,
    REQUIRED_LINE_SPACING,
    SLIDE_H,
    SLIDE_W,
    estimate_wrapped_lines,
)


def find_soffice() -> str:
    """Locate a synchronous LibreOffice CLI binary."""
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.com",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
        shutil.which("soffice.com"),
        shutil.which("soffice"),
        shutil.which("libreoffice"),
    ]
    for c in candidates:
        if c and Path(c).exists():
            return str(c)
    raise RuntimeError(
        "LibreOffice (`soffice`) not found. Install LibreOffice to enable automated slide rendering."
    )


def _iter_text_frames(slide) -> Iterable[tuple[str, Any, Any]]:
    """Yield (source_label, text_frame, vertical_anchor) for all shapes and table cells."""
    for sh in slide.shapes:
        if sh.has_text_frame:
            yield sh.name, sh.text_frame, sh.text_frame.vertical_anchor
        if sh.has_table:
            for ri, row in enumerate(sh.table.rows):
                for ci, cell in enumerate(row.cells):
                    yield f"{sh.name}[{ri},{ci}]", cell.text_frame, cell.vertical_anchor


def _estimate_textframe_height_in(tf, box_w_in: float) -> float:
    """Estimate vertical text height per paragraph using each paragraph's own font size & spacing."""
    total_pt = 0.0
    usable_w = max(0.3, box_w_in - 0.12)
    non_empty = [p for p in tf.paragraphs if (p.text or "").strip()]
    for idx, p in enumerate(non_empty):
        sizes = [r.font.size.pt for r in p.runs if r.font.size is not None and (r.text or "").strip()]
        if not sizes and p.font.size is not None:
            sizes = [p.font.size.pt]
        pt = max(sizes) if sizes else 14.0
        lines = estimate_wrapped_lines([p.text], usable_w, pt)
        ls = float(p.line_spacing) if isinstance(p.line_spacing, (int, float)) else REQUIRED_LINE_SPACING
        # Visual glyph height of last line is ~1.15*pt; preceding lines take ls*pt
        if lines == 1:
            total_pt += pt * 1.25
        else:
            total_pt += (lines - 1) * pt * ls + pt * 1.25
        if idx > 0 and p.space_before is not None:
            total_pt += p.space_before.pt
        if idx < len(non_empty) - 1 and p.space_after is not None:
            total_pt += p.space_after.pt
    return total_pt / 72.0 + 0.04


def audit_pptx(pptx_path: Path) -> Dict[str, Any]:
    """Run all 7 automated compliance and layout audits."""
    prs = Presentation(str(pptx_path))
    findings: List[Dict[str, Any]] = []
    slide_stats: List[Dict[str, Any]] = []
    counters = {
        "typography": 0,
        "even_size": 0,
        "no_crop": 0,
        "no_color_blocks": 0,
        "top_align": 0,
        "line_spacing": 0,
        "geometry": 0,
    }

    for sidx, slide in enumerate(prs.slides, start=1):
        layout_name = slide.slide_layout.name
        is_content = layout_name == "标题和内容"
        issues: List[tuple[str, str]] = []

        # A. Typography, Even Size, Top Alignment, and 1.5x Line Spacing across all text frames
        for src_name, tf, v_anchor in _iter_text_frames(slide):
            has_any_text = any((p.text or "").strip() for p in tf.paragraphs)
            if has_any_text and v_anchor != MSO_ANCHOR.TOP:
                issues.append(
                    ("top_align", f"{src_name}: vertical_anchor is {v_anchor} (expected TOP)")
                )

            for pi, p in enumerate(tf.paragraphs):
                if not (p.text or "").strip():
                    continue
                if not isinstance(p.line_spacing, (int, float)) or abs(float(p.line_spacing) - REQUIRED_LINE_SPACING) > 0.02:
                    issues.append(
                        ("line_spacing", f"{src_name}[p{pi}]: line_spacing is {p.line_spacing!r} (expected 1.5)")
                    )
                for r in p.runs:
                    if not (r.text or "").strip():
                        continue
                    if r.font.size is None:
                        issues.append(("even_size", f"{src_name}: run {r.text[:16]!r} has unset font size"))
                    else:
                        pt = round(r.font.size.pt, 3)
                        if abs(pt - round(pt)) > 1e-3 or int(round(pt)) % 2 != 0:
                            issues.append(
                                ("even_size", f"{src_name}: run {r.text[:16]!r} uses non-even size {pt}pt")
                            )
                    rPr = r._r.find(qn("a:rPr"))
                    checked_fonts = set()
                    if r.font.name:
                        checked_fonts.add(r.font.name)
                    if rPr is not None:
                        for tag in ("a:latin", "a:ea", "a:cs"):
                            el = rPr.find(qn(tag))
                            if el is not None and el.get("typeface"):
                                checked_fonts.add(el.get("typeface"))
                    bad_fonts = sorted(f for f in checked_fonts if f not in ALLOWED_FONTS)
                    if bad_fonts:
                        issues.append(
                            ("typography", f"{src_name}: run {r.text[:16]!r} uses disallowed font(s) {bad_fonts}")
                        )

        # B. No color blocks, no picture cropping, and geometry checks
        for sh in slide.shapes:
            x = sh.left.inches
            y = sh.top.inches
            w = sh.width.inches
            h = sh.height.inches

            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                ftype = sh.fill.type
                if ftype in (MSO_FILL.SOLID, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED):
                    issues.append(
                        ("no_color_blocks", f"Shape {sh.name!r} uses filled background ({ftype}); color blocks are forbidden.")
                    )

            if sh.has_table:
                for ri, row in enumerate(sh.table.rows):
                    for ci, cell in enumerate(row.cells):
                        tcPr = cell._tc.find(qn("a:tcPr"))
                        if tcPr is not None and (
                            tcPr.find(qn("a:solidFill")) is not None or tcPr.find(qn("a:gradFill")) is not None
                        ):
                            issues.append(
                                ("no_color_blocks", f"Table cell {sh.name}[{ri},{ci}] has shaded fill; use transparent three-line table.")
                            )

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                crops = (sh.crop_left, sh.crop_right, sh.crop_top, sh.crop_bottom)
                if any(abs(c) > 1e-4 for c in crops):
                    issues.append(
                        ("no_crop", f"Picture {sh.name!r} is cropped ({crops}); figures must remain whole/uncropped.")
                    )

            if x < -0.05 or y < -0.05 or (x + w) > SLIDE_W + 0.08 or (y + h) > SLIDE_H + 0.08:
                issues.append(
                    ("geometry", f"Shape {sh.name!r} extends outside canvas: ({x:.2f},{y:.2f}) size ({w:.2f}x{h:.2f})")
                )

            if is_content:
                in_header_zone = (y < 0.63) and (y + h > 0.67)
                if in_header_zone:
                    issues.append(("geometry", f"Shape {sh.name!r} crosses top header divider line (y={y:.2f}..{y+h:.2f})"))
                in_footer_overlap = (y + h > 6.95) and (x < 12.60)
                if in_footer_overlap:
                    issues.append(("geometry", f"Shape {sh.name!r} overlaps bottom footer zone (y={y:.2f}..{y+h:.2f}, x={x:.2f})"))

            if sh.has_text_frame and w > 0.4 and h > 0.3:
                paras = [p.text for p in sh.text_frame.paragraphs if (p.text or "").strip()]
                if len(paras) >= 2:
                    est_h_in = _estimate_textframe_height_in(sh.text_frame, w)
                    if est_h_in > h * 1.15:
                        preview = paras[0][:24]
                        issues.append(
                            ("geometry", f"Possible text overflow in {sh.name!r} ({preview!r}...): est {est_h_in:.2f}\" > box {h:.2f}\"")
                        )

        slide_stats.append(
            {"slide": sidx, "layout": layout_name, "shapes": len(slide.shapes), "issue_count": len(issues)}
        )
        for cat, msg in issues:
            counters[cat] = counters.get(cat, 0) + 1
            findings.append({"slide": sidx, "category": cat, "message": msg})

    return {
        "slide_count": len(prs.slides),
        "summary": counters,
        "slides": slide_stats,
        "findings": findings,
    }


def render_slides(pptx_path: Path, out_dir: Path, dpi: int = 150) -> List[Path]:
    """Convert PPTX -> PDF -> per-slide PNG images."""
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()

    cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)]
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    if proc.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(f"LibreOffice conversion failed (rc={proc.returncode}):\n{proc.stderr}\n{proc.stdout}")

    png_paths: List[Path] = []
    doc = pymupdf.open(str(pdf_path))
    try:
        for i, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=dpi)
            out_png = out_dir / f"slide_{i:02d}.png"
            pix.save(str(out_png))
            png_paths.append(out_png)
    finally:
        doc.close()

    return png_paths


def build_contact_sheet(png_paths: List[Path], out_path: Path, cols: int = 3) -> Path:
    """Stitch slide PNGs into a clean labeled contact sheet for rapid visual QA."""
    if not png_paths:
        return out_path

    thumb_w = 640
    thumb_h = 360
    pad = 24
    label_h = 28
    rows = math.ceil(len(png_paths) / cols)

    canvas_w = pad + cols * (thumb_w + pad)
    canvas_h = pad + rows * (thumb_h + label_h + pad)
    sheet = Image.new("RGB", (canvas_w, canvas_h), (242, 245, 249))
    draw = ImageDraw.Draw(sheet)

    for idx, p in enumerate(png_paths):
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + label_h + pad)
        with Image.open(p) as im:
            resized = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        sheet.paste(resized, (x, y))
        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(190, 203, 220), width=2)
        draw.text((x + 4, y + thumb_h + 6), f"Slide {idx + 1:02d}", fill=(38, 63, 105))

    sheet.save(str(out_path))
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Render PPTX slides and run 7-gate rule & visual QA.")
    parser.add_argument("pptx_path", type=Path, help="Input .pptx file to audit and render.")
    parser.add_argument("out_dir", type=Path, help="Output directory for PNGs, contact_sheet.png, and qa_report.json.")
    parser.add_argument("--dpi", type=int, default=150, help="Slide PNG render DPI (default 150).")
    parser.add_argument("--audit-only", action="store_true", help="Run rule & geometry audit without LibreOffice rendering.")
    args = parser.parse_args()

    if not args.pptx_path.exists():
        raise FileNotFoundError(f"PPTX not found: {args.pptx_path}")

    args.out_dir.mkdir(parents=True, exist_ok=True)
    report = audit_pptx(args.pptx_path)

    if not args.audit_only:
        pngs = render_slides(args.pptx_path, args.out_dir, dpi=args.dpi)
        sheet = build_contact_sheet(pngs, args.out_dir / "contact_sheet.png")
        report["rendered_slides"] = [str(p) for p in pngs]
        report["contact_sheet"] = str(sheet)

    report_path = args.out_dir / "qa_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    s = report["summary"]
    print(
        f"[QA] Audited {report['slide_count']} slides -> {len(report['findings'])} finding(s) "
        f"(typography={s['typography']}, even_size={s['even_size']}, no_crop={s['no_crop']}, "
        f"no_color_blocks={s['no_color_blocks']}, top_align={s['top_align']}, "
        f"line_spacing={s['line_spacing']}, geometry={s['geometry']})."
    )
    for f in report["findings"]:
        print(f"  - Slide {f['slide']:02d} [{f['category']}]: {f['message']}")
    if "contact_sheet" in report:
        print(f"[QA] Contact sheet: {report['contact_sheet']}")
    print(f"[QA] Report JSON:   {report_path}")


if __name__ == "__main__":
    main()
