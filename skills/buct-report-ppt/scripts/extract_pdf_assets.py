#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10,<3.14"
# dependencies = [
#   "pymupdf>=1.24.0",
#   "pillow>=10.0.0",
#   "numpy>=1.24.0",
# ]
# ///
"""Extract Page-1 paper bibliographic header and intact whole Schemes/Figures from a paper PDF.

Key design guarantees:
- NEVER splits multi-panel figures (merges all raster + clustered vector drawings + axis/panel
  labels anchored to each caption into ONE intact 300 DPI PNG).
- Auto-extracts Page 1 bibliographic header (`paper_header.png`) + structured metadata.
- Generates annotated debug page previews (`debug_pages/page_XX.png`) for visual verification.
- Supports exact manual override (`--region "fig_1:p3:0.05,0.06,0.95,0.52"`) for unusual layouts.
- Outputs `manifest.json` with aspect ratios & auto-recommended `figure_full` layouts (`left`/`top`).
"""

from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pymupdf
from PIL import Image, ImageDraw

# Caption start pattern: Fig. 1 / Figure 1 / Scheme 1 / Chart 1 / Graphical Abstract / TOC
CAPTION_RE = re.compile(
    r"^(?:(Fig(?:ure)?\.?\s*(S?\d+))|(Scheme\s*(S?\d+))|(Chart\s*(S?\d+))"
    r"|(Graphical\s+Abstract)|(TOC\s*(?:Graphic)?|Table\s+of\s+Contents))\b",
    re.IGNORECASE,
)

# Prose verb guard to avoid matching normal body sentences like "Figure 1 shows that..."
PROSE_START_RE = re.compile(
    r"^(?:Fig(?:ure)?\.?|Scheme|Chart)\s*S?\d+\s+"
    r"(?:shows?|illustrates?|presents?|demonstrates?|depicts?|displays?|summarizes?|"
    r"compares?|reveals?|confirms?|indicates?|gives?|lists?|is|was|are|were|can|also)\b",
    re.IGNORECASE,
)

HEADER_STOP_RE = re.compile(
    r"^(?:ABSTRACT|Abstract|Graphical\s+Abstract|KEYWORDS|Keywords|1\.?\s*INTRODUCTION|1\.?\s*Introduction|INTRODUCTION)\b"
)

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
YEAR_RE = re.compile(r"\b(20[0-3]\d|19[89]\d)\b")

DOI_JOURNAL_HINTS = [
    ("10.1021/jacs", "J. Am. Chem. Soc."),
    ("10.1021/acscatal", "ACS Catal."),
    ("10.1021/acsnano", "ACS Nano"),
    ("10.1021/acs.chemrev", "Chem. Rev."),
    ("10.1021/acs.iecr", "Ind. Eng. Chem. Res."),
    ("10.1002/anie", "Angew. Chem. Int. Ed."),
    ("10.1002/adma", "Adv. Mater."),
    ("10.1002/aenm", "Adv. Energy Mater."),
    ("10.1002/adfm", "Adv. Funct. Mater."),
    ("10.1038/s41929", "Nat. Catal."),
    ("10.1038/s41467", "Nat. Commun."),
    ("10.1038/s41560", "Nat. Energy"),
    ("10.1038/s41563", "Nat. Mater."),
    ("10.1038/s41557", "Nat. Chem."),
    ("10.1016/j.cej", "Chem. Eng. J."),
    ("10.1016/j.apcatb", "Appl. Catal. B"),
    ("10.1016/j.jcat", "J. Catal."),
    ("10.1039/", "RSC Journal"),
    ("10.1126/science", "Science"),
]


@dataclass
class CaptionHit:
    asset_id: str
    kind: str  # "scheme" | "figure" | "toc"
    label: str
    rect: pymupdf.Rect
    text: str


def _rect_expand(r: pymupdf.Rect, pad: float, page_rect: pymupdf.Rect) -> pymupdf.Rect:
    out = pymupdf.Rect(r.x0 - pad, r.y0 - pad, r.x1 + pad, r.y1 + pad)
    return out & page_rect


def _rects_near(a: pymupdf.Rect, b: pymupdf.Rect, tol_x: float = 12.0, tol_y: float = 12.0) -> bool:
    return not (
        a.x1 + tol_x < b.x0
        or b.x1 + tol_x < a.x0
        or a.y1 + tol_y < b.y0
        or b.y1 + tol_y < a.y0
    )


def _merge_rects(rects: List[pymupdf.Rect], tol_x: float = 12.0, tol_y: float = 12.0) -> List[pymupdf.Rect]:
    """Iteratively merge overlapping or nearby rectangles into intact multi-panel regions."""
    pool = [pymupdf.Rect(r) for r in rects if r.width > 1 and r.height > 1]
    changed = True
    while changed:
        changed = False
        merged: List[pymupdf.Rect] = []
        while pool:
            cur = pool.pop(0)
            i = 0
            while i < len(pool):
                if _rects_near(cur, pool[i], tol_x=tol_x, tol_y=tol_y):
                    cur = cur | pool.pop(i)
                    changed = True
                else:
                    i += 1
            merged.append(cur)
        pool = merged
    return pool


def trim_white_borders(img: Image.Image, threshold: int = 248, pad_px: int = 12) -> Image.Image:
    """Trim pure-white outer whitespace while keeping a clean uniform padding."""
    rgb = img.convert("RGB")
    arr = np.asarray(rgb)
    non_white = np.any(arr < threshold, axis=2)
    ys, xs = np.where(non_white)
    if len(xs) == 0 or len(ys) == 0:
        return rgb
    x0 = max(0, int(xs.min()) - pad_px)
    y0 = max(0, int(ys.min()) - pad_px)
    x1 = min(rgb.width, int(xs.max()) + 1 + pad_px)
    y1 = min(rgb.height, int(ys.max()) + 1 + pad_px)
    return rgb.crop((x0, y0, x1, y1))


def render_clip_png(page: pymupdf.Page, clip: pymupdf.Rect, out_path: Path, dpi: int = 300) -> Tuple[int, int]:
    """Render an exact PDF page rectangle at high DPI and trim outer white margins."""
    clamped = clip & page.rect
    pix = page.get_pixmap(clip=clamped, dpi=dpi, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    trimmed = trim_white_borders(img, pad_px=max(8, dpi // 25))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    trimmed.save(str(out_path))
    return trimmed.width, trimmed.height


def extract_paper_metadata(doc: pymupdf.Document) -> Dict[str, Any]:
    """Extract bibliographic metadata from PDF info and Page 1 text."""
    p1 = doc[0]
    p1_text = p1.get_text("text") or ""
    meta = doc.metadata or {}

    doi_match = DOI_RE.search(p1_text)
    doi = doi_match.group(1).rstrip(".") if doi_match else ""

    journal = ""
    doi_low = doi.lower()
    for prefix, jname in DOI_JOURNAL_HINTS:
        if prefix in doi_low:
            journal = jname
            break

    year = ""
    ym = YEAR_RE.search(p1_text[:1500])
    if ym:
        year = ym.group(1)

    # Best title guess: largest font span block in upper 38% of Page 1
    title_guess = (meta.get("title") or "").strip()
    if not title_guess or len(title_guess) < 8:
        best_sz = 0.0
        best_txt = ""
        d = p1.get_text("dict")
        for b in d.get("blocks", []):
            if b.get("type") != 0:
                continue
            bbox = pymupdf.Rect(b["bbox"])
            if bbox.y0 > p1.rect.height * 0.40:
                continue
            lines_txt = []
            max_sz = 0.0
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    t = (sp.get("text") or "").strip()
                    if t:
                        lines_txt.append(t)
                        max_sz = max(max_sz, float(sp.get("size", 0)))
            joined = " ".join(lines_txt).strip()
            if max_sz > best_sz and len(joined) >= 12:
                best_sz = max_sz
                best_txt = joined
        if best_txt:
            title_guess = best_txt

    return {
        "title": title_guess,
        "author": (meta.get("author") or "").strip(),
        "journal_guess": journal,
        "year": year,
        "doi": doi,
        "page_count": len(doc),
    }


def detect_page1_header_bbox(page: pymupdf.Page) -> pymupdf.Rect:
    """Detect the Page-1 bibliographic header region (journal, title, authors, affiliations, DOI)."""
    pw, ph = page.rect.width, page.rect.height
    blocks = [b for b in page.get_text("blocks") if b[6] == 0 and (b[4] or "").strip()]
    blocks.sort(key=lambda b: (b[1], b[0]))

    stop_y: Optional[float] = None
    for x0, y0, x1, y1, txt, *_ in blocks:
        clean = " ".join(txt.split())
        if y0 < ph * 0.12:
            continue
        if HEADER_STOP_RE.match(clean):
            stop_y = y0 - 6.0
            break

    if stop_y is None:
        # Fallback: first long prose paragraph below upper 20%
        for x0, y0, x1, y1, txt, *_ in blocks:
            clean = " ".join(txt.split())
            if y0 >= ph * 0.20 and len(clean) >= 220:
                stop_y = y0 - 8.0
                break

    if stop_y is None:
        stop_y = ph * 0.34
    stop_y = max(ph * 0.16, min(ph * 0.50, stop_y))

    # Include all text AND top masthead images above stop_y
    x0_min, y0_min, x1_max, y1_max = pw * 0.04, ph * 0.02, pw * 0.96, stop_y
    hits = [pymupdf.Rect(b[:4]) for b in blocks if b[1] < stop_y - 2.0 and b[3] <= stop_y + 10.0]
    for info in page.get_image_info(xrefs=True):
        ir = pymupdf.Rect(info["bbox"]) & page.rect
        if ir.y0 < stop_y - 4.0 and ir.y1 <= stop_y + 12.0 and ir.width > 16 and ir.height > 12:
            hits.append(ir)
    if hits:
        union = hits[0]
        for r in hits[1:]:
            union = union | r
        x0_min = max(pw * 0.02, union.x0 - 10.0)
        y0_min = max(ph * 0.01, union.y0 - 8.0)
        x1_max = min(pw * 0.98, union.x1 + 10.0)
        y1_max = min(stop_y, union.y1 + 8.0)

    return pymupdf.Rect(x0_min, y0_min, x1_max, max(y0_min + 60.0, y1_max))


def detect_captions_on_page(page: pymupdf.Page) -> List[CaptionHit]:
    """Find Scheme / Figure / TOC caption blocks on a PDF page."""
    raw_blocks = [b for b in page.get_text("blocks") if b[6] == 0 and (b[4] or "").strip()]
    raw_blocks.sort(key=lambda b: (b[1], b[0]))

    hits: List[CaptionHit] = []
    seen_ids = set()

    for x0, y0, x1, y1, txt, *_ in raw_blocks:
        clean = " ".join(txt.split())
        m = CAPTION_RE.match(clean)
        if not m:
            continue
        if PROSE_START_RE.match(clean):
            continue

        # Normalize caption type & id
        fig_grp, fig_num, sch_grp, sch_num, ch_grp, ch_num, ga_grp, toc_grp = m.groups()
        if sch_grp:
            kind = "scheme"
            asset_id = f"scheme_{sch_num.lower()}"
            label = f"Scheme {sch_num}"
        elif ch_grp:
            kind = "scheme"
            asset_id = f"chart_{ch_num.lower()}"
            label = f"Chart {ch_num}"
        elif ga_grp or toc_grp:
            kind = "toc"
            asset_id = "toc_graphic"
            label = "Graphical Abstract / TOC"
        else:
            kind = "figure"
            asset_id = f"fig_{fig_num.lower()}"
            label = f"Fig. {fig_num}"

        # Require explicit separator or standalone short caption for Fig/Scheme to skip prose refs
        if kind in ("figure", "scheme"):
            after = clean[m.end() :]
            if after and not re.match(r"^\s*([.:\-|—–]|$|\(|[A-Z\u4e00-\u9fff])", after):
                continue

        if asset_id in seen_ids:
            continue
        seen_ids.add(asset_id)
        hits.append(CaptionHit(asset_id=asset_id, kind=kind, label=label, rect=pymupdf.Rect(x0, y0, x1, y1), text=clean))

    return hits


def collect_graphic_boxes(page: pymupdf.Page, page_num: int = 1) -> List[pymupdf.Rect]:
    """Gather all raster images + clustered vector drawings on a page, filtering running headers."""
    pw, ph = page.rect.width, page.rect.height
    page_area = pw * ph
    # Running journal header band on interior pages (e.g. ACS/JACS top bar at y=0.03..0.075)
    header_cut_y = ph * (0.078 if page_num > 1 else 0.045)
    boxes: List[pymupdf.Rect] = []

    # 1. Raster images
    for info in page.get_image_info(xrefs=True):
        r = pymupdf.Rect(info["bbox"]) & page.rect
        if r.width < 18 or r.height < 18:
            continue
        if page_num > 1 and r.y1 < header_cut_y and r.height < 35:
            continue
        if (r.width * r.height) > 0.94 * page_area:
            continue
        boxes.append(r)

    # 2. Clustered vector drawings (plots, axes, spectra, chemical structures)
    try:
        clusters = page.cluster_drawings(x_tolerance=12, y_tolerance=12)
    except Exception:
        clusters = []

    for c in clusters:
        r = pymupdf.Rect(c) & page.rect
        # Skip thin page-margin rules, running journal header bars, and full-page frames
        if r.width < 10 or r.height < 10:
            continue
        if r.y1 < header_cut_y and r.height < 36:
            continue
        if r.y0 > ph * 0.94:
            continue
        if (r.width * r.height) > 0.92 * page_area:
            continue
        boxes.append(r)

    return _merge_rects(boxes, tol_x=14.0, tol_y=14.0)


def _is_margin_watermark(rect: pymupdf.Rect, page_w: float) -> bool:
    """Detect rotated vertical sidebar watermarks (e.g. ACS/Wiley 'Downloaded from ...')."""
    if rect.width < 24 and rect.height > 90:
        return True
    if rect.x0 > page_w * 0.92 or rect.x1 < page_w * 0.05:
        return True
    return False


def _is_body_prose_block(rect: pymupdf.Rect, text: str, page_w: float = 600.0) -> bool:
    """Heuristic to distinguish multi-line body paragraphs from short figure axis/panel labels."""
    if _is_margin_watermark(rect, page_w):
        return False
    clean = " ".join((text or "").split())
    if len(clean) >= 95:
        return True
    if rect.height >= 28 and len(clean) >= 65 and not CAPTION_RE.match(clean):
        return True
    return False


def associate_figure_bbox(
    page: pymupdf.Page,
    cap: CaptionHit,
    all_captions: List[CaptionHit],
    graphic_boxes: List[pymupdf.Rect],
    page_num: int = 1,
    include_caption: bool = False,
) -> Optional[pymupdf.Rect]:
    """Compute the intact whole-figure bounding box anchored to `cap` (zero subpanel splitting)."""
    pw, ph = page.rect.width, page.rect.height
    text_blocks = [b for b in page.get_text("blocks") if b[6] == 0 and (b[4] or "").strip()]

    # Horizontal search window: full-width if wide caption, else column-aware with wide-graphic fallback
    is_wide_cap = cap.rect.width > pw * 0.50
    if is_wide_cap:
        col_x0, col_x1 = pw * 0.02, pw * 0.98
    else:
        cx = (cap.rect.x0 + cap.rect.x1) / 2.0
        if cx < pw * 0.50:
            col_x0, col_x1 = pw * 0.02, pw * 0.52
        else:
            col_x0, col_x1 = pw * 0.48, pw * 0.98

    def _x_overlaps(r: pymupdf.Rect, x0: float, x1: float) -> bool:
        return not (r.x1 < x0 + 6 or r.x0 > x1 - 6)

    # Vertical ceiling above caption: strictly below interior running journal headers
    y_ceiling = ph * (0.076 if page_num > 1 else 0.045)
    for other in all_captions:
        if other.asset_id != cap.asset_id and other.rect.y1 <= cap.rect.y0 - 4:
            if _x_overlaps(other.rect, col_x0, col_x1):
                y_ceiling = max(y_ceiling, other.rect.y1 + 6.0)

    for bx0, by0, bx1, by1, btxt, *_ in text_blocks:
        br = pymupdf.Rect(bx0, by0, bx1, by1)
        if br.y1 <= cap.rect.y0 - 4 and br.y0 >= y_ceiling:
            if _x_overlaps(br, col_x0, col_x1) and _is_body_prose_block(br, btxt, pw):
                y_ceiling = max(y_ceiling, br.y1 + 4.0)

    # Gather ALL meaningful graphic boxes in a vertical band (ignoring thin horizontal rules)
    def _gather_in_band(y_lo: float, y_hi: float, x_lo: float, x_hi: float) -> List[pymupdf.Rect]:
        hits = []
        for g in graphic_boxes:
            if g.height < 28 and (g.width / max(1.0, g.height)) > 10.0:
                continue
            if g.y1 <= y_lo + 4 or g.y0 >= y_hi - 2:
                continue
            g_cy = (g.y0 + g.y1) / 2.0
            if y_lo <= g_cy <= y_hi and _x_overlaps(g, x_lo, x_hi):
                hits.append(g)
        return hits

    above_hits = _gather_in_band(y_ceiling, cap.rect.y0 + 4.0, col_x0, col_x1)
    if not above_hits and not is_wide_cap:
        above_hits = _gather_in_band(y_ceiling, cap.rect.y0 + 4.0, pw * 0.02, pw * 0.98)

    # Compute candidate below caption (standard for ACS/JACS Scheme captions placed ABOVE the artwork)
    y_floor = ph * 0.94
    for other in all_captions:
        if other.asset_id != cap.asset_id and other.rect.y0 >= cap.rect.y1 + 4:
            if _x_overlaps(other.rect, col_x0, col_x1):
                y_floor = min(y_floor, other.rect.y0 - 6.0)
    for bx0, by0, bx1, by1, btxt, *_ in text_blocks:
        br = pymupdf.Rect(bx0, by0, bx1, by1)
        if br.y0 >= cap.rect.y1 + 12 and br.y1 <= ph * 0.94:
            if _x_overlaps(br, col_x0, col_x1) and _is_body_prose_block(br, btxt, pw):
                y_floor = min(y_floor, br.y0 - 4.0)

    below_hits = _gather_in_band(cap.rect.y1 - 2.0, y_floor, col_x0, col_x1)
    if not below_hits and not is_wide_cap:
        below_hits = _gather_in_band(cap.rect.y1 - 2.0, y_floor, pw * 0.02, pw * 0.98)

    # Choose above vs below: Schemes often sit below their title; otherwise prefer above unless empty
    def _area(rs: List[pymupdf.Rect]) -> float:
        return sum(r.width * r.height for r in rs)

    if above_hits and not below_hits:
        matched, caption_is_above = above_hits, False
    elif below_hits and not above_hits:
        matched, caption_is_above = below_hits, True
    elif above_hits and below_hits:
        if cap.kind == "scheme" and _area(below_hits) >= _area(above_hits):
            matched, caption_is_above = below_hits, True
        else:
            matched, caption_is_above = above_hits, False
    else:
        return None

    # Union ALL matched graphics (never splitting subpanels!)
    union = pymupdf.Rect(matched[0])
    for g in matched[1:]:
        union = union | g

    # Absorb nearby figure labels (e.g. (a), (b), axis labels, legends, chemical labels inside Scheme)
    y_bound_top = (cap.rect.y1 + 1.0) if caption_is_above else y_ceiling
    y_bound_bot = (y_floor - 1.0) if caption_is_above else (cap.rect.y0 - 1.0)
    for bx0, by0, bx1, by1, btxt, *_ in text_blocks:
        br = pymupdf.Rect(bx0, by0, bx1, by1)
        if br.y0 < y_bound_top - 4 or br.y1 > y_bound_bot + 4:
            continue
        # Never absorb ACS/Wiley running page header text or vertical sidebar watermark
        if br.y1 < y_ceiling + 2 or _is_margin_watermark(br, pw):
            continue
        if _is_body_prose_block(br, btxt, pw):
            continue
        if _rects_near(union, br, tol_x=26.0, tol_y=20.0):
            union = union | br

    if include_caption:
        union = union | cap.rect

    return _rect_expand(union, pad=6.0, page_rect=page.rect)


def save_debug_page(page: pymupdf.Page, boxes: List[Tuple[str, pymupdf.Rect, Tuple[int, int, int]]], out_path: Path) -> None:
    """Render a 110 DPI page preview annotated with detected extraction boxes for visual verification."""
    dpi = 110
    scale = dpi / 72.0
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    draw = ImageDraw.Draw(img)

    for label, rect, color in boxes:
        x0, y0, x1, y1 = [int(v * scale) for v in (rect.x0, rect.y0, rect.x1, rect.y1)]
        draw.rectangle([x0, y0, x1, y1], outline=color, width=3)
        draw.rectangle([x0, max(0, y0 - 18), min(img.width, x0 + 8 * len(label) + 12), max(18, y0)], fill=color)
        draw.text((x0 + 5, max(2, y0 - 15)), label, fill=(255, 255, 255))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out_path))


def parse_manual_region(spec: str) -> Tuple[str, int, Tuple[float, float, float, float]]:
    """Parse '--region id:pN:x0,y0,x1,y1' with normalized 0..1 page coordinates."""
    parts = spec.split(":")
    if len(parts) != 3:
        raise ValueError(f"Invalid --region {spec!r}; expected format 'asset_id:p3:0.05,0.08,0.95,0.52'")
    asset_id = parts[0].strip()
    page_str = parts[1].strip().lower().lstrip("p")
    page_num = int(page_str)
    coords = [float(v.strip()) for v in parts[2].split(",")]
    if len(coords) != 4 or not all(0.0 <= c <= 1.0 for c in coords):
        raise ValueError(f"Invalid normalized coords in --region {spec!r}; need 4 floats in [0, 1].")
    return asset_id, page_num, (coords[0], coords[1], coords[2], coords[3])


def extract_pdf_assets(
    pdf_path: Path,
    out_dir: Path,
    dpi: int = 300,
    include_caption: bool = False,
    manual_regions: Optional[List[str]] = None,
    skip_debug: bool = False,
) -> Dict[str, Any]:
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf_path))
    assets: List[Dict[str, Any]] = []
    debug_boxes_by_page: Dict[int, List[Tuple[str, pymupdf.Rect, Tuple[int, int, int]]]] = {}

    try:
        meta = extract_paper_metadata(doc)

        # 1. Extract Page 1 bibliographic header screenshot
        p1 = doc[0]
        hdr_rect = detect_page1_header_bbox(p1)
        hdr_file = out_dir / "paper_header.png"
        hw, hh = render_clip_png(p1, hdr_rect, hdr_file, dpi=dpi)
        assets.append(
            {
                "id": "paper_header",
                "kind": "header",
                "page": 1,
                "file": hdr_file.name,
                "width_px": hw,
                "height_px": hh,
                "aspect_ratio": round(hw / hh, 3) if hh else 0.0,
                "norm_bbox": [
                    round(hdr_rect.x0 / p1.rect.width, 4),
                    round(hdr_rect.y0 / p1.rect.height, 4),
                    round(hdr_rect.x1 / p1.rect.width, 4),
                    round(hdr_rect.y1 / p1.rect.height, 4),
                ],
                "caption": "Page 1 bibliographic header",
            }
        )
        debug_boxes_by_page.setdefault(1, []).append(("paper_header", hdr_rect, (38, 63, 105)))

        # 2. Scan all pages for intact whole Schemes, TOC graphics, and Figures
        seen_ids = {"paper_header"}
        for pidx in range(len(doc)):
            page = doc[pidx]
            pnum = pidx + 1
            captions = detect_captions_on_page(page)
            if not captions:
                continue
            gboxes = collect_graphic_boxes(page, page_num=pnum)
            for cap in captions:
                if cap.asset_id in seen_ids:
                    continue
                fig_rect = associate_figure_bbox(page, cap, captions, gboxes, page_num=pnum, include_caption=include_caption)
                if fig_rect is None:
                    continue
                seen_ids.add(cap.asset_id)
                out_file = out_dir / f"{cap.asset_id}.png"
                iw, ih = render_clip_png(page, fig_rect, out_file, dpi=dpi)
                aspect = round(iw / ih, 3) if ih else 0.0
                rec_layout = "top" if aspect > 1.55 else "left"
                assets.append(
                    {
                        "id": cap.asset_id,
                        "kind": cap.kind,
                        "label": cap.label,
                        "page": pnum,
                        "file": out_file.name,
                        "width_px": iw,
                        "height_px": ih,
                        "aspect_ratio": aspect,
                        "recommended_layout": rec_layout,
                        "norm_bbox": [
                            round(fig_rect.x0 / page.rect.width, 4),
                            round(fig_rect.y0 / page.rect.height, 4),
                            round(fig_rect.x1 / page.rect.width, 4),
                            round(fig_rect.y1 / page.rect.height, 4),
                        ],
                        "caption": cap.text,
                    }
                )
                color = (42, 123, 118) if cap.kind in ("scheme", "toc") else (184, 59, 59)
                debug_boxes_by_page.setdefault(pnum, []).append((cap.asset_id, fig_rect, color))

        # 3. Apply optional manual precision overrides (--region id:pN:x0,y0,x1,y1)
        for spec in manual_regions or []:
            aid, pnum, (nx0, ny0, nx1, ny1) = parse_manual_region(spec)
            if not (1 <= pnum <= len(doc)):
                raise ValueError(f"Page {pnum} out of range (1..{len(doc)}) in --region {spec!r}")
            page = doc[pnum - 1]
            rect = pymupdf.Rect(
                nx0 * page.rect.width,
                ny0 * page.rect.height,
                nx1 * page.rect.width,
                ny1 * page.rect.height,
            )
            out_file = out_dir / f"{aid}.png"
            iw, ih = render_clip_png(page, rect, out_file, dpi=dpi)
            aspect = round(iw / ih, 3) if ih else 0.0
            entry = {
                "id": aid,
                "kind": "manual",
                "label": aid,
                "page": pnum,
                "file": out_file.name,
                "width_px": iw,
                "height_px": ih,
                "aspect_ratio": aspect,
                "recommended_layout": "top" if aspect > 1.55 else "left",
                "norm_bbox": [nx0, ny0, nx1, ny1],
                "caption": "Manual high-DPI region override",
            }
            # Replace existing entry if same id, else append
            assets = [a for a in assets if a["id"] != aid] + [entry]
            debug_boxes_by_page.setdefault(pnum, []).append((f"{aid}(manual)", rect, (198, 134, 42)))

        # 4. Save annotated debug previews for rapid visual inspection
        debug_files: List[str] = []
        if not skip_debug:
            dbg_dir = out_dir / "debug_pages"
            for pnum, boxes in sorted(debug_boxes_by_page.items()):
                dbg_path = dbg_dir / f"page_{pnum:02d}.png"
                save_debug_page(doc[pnum - 1], boxes, dbg_path)
                debug_files.append(str(dbg_path.relative_to(out_dir)).replace("\\", "/"))
    finally:
        doc.close()

    manifest = {
        "source_pdf": str(pdf_path),
        "dpi": dpi,
        "metadata": meta,
        "assets": assets,
        "debug_pages": debug_files,
    }
    manifest_path = out_dir / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract Page-1 bibliographic header and intact whole Schemes/Figures from a paper PDF."
    )
    parser.add_argument("pdf_path", type=Path, help="Input scientific paper .pdf path.")
    parser.add_argument("out_dir", type=Path, help="Output folder for extracted PNGs and manifest.json.")
    parser.add_argument("--dpi", type=int, default=300, help="Render resolution in DPI (default 300).")
    parser.add_argument("--include-caption", action="store_true", help="Include PDF caption text inside the extracted image.")
    parser.add_argument(
        "--region",
        action="append",
        default=[],
        help="Manual override: 'asset_id:pN:x0,y0,x1,y1' using normalized 0..1 page coordinates (repeatable).",
    )
    parser.add_argument("--skip-debug", action="store_true", help="Skip generating debug_pages/ preview images.")
    args = parser.parse_args()

    manifest = extract_pdf_assets(
        args.pdf_path,
        args.out_dir,
        dpi=args.dpi,
        include_caption=args.include_caption,
        manual_regions=args.region,
        skip_debug=args.skip_debug,
    )
    print(f"[PDF] Extracted {len(manifest['assets'])} intact asset(s) from {args.pdf_path.name} @ {args.dpi} DPI:")
    for a in manifest["assets"]:
        rec = f" -> layout={a['recommended_layout']}" if "recommended_layout" in a else ""
        print(f"  - {a['file']:20s} (p.{a['page']:2d}, {a['width_px']}x{a['height_px']}px, ratio={a['aspect_ratio']}{rec})")
    print(f"[PDF] Manifest: {args.out_dir / 'manifest.json'}")


if __name__ == "__main__":
    main()
