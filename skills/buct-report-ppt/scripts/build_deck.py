#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10,<3.14"
# dependencies = [
#   "python-pptx>=1.0.0",
#   "pillow>=10.0.0",
# ]
# ///
"""Compile a declarative BUCT report deck JSON into a styled .pptx presentation.

Validates:
- Literature report opening order (cover -> paper_overview -> background_problem)
- Concise "Experiment -> Conclusion" text budgets (flags long prose)
- Header tab & single-line title limits
- Enforces Microsoft YaHei + Arial and strictly even integer font sizes in output
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
DEFAULT_TEMPLATE = SKILL_ROOT / "resources" / "template.pptx"

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx import Presentation

from components.layouts import LAYOUT_REGISTRY, render_slide
from components.theme import visual_char_len


def _collect_body_strings(sl: Dict[str, Any]) -> List[str]:
    """Gather visible body strings on a slide for conciseness budget checks."""
    out: List[str] = []
    for key in ("takeaway", "bottom_note", "summary_box", "one_liner", "strategy_note", "body"):
        if sl.get(key):
            out.append(str(sl[key]))
    for key in ("bullets", "background_points", "insights", "conclusions", "next_steps", "preview"):
        for item in sl.get(key, []) or []:
            out.append(str(item))
    for f in sl.get("findings", []) or []:
        if isinstance(f, dict):
            out.append(str(f.get("experiment", "")))
            out.append(str(f.get("conclusion", "")))
    for q in sl.get("questions", []) or []:
        out.append(str(q.get("question", "")) if isinstance(q, dict) else str(q))
    for c in sl.get("cards", []) or []:
        if isinstance(c, dict):
            out.extend(str(b) for b in (c.get("bullets") or []))
            if c.get("body"):
                out.append(str(c["body"]))
    for side in ("left", "right"):
        if isinstance(sl.get(side), dict):
            out.extend(str(b) for b in (sl[side].get("bullets") or []))
            if sl[side].get("body"):
                out.append(str(sl[side]["body"]))
    return out


def validate_deck(data: Dict[str, Any]) -> List[str]:
    """Validate deck JSON structure, literature flow rules, and conciseness budgets."""
    warnings: List[str] = []
    slides = data.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("deck JSON must contain a non-empty 'slides' list.")

    meta = data.get("meta", {})
    types = [str(s.get("type", "")).strip().lower() for s in slides if isinstance(s, dict)]
    mode = str(meta.get("report_mode", "")).strip().lower()
    if not mode:
        mode = "literature" if any(t in ("paper_overview", "background_problem", "figure_full") for t in types) else "general"

    # Literature report mandatory opening sequence check
    if mode == "literature":
        if len(types) >= 1 and types[0] != "cover":
            warnings.append("Literature mode: Slide #1 should be 'cover'.")
        if len(types) >= 2 and types[1] != "paper_overview":
            warnings.append(
                f"Literature mode: Slide #2 MUST be 'paper_overview' (文献基本信息截图 + Scheme + 研究背景与科学问题), got {types[1]!r}."
            )
        elif len(slides) >= 2 and isinstance(slides[1], dict):
            s2 = slides[1]
            if s2.get("meta_strip"):
                warnings.append(
                    "Slide #2 (paper_overview): avoid redundant bibliographic prose ('meta_strip'); let the header screenshot speak for itself."
                )
            if not (s2.get("background_points") or s2.get("questions")):
                warnings.append(
                    "Slide #2 (paper_overview): include concise 'background_points' / 'questions' alongside Scheme on this slide."
                )

    for idx, sl in enumerate(slides, start=1):
        if not isinstance(sl, dict):
            raise ValueError(f"Slide #{idx} must be a JSON object.")
        stype = str(sl.get("type", "")).strip().lower()
        if stype not in LAYOUT_REGISTRY:
            raise ValueError(
                f"Slide #{idx} has unsupported type {stype!r}. "
                f"Allowed: {', '.join(sorted(LAYOUT_REGISTRY))}"
            )

        tag = sl.get("section_tag", "")
        if tag and visual_char_len(tag) > 6.5:
            warnings.append(
                f"Slide #{idx} ({stype}): section_tag {tag!r} exceeds ~6 CJK chars and may crowd the top-left tab."
            )

        title = sl.get("title", "")
        if stype not in ("cover", "section", "ending") and title and visual_char_len(title) > 23.0:
            warnings.append(
                f"Slide #{idx} ({stype}): title {title!r} exceeds ~22 CJK chars and may wrap inside the header bar."
            )

        # Substantive figure caption guard (disallow meta-filler like '未切割' / '完整整图')
        for cap_key in ("image_caption", "scheme_caption"):
            cap_val = str(sl.get(cap_key, "") or "")
            if any(bad in cap_val for bad in ("未切割", "完整整图", "完整原图", "严禁拆分", "严禁切割")):
                warnings.append(
                    f"Slide #{idx} ({stype}): {cap_key} {cap_val!r} contains meta-filler; write substantive scientific figure content instead."
                )

        # Figure findings conciseness check ("只写什么实验得到了什么结论，不要长篇大论")
        if stype == "figure_full":
            findings = sl.get("findings", [])
            if len(findings) > 4:
                warnings.append(f"Slide #{idx} (figure_full): {len(findings)} findings may feel crowded (recommend 2–4).")
            for fi, f in enumerate(findings, start=1):
                if isinstance(f, dict):
                    exp_len = visual_char_len(f.get("experiment", ""))
                    conc_len = visual_char_len(f.get("conclusion", ""))
                    if exp_len > 24.0:
                        warnings.append(
                            f"Slide #{idx} finding #{fi}: experiment text is long ({exp_len:.0f} chars); keep to concise method name."
                        )
                    if conc_len > 38.0:
                        warnings.append(
                            f"Slide #{idx} finding #{fi}: conclusion text is long ({conc_len:.0f} chars); avoid long prose arguments."
                        )

        # General anti-prose check on content slides
        if stype not in ("cover", "section", "ending", "table", "comparison"):
            body_strs = _collect_body_strings(sl)
            for s in body_strs:
                if visual_char_len(s) > 46.0:
                    warnings.append(
                        f"Slide #{idx} ({stype}): item {s[:22]!r}... is overly long ({visual_char_len(s):.0f} chars); condense to concise '实验 → 结论'."
                    )
            total_chars = sum(visual_char_len(s) for s in body_strs)
            if total_chars > 185.0:
                warnings.append(
                    f"Slide #{idx} ({stype}): total body text ~{total_chars:.0f} chars exceeds concise limit (~180); move details to speaker notes."
                )

        if stype == "cards":
            cards = sl.get("cards", [])
            if not (2 <= len(cards) <= 6):
                warnings.append(f"Slide #{idx} (cards): recommended 2–4 cards (got {len(cards)}).")

        if stype == "table":
            headers = sl.get("headers", [])
            rows = sl.get("rows", [])
            if len(headers) > 7:
                warnings.append(f"Slide #{idx} (table): {len(headers)} columns may feel cramped (recommend <= 6).")
            if len(rows) > 8:
                warnings.append(f"Slide #{idx} (table): {len(rows)} rows may overflow vertically (recommend <= 7).")

    return warnings


def clear_existing_slides(prs: Presentation) -> None:
    """Safely remove any starter slides from the master template."""
    sldIdLst = prs.slides._sldIdLst
    for i in range(len(sldIdLst) - 1, -1, -1):
        rId = sldIdLst[i].rId
        prs.part.drop_rel(rId)
        del sldIdLst[i]


def build_deck(deck_path: Path, output_path: Path, template_path: Path, validate_only: bool = False) -> None:
    if not deck_path.exists():
        raise FileNotFoundError(f"Deck JSON not found: {deck_path}")
    if not template_path.exists():
        raise FileNotFoundError(f"Template PPTX not found: {template_path}")

    with deck_path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    warnings = validate_deck(data)
    for w in warnings:
        print(f"[WARN] {w}", file=sys.stderr)

    slides = data["slides"]
    meta = data.get("meta", {})
    if validate_only:
        print(f"[OK] Validated {len(slides)} slides ({len(warnings)} warning(s)).")
        return

    prs = Presentation(str(template_path))
    clear_existing_slides(prs)

    if meta.get("title"):
        prs.core_properties.title = str(meta["title"])
    if meta.get("author"):
        prs.core_properties.author = str(meta["author"])

    show_numbers = bool(meta.get("show_slide_numbers", True))
    number_format = str(meta.get("number_format", "{num:02d}"))

    for idx, sl in enumerate(slides, start=1):
        ctx = {
            "meta": meta,
            "slide_num": idx,
            "total_slides": len(slides),
            "show_slide_numbers": show_numbers,
            "number_format": number_format,
            "base_dir": deck_path.parent,
        }
        render_slide(prs, sl, ctx)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    print(f"[OK] Generated {output_path} ({len(slides)} slides, {len(warnings)} warning(s)).")


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a BUCT report PPTX from a declarative JSON deck spec.")
    parser.add_argument("deck_json", type=Path, help="Path to the input deck JSON file.")
    parser.add_argument("output_pptx", type=Path, nargs="?", help="Path to the output .pptx file.")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Override master .pptx template path.")
    parser.add_argument("--validate-only", action="store_true", help="Validate JSON without generating a .pptx.")
    args = parser.parse_args()

    if not args.validate_only and args.output_pptx is None:
        parser.error("output_pptx is required unless --validate-only is specified.")

    out = args.output_pptx or Path("unused.pptx")
    build_deck(args.deck_json, out, args.template, validate_only=args.validate_only)


if __name__ == "__main__":
    main()
