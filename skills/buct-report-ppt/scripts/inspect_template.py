#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10,<3.14"
# dependencies = [
#   "python-pptx>=1.0.0",
# ]
# ///
"""Inspect a PowerPoint template's canvas size, theme colors/fonts, layouts, and placeholders."""

from __future__ import annotations

import argparse
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pptx import Presentation

DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "resources" / "template.pptx"


def inspect_template(path: Path) -> None:
    if not path.exists():
        raise FileNotFoundError(f"Template not found: {path}")

    prs = Presentation(str(path))
    print(f"Template: {path}")
    print(
        f"Slide Size: {prs.slide_width.inches:.4f}\" x {prs.slide_height.inches:.4f}\" "
        f"({prs.slide_width.cm:.2f}cm x {prs.slide_height.cm:.2f}cm, ratio={prs.slide_width / prs.slide_height:.4f})"
    )

    with zipfile.ZipFile(path, "r") as z:
        if "ppt/theme/theme1.xml" in z.namelist():
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            root = ET.fromstring(z.read("ppt/theme/theme1.xml"))
            clr = root.find(".//a:clrScheme", ns)
            if clr is not None:
                print(f"\nTheme Color Scheme: {clr.attrib.get('name', '')}")
                for child in clr:
                    tag = child.tag.split("}")[-1]
                    sub = list(child)[0] if len(child) else None
                    val = (sub.attrib.get("val") or sub.attrib.get("lastClr")) if sub is not None else ""
                    print(f"  {tag:10s}: {val}")

        layout_colors = {}
        for i in range(1, len(prs.slide_layouts) + 1):
            lname = f"ppt/slideLayouts/slideLayout{i}.xml"
            if lname in z.namelist():
                ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                root = ET.fromstring(z.read(lname))
                clrs = sorted({"#" + e.attrib.get("val", "") for e in root.findall(".//a:srgbClr", ns)})
                layout_colors[i - 1] = clrs

    print(f"\nSlide Layouts ({len(prs.slide_layouts)} total):")
    for idx, layout in enumerate(prs.slide_layouts):
        clrs = layout_colors.get(idx, [])
        imgs = [r.target_ref for r in layout.part.rels.values() if "image" in r.reltype]
        print(
            f"  [{idx:2d}] {layout.name!r:18s} | shapes={len(layout.shapes):2d} "
            f"| placeholders={len(layout.placeholders):2d} | imgs={len(imgs)} | colors={clrs}"
        )

    print(f"\nExisting Slides in Template: {len(prs.slides)}")
    for idx, sl in enumerate(prs.slides, start=1):
        print(f"  Slide {idx}: layout={sl.slide_layout.name!r}, shapes={len(sl.shapes)}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect a .pptx template's layouts and theme.")
    parser.add_argument("template", type=Path, nargs="?", default=DEFAULT_TEMPLATE, help="Path to .pptx template.")
    args = parser.parse_args()
    inspect_template(args.template)


if __name__ == "__main__":
    main()
