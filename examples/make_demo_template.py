#!/usr/bin/env python3
"""Generate a clean 16:9 native PPTX (and optional POTX) demo template for offline testing."""

from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

CONTENT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
PPTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
POTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"


def build_demo_template(out_pptx: Path, out_potx: Path | None = None) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Adapt default 4:3 placeholder geometry cleanly to 16:9 widescreen (preserving top & height explicitly!)
    scale_x = 13.333 / 10.0
    for li, layout in enumerate(prs.slide_masters[0].slide_layouts):
        for ph in layout.placeholders:
            old_l, old_t, old_w, old_h = ph.left, ph.top, ph.width, ph.height
            if old_l is not None and old_w is not None and old_t is not None and old_h is not None:
                ph.left = int(round(old_l * scale_x))
                ph.width = int(round(old_w * scale_x))
                ph.top = old_t
                ph.height = old_h
            elif li == 0 and ph.placeholder_format.idx == 0:
                ph.left, ph.top, ph.width, ph.height = Inches(0.8), Inches(1.8), Inches(11.73), Inches(1.8)
            elif li == 0 and ph.placeholder_format.idx == 1:
                ph.left, ph.top, ph.width, ph.height = Inches(1.2), Inches(3.9), Inches(10.93), Inches(1.4)
            elif ph.placeholder_format.idx == 0:
                ph.left, ph.top, ph.width, ph.height = Inches(0.6), Inches(0.35), Inches(12.13), Inches(1.05)
            elif ph.placeholder_format.idx == 1:
                ph.left, ph.top, ph.width, ph.height = Inches(0.6), Inches(1.60), Inches(12.13), Inches(5.15)

    # Add one placeholder demo slide (build_deck.py mode='new' discards sample slides while retaining master/layouts)
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "Template Sample Cover (Discarded in New Mode)"
    if len(s0.placeholders) > 1:
        s0.placeholders[1].text = "Master & layouts preserved automatically"

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    if out_potx is not None:
        buf = BytesIO()
        with ZipFile(out_pptx) as src, ZipFile(buf, "w") as dst:
            ct = etree.fromstring(src.read("[Content_Types].xml"))
            for ov in ct.findall(f"{CONTENT_NS}Override"):
                if ov.get("ContentType") == PPTX_TYPE:
                    ov.set("ContentType", POTX_TYPE)
            for name in src.namelist():
                dst.writestr(name, etree.tostring(ct) if name == "[Content_Types].xml" else src.read(name))
        out_potx.parent.mkdir(parents=True, exist_ok=True)
        out_potx.write_bytes(buf.getvalue())


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("out_pptx", type=Path)
    ap.add_argument("--potx", type=Path, default=None)
    args = ap.parse_args()
    build_demo_template(args.out_pptx, args.potx)
    print(f"Created template: {args.out_pptx}" + (f" and {args.potx}" if args.potx else ""))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
