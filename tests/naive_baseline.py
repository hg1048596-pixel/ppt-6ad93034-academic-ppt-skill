#!/usr/bin/env python3
"""Naive baseline deck builder: pastes raw paper abstract/paragraphs into plain textboxes without notes or sources."""

from __future__ import annotations

import argparse
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--fulltext", required=True, help="Path to extracted fulltext.txt")
    ap.add_argument("--out", required=True, help="Output naive.pptx")
    ap.add_argument("--slides", type=int, default=8)
    args = ap.parse_args()

    txt = Path(args.fulltext).read_text(encoding="utf-8", errors="replace")
    chunks = [c.strip() for c in txt.split("=== [page ") if c.strip()]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    for i in range(args.slides):
        slide = prs.slides.add_slide(blank)
        tb_t = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12.0), Inches(0.8))
        tb_t.text_frame.text = f"Slide {i + 1}: Raw Paper Excerpt"
        tb_b = slide.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(12.0), Inches(5.6))
        tb_b.text_frame.word_wrap = True
        body_txt = chunks[i][:1400] if i < len(chunks) else "Summary text"
        tb_b.text_frame.text = body_txt
        for p in tb_b.text_frame.paragraphs:
            for r in p.runs:
                r.font.name = "Arial"
                r.font.size = Pt(14)

    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    prs.save(args.out)
    print(f"Wrote naive baseline deck: {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
