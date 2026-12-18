#!/usr/bin/env python3
"""Create local synthetic test fixtures (template, starting-deck, workorder, case.json, material.json)."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor


def build_template(path: Path) -> None:
    prs = Presentation()

    # Set theme-like subtle accent / font on master txStyles? Keep default theme intact, add sample slide with footer
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Template Sample Title"
    slide.placeholders[1].text = "Template sample body bullet"

    # Add footer text in footer placeholder or bottom textbox so inspect detects footer_candidates
    ftr_found = False
    for ph in slide.placeholders:
        if "FOOTER" in str(ph.placeholder_format.type).upper():
            ph.text_frame.text = "Group Meeting | Academic Lab"
            ftr_found = True
            break
    if not ftr_found:
        tb = slide.shapes.add_textbox(Inches(0.6), Inches(7.0), Inches(8.0), Inches(0.35))
        tb.text_frame.text = "Group Meeting | Academic Lab"
        for p in tb.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(10)
                r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))


def build_starting_deck(tmpl_path: Path, out_path: Path) -> None:
    prs = Presentation(str(tmpl_path))
    for sldId in list(prs.slides._sldIdLst):
        prs.part.drop_rel(sldId.rId)
        prs.slides._sldIdLst.remove(sldId)

    # Slide 1: Title
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Attention Is All You Need"
    if len(s1.placeholders) > 1:
        s1.placeholders[1].text = "Vaswani et al. (NeurIPS 2017) | Group Meeting Draft"

    # Slide 2: Background
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Recurrent models bottleneck sequence parallelization"
    s2.placeholders[1].text = "Sequential hidden-state dependency prevents parallelization across training examples\nLong-range dependencies require O(n) sequential operations in RNNs"
    s2.notes_slide.notes_text_frame.text = "Recurrent models process tokens sequentially."

    # Slide 3: Old slide to be deleted in edit test
    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = "Outdated Background Slide (To Remove)"
    s3.placeholders[1].text = "Legacy conv-seq2seq overview"
    s3.notes_slide.notes_text_frame.text = "Will be removed in v2."

    # Slide 4: Result slide with outdated/wrong number to be corrected in edit test
    s4 = prs.slides.add_slide(prs.slide_layouts[1])
    s4.shapes.title.text = "Transformer achieves strong translation quality"
    s4.placeholders[1].text = "WMT 2014 English-to-German: 27.1 BLEU (outdated draft number)\nWMT 2014 English-to-French: 41.8 BLEU"
    s4.notes_slide.notes_text_frame.text = "Check Table 2 numbers before final talk."

    prs.save(str(out_path))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-input", required=True, help="Target synthetic /input directory")
    args = ap.parse_args()

    in_dir = Path(args.out_input)
    art_dir = in_dir / "artifacts"
    art_dir.mkdir(parents=True, exist_ok=True)

    tmpl = art_dir / "target-template.pptx"
    start = art_dir / "starting-deck.pptx"
    build_template(tmpl)
    build_starting_deck(tmpl, start)

    case_json = {
        "case_id": "LOCAL-TEST-1",
        "title": "Academic Presentation Generation and Editing (Local Self-Test)",
        "mode": "generate",
        "output_contract": [
            "case_id",
            "status",
            "editable_source",
            "export_artifact",
            "content_map",
            "compliance_checks",
            "exceptions",
        ],
    }
    workorder = {
        "case_id": "LOCAL-TEST-1",
        "mode": "generate",
        "audience": "组会",
        "duration_min": 10,
        "target_slide_count": 8,
        "language": "zh",
        "footer_text": "Group Meeting | Vaswani et al. (2017)",
        "template": "artifacts/target-template.pptx",
        "base_deck": "artifacts/starting-deck.pptx",
        "requirements": [
            "覆盖研究问题、核心方法、主要翻译结果、消融实验与局限/结论",
            "保留模板母版与页脚风格，图片按原比例嵌入不裁剪",
            "每页包含讲稿备注与论文原文定位",
        ],
    }
    material = {
        "paper_pdf": "paper.pdf",
        "title": "Attention Is All You Need",
        "authors": "Ashish Vaswani et al., 2017",
        "venue": "NeurIPS 2017",
    }

    (in_dir / "case.json").write_text(json.dumps(case_json, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (in_dir / "material.json").write_text(json.dumps(material, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (art_dir / "slide-workorder.json").write_text(json.dumps(workorder, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Created fixtures in {in_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
