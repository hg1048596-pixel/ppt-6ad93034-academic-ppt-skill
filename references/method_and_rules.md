# Academic Slide Design Method and Verification Rules

## 1. Narrative Spine & Slide-Order Planning

Organize slides around a clear scientific argument rather than mirroring paper section order mechanically:
1. **Title** (`role: "title"`): Paper title, authors/venue/year, presenter/occasion.
2. **Problem & Motivation** (`problem` / `motivation`): What gap exists, why existing approaches fail, core hypothesis.
3. **Method / Architecture** (`method`): Distill mechanism into 3–5 concrete steps/modules plus the key figure if available.
4. **Main Quantitative Results** (`results` / `comparison`): Lead with the primary benchmark result and exact baseline delta.
5. **Ablations / Mechanism Evidence** (`ablation` / `analysis`): Why the method works (component breakdown, scaling, efficiency).
6. **Limitations & Conclusion** (`limitations` / `conclusion`): Honest failure modes, scope boundaries, and 2–3 takeaway claims.

Adapt depth to the requested `audience` and `duration_min`:
- **Group meeting (`组会`)**: Emphasize method details, ablations, failure cases, and reproducibility.
- **Proposal / Review (`评审` / `答辩`)**: Lead early with significance, key quantitative gains, and clear boundaries.
- **Peer conference talk (`同行`)**: Fast motivation, crisp problem formulation, headline table/figure, key insight.

## 2. Claim-Style Titles & Slide Density Limits

- **Titles express claims, not topic labels**: Prefer `"Self-attention reaches 28.4 BLEU on WMT14 EN-DE without recurrence"` over `"Experimental Results"`.
- **Density constraints**:
  - `<= 5` bullets per slide (`check` warns above `6`).
  - `<= 25` English words or `<= 45` CJK characters per bullet (`check` warns when exceeded).
  - Never paste raw multi-sentence paper paragraphs into slide textboxes; put extended explanation in `notes`.
- **Pacing**: Allocate `time_sec` per slide proportional to complexity (`~45–90s` per content slide, `~20–30s` for title), summing within `±15%` of `duration_min * 60`.

## 3. Evidence Mapping & Numerical Fidelity

- **Zero fabrication**: Every number, metric, unit, dataset name, and model variant on a slide must match the extracted source text or input JSONs verbatim.
- **Verbatim quotes**: Include at least one `sources` entry per non-title slide with an exact `locator` (e.g., `"Section 5.1, Table 2, p.8"`) and a verbatim `quote` copied from `/app/work/source/<stem>/page_NNN.txt` so `pptkit.py check` can verify `quote_verification`.
- **Visible source line**: Keep `show_source_line: true` so every content slide displays `来源/Source: <locators>` cleanly above the footer without crowding the body.

## 4. Figures, Tables, and Template Preservation

- **Never crop or invent figures**: Embed only real extracted/provided figures via contain-fit scaling (`cropped=false`). Never use `placeholder.insert_picture()` (which center-crops mismatched aspect ratios).
- **Redrawing rules**: Only generate/redraw a table or chart from explicit numeric values present in the paper/materials; explicitly label redrawn data with the exact source table/page. If a figure is a raster bitmap without underlying numeric tables, embed the cropped figure as-is and note `"raster figure; values not re-tabulated"` in `uncertainty`.
- **Strict template inheritance**:
  - Never overwrite theme fonts (`+mn-lt`, `+mj-lt`) or theme colors on placeholders; inherit from the template's SlideMaster/SlideLayout.
  - Only adjust font size downwards in 2pt steps when overflow estimation triggers (floor: 14pt body, 20pt title).
- **Edit mode discipline**:
  - Reuse untouched slides via `keep_slide` with no `edits` so their XML stays canonical-identical to `starting-deck.pptx`.
  - Document every modification, addition, and deletion with `change_reason`.
