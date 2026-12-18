---
name: weekly-skill
description: Academic PPT generation and editing from papers/materials with strict template inheritance, page-level source/evidence mapping, non-cropped figure placement, edit preservation, and LibreOffice PDF/PNG export verification.
---

# Academic Presentation Generation and Editing (`weekly-skill`)

Generate or edit editable academic slide decks (`.pptx`) from scientific papers and study materials while preserving template masters/themes, binding every slide claim/number/figure to verifiable source locators, and validating rendered PDF/PNG exports.

## When to Use / Boundaries

- **Use** when tasked with generating a new academic talk deck from a paper/materials, or editing/adapting an existing `starting-deck.pptx` against a `target-template.pptx` and `slide-workorder.json` (group meeting, thesis defense, conference talk, proposal review).
- **Do not use** for open-ended literature review, statistical re-analysis/data plotting of raw datasets from scratch, prose polishing of papers, or fabricating missing scientific data/figures.

## Inputs & Outputs

- **Inputs** (under `/input` by default): `case.json`, `material.json`, `task.md`, `artifacts/slide-workorder.json`, `target-template.pptx`, `starting-deck.pptx` (for edit/adapt), and source PDF/text/figure files.
- **Work directory**: `/app/work` (extracted pages, figure crops, `inspect.json`, `deck_plan.json`, `build_report.json`).
- **Final outputs** (under `/app/output`):
  - `presentation.pptx` — editable native deck inheriting template masters/layouts/theme
  - `presentation.pdf` and `preview/slide_NN.png` — real rendered previews
  - `result.json` — full `output_contract` JSON (`case_id`, `status`, `editable_source`, `export_artifact`, `content_map`, `compliance_checks`, `exceptions`, plus `uncertainty`, `version`, `change_log`)
  - `content_map.json`, `claim_source.md`, `timing.md`, `change_log.md`, `change_log.jsonl`, `compliance_checks.json`, `deck_plan.json`, and `diff/slide_diff.md` (in edit mode)

## Mandatory Workflow (Budget: 64 model calls / 900s)

Locate `SKILL_DIR` (the directory containing this `SKILL.md`, normally `/skills/weekly-skill`). Run deterministic tooling rather than writing ad-hoc scripts.

### Step 1: Inspect all inputs and extract sources (1 call)

```bash
SKILL_DIR=/skills/weekly-skill
python3 "$SKILL_DIR/scripts/pptkit.py" inspect --input /input --work /app/work --output /app/output
```

Read `/input/task.md` (if present) and the printed `inspect` summary. Inspect only the relevant extracted text pages under `/app/work/source/<stem>/page_NNN.txt` using `sed -n` (e.g., abstract, method, main results/tables, limitations) and visually inspect candidate extracted figures under `/app/work/figures/` if needed. Do **not** guess numbers or content from domain labels or filenames.

### Step 2: Author `/app/work/deck_plan.json` in ONE write

Follow `references/deck_plan_schema.md` and `references/method_and_rules.md`:
1. **Exact contract & mode**: Match `mode` (`generate` | `edit` | `adapt`), `target_slide_count`, `audience`, `language`, `duration_min`, `footer_text`, and `case_id` from `case.json` / `slide-workorder.json`.
2. **Claim-style titles & low density**: One core claim per slide title; at most 5 concise bullets (`<=25` English words or `<=45` CJK chars per bullet); never paste raw paper paragraphs.
3. **Strict factual fidelity**: Copy all numbers, units, and metric names verbatim from extracted source text/tables. Never round by memory or invent data.
4. **Figures & tables**: Only reference real extracted/provided image files (never invent curves or placeholder graphics). Only redraw a chart/table from explicit numbers in the paper/material, and declare it in `sources` + `notes`.
5. **Mandatory evidence & notes**: Every non-title slide must include `notes` (spoken script + transition) and at least one `sources` entry (`kind`, `locator`, verbatim `quote` present in the source text). `time_sec` across slides must sum within `±15%` of `duration_min * 60`.
6. **Edit / adapt mode**: Reference untouched slides with `keep_slide` (1-based) and no `edits` so their XML remains byte-identical; for modified/added/deleted slides, supply explicit `edits` and `change_reason`.

### Step 3: Build, export, check, and finalize (1–3 calls)

```bash
python3 "$SKILL_DIR/scripts/pptkit.py" run \
  --plan /app/work/deck_plan.json \
  --input /input --work /app/work --output /app/output
```

Produce a complete first deliverable early (within ~1/3 of budget), then fix any `fail` or actionable `warn` reported by `run` (e.g., `number_verification`, `quote_verification`, `overflow`, `slide_count`, `render`) and re-run at most 3 times. Each re-run automatically versions previous builds under `/app/output/versions/` and logs `change_log.jsonl`.

### Step 4: Verify contract & honest reporting

Inspect `/app/output/result.json` (and `/app/output/preview/slide_NN.png` when available) to confirm:
- All fields required by `output_contract` exist and match `case_id`.
- Any missing template, missing/raster-only figures, font substitution, overflow warning, or export failure is faithfully recorded in `exceptions` and `uncertainty` (see `references/exceptions.md`). Never fabricate missing software state, data, or scores.

## Exception Handling Quick Reference

| Condition | Action | Required Recording |
|---|---|---|
| Missing `target-template.pptx` | Fall back to default 16:9 `python-pptx` deck | `exceptions`: `missing_template`, status note |
| Missing PDF or missing figure | Omit missing figure, build text/table slide instead | `exceptions`: `missing_figure` / `missing_source` |
| Raster-only figure (cannot extract numbers) | Embed cropped raster figure with caption/locator only | `uncertainty`: note values are visual/non-tabular |
| Template slot shortage | Fall back to content-area textbox or split slide; flag | `compliance_checks` + `exceptions`: `slot_shortage` |
| Missing system fonts in PDF export | Keep template font refs; detect substitution in PDF | `exceptions`: `font_substitution` |
| Slide count exceeds workorder limit | Merge secondary points; never exceed `target_slide_count` | Adjust plan before final `run` |
| LibreOffice export fails / unavailable | Retain valid `presentation.pptx` and `result.json` | `status: "partial"`, `exceptions`: `export_failed` |
