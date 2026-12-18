# Exception Catalogue and Deterministic Handling

When encountering degraded inputs, missing tools, or compliance warnings, follow these rules and never fabricate missing data or software state.

| Exception Code | Trigger | Deterministic Handling in `pptkit.py` / Agent | Output Status & Reporting |
|---|---|---|---|
| `missing_template` | No `target-template.pptx` (or template path unreadable) in `generate`/`adapt` mode | Fall back to `python-pptx` default 16:9 presentation; record exception | `completed` or `partial` + `exceptions[]` entry |
| `missing_base_deck` | `edit` mode requested without a valid `starting-deck.pptx` | Abort build cleanly (`exit 2`) and write `result.json` with `status: "failed"` | `failed` + explicit `exceptions[]` |
| `missing_source` / `empty_pdf_text` | Source PDF missing or page yields `<30` chars | Attempt OCR if `tesseract` is installed; otherwise rely on `material.json` / readable files and note gap | `partial` if core material absent; list in `uncertainty[]` |
| `missing_figure` | Planned `image.path` does not exist or failed extraction | Skip image placement cleanly (do not insert broken/placeholder graphic); record exception | Flagged in `build_report.json` & `exceptions[]` |
| `raster_only_figure` | Figure in PDF is an embedded bitmap without vector/tabular numbers | Embed cropped figure with locator and caption; do not hallucinate intermediate coordinates | Record in `uncertainty[]` |
| `slot_shortage` | Selected layout lacks body/content placeholder or table/image collides | Fall back to computed content-area textbox (`6%/20%/88%/68%`) or split bullets across slides | Flagged in `build_report.json` & `exceptions[]` |
| `overflow_risk` | Estimated paragraph height exceeds shape height even at minimum font size (14pt body / 20pt title) | Shrink font in 2pt steps down to floor, flag `overflow_risk` in `compliance_checks`; agent should tighten bullets | `warn` in `compliance_checks` (fix before final submit if possible) |
| `unverified_number` | Numeric token on slide not found in source corpus | Report exact slide + token in `compliance_checks.number_verification` | `warn`; agent must verify against paper and fix or explain |
| `unverified_quote` | Source `quote` does not match source corpus after normalization | Report exact slide + locator in `compliance_checks.quote_verification` | `warn`; agent must paste verbatim substring |
| `font_substitution` | Theme fonts missing locally / substituted in rendered PDF | Keep template font refs intact; compare `fc-list` / PDF font list vs theme fonts | `warn` in `compliance_checks.render` + `exceptions[]` |
| `export_failed` | `soffice` / LibreOffice missing, timed out, or failed PDF/PNG export | Preserve valid `presentation.pptx` and all JSON/MD deliverables; record error | `status: "partial"` + `exceptions[]` |
| `renderer_bounds_violation` | PDF text span extends outside page bounds (`>2pt` margin) | Flag `fail` in `compliance_checks.render`; agent must shorten or split content | `fail` until resolved |
