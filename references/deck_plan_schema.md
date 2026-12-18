# `deck_plan.json` Schema Reference

Write `/app/work/deck_plan.json` as a single valid UTF-8 JSON object.

## Top-Level Fields

| Field | Type | Required | Description |
|---|---|---|---|
| `case_id` | string | Yes | Exact `case_id` from `/input/case.json` or `slide-workorder.json`. |
| `mode` | string | Yes | One of `"generate"`, `"edit"`, or `"adapt"`. |
| `template` | string | No | Path (relative to `--input` or absolute) to `target-template.pptx`. Auto-detected if omitted. |
| `base_deck` | string | Edit/Adapt | Path to `starting-deck.pptx` (required for `edit` mode; auto-detected if omitted). |
| `audience` | string | Yes | Target audience from workorder (e.g., `"组会"`, `"评审专家"`, `"同行"`). |
| `language` | string | Yes | Output slide language (`"zh"`, `"en"`, etc.). |
| `duration_min` | number | Yes | Total talk duration in minutes. |
| `target_slide_count` | integer | Yes | Exact requested total slide count. |
| `footer_text` | string | No | Footer text; falls back to template sample footer text if omitted. |
| `show_source_line` | boolean | No | Default `true`. Renders a 9pt `来源/Source: ...` line above the footer on non-title slides. |
| `revision_note` | string | No | Short description of this build/revision recorded in `change_log.jsonl`. |
| `exceptions` | array | No | Pre-identified exceptions `[{"code": "...", "severity": "warn\|error", "message": "...", "slide": null\|int}]`. |
| `uncertainty` | array | No | List of honest uncertainties or limitations `["..."]`. |
| `slides` | array | Yes | Ordered list of slide objects (length must match `target_slide_count` when specified). |

## Slide Object Fields

| Field | Type | Required | Description |
|---|---|---|---|
| `id` | string | Yes | Stable slide identifier (e.g., `"S1"`, `"S4_results"`). |
| `role` | string | Yes | Narrative role: `"title"`, `"motivation"`, `"problem"`, `"background"`, `"method"`, `"results"`, `"ablation"`, `"comparison"`, `"discussion"`, `"limitations"`, `"conclusion"`, `"appendix"`. |
| `layout` | string \| int | No | Layout name (exact or substring, case-insensitive) or 0-based layout index. Auto-selected by `role` if omitted. |
| `keep_slide` | integer | Edit mode | 1-based slide index in `base_deck` to reuse/keep. Omit for newly added slides. |
| `title` | string | Yes (for new) | Claim-oriented slide headline. Omit or leave unchanged on untouched `keep_slide`. |
| `subtitle` | string | No | Subtitle (typically used on `role: "title"`). |
| `bullets` | array | No | List of strings or nested lists (nested list increases indent level by 1). |
| `image` | object | No | `{"path": "...", "caption": "...", "source": "..."}` or `{"pdf": "...", "page": 1, "clip": [x0,y0,x1,y1], "caption": "...", "source": "..."}`. |
| `table` | object | No | `{"header": ["Col1", ...], "rows": [["v1", ...], ...], "source": "..."}`. Keep `<=12` rows. |
| `notes` | string | Yes (non-title) | Spoken speaker notes & transition cues. |
| `time_sec` | number | Yes | Planned speaking time in seconds. Sum across slides must be within `±15%` of `duration_min * 60`. |
| `sources` | array | Yes (non-title) | List of evidence objects: `{"kind": "section\|figure\|table\|page\|material\|deck_slide", "locator": "...", "quote": "..."}`. `quote` should be a verbatim substring from source text for automated verification. |
| `edits` | array | Edit mode | Operations applied to a `keep_slide` (see below). If `edits` is empty/omitted on a `keep_slide`, that slide's XML is left byte-identical. |
| `change_reason` | string | Edit mode | Why this slide was kept, edited, added, or adapted. |

## Edit Operations (`edits[]` on a `keep_slide`)

1. `{"op": "replace_text", "find": "old text", "replace": "new text"}` — Run-preserving replacement across text shapes (and optionally notes if `"include_notes": true`).
2. `{"op": "set_title", "text": "New claim title"}` — Updates the title placeholder text without altering theme/font formatting.
3. `{"op": "set_bullets", "bullets": [...]}` — Replaces body placeholder/textbox paragraphs while preserving layout styling.
4. `{"op": "set_notes", "text": "..."}` — Replaces speaker notes text (source summary is appended automatically).
5. `{"op": "replace_image", "path": "...", "caption": "...", "source": "..."}` — Replaces existing picture on the slide (contain-fit, non-cropped) or inserts into picture/content box.
