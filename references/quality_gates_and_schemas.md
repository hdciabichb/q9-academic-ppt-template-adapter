# Quality Gates and Canonical Schemas

All scripts in `scripts/` share these exact schemas. Zero field-name drift is permitted.

## 1. Canonical `/app/output/` Artifact Tree

```text
/app/output/
├── result.json                  # Preserves case_id + every output_contract field
├── presentation.pptx            # Final editable PPTX inheriting real template
├── presentation.pdf             # Genuine PDF exported from exact final PPTX
├── previews/
│   ├── slide-001.png ... slide-NNN.png
│   └── contact_sheet.png        # Whole-deck visual consistency grid
├── design_tokens.json           # Resolved template masters, layouts, bounds, fonts, colors
├── environment_report.json      # Discovered tools & system font availability
├── source_inventory.json        # Input files, roles, paths, SHA-256, parse limitations
├── starting_inspection.json     # Present when starting_deck.pptx is supplied
├── deck_plan.json               # Exact one-row-per-slide plan
├── evidence_map.json            # Per-slide claims, source locators, uncertainty
├── speaker_notes.md             # Full deck speaking script & timing
├── adaptation_report.json       # Layout bindings, fit diagnostics, figure math
├── final_inspection.json        # Full OOXML inspection of final PPTX
├── render_report.json           # Export commands, hashes, pixel metrics, page review
├── audit_report.json            # 6-dimension whole-deck audit result
└── versions/
    └── change_log.jsonl         # Append-only build & fix history
```

## 2. `deck_plan.json` Schema

Top-level object:
- `case_id`: exact `case_id` from `/input/case.json`.
- `constraints`: `{audience, goal, slide_count, total_seconds, aspect_ratio, min_title_pt, min_body_pt, min_caption_pt, require_slide_number, footer_text}`.
- `slides`: ordered array `1..slide_count`, each entry containing:
  - `slide` (int, 1-based), `kind` (`"administrative"` | `"substantive"`), `role` (string),
  - `layout` (exact layout part name from `design_tokens.json`, e.g. `"ppt/slideLayouts/slideLayout2.xml"`),
  - `source_slide` (optional int when migrating `--starting-deck`),
  - `title` (string), `subtitle` (optional string),
  - `claim` (`null` if `administrative`, non-empty claim sentence if `substantive`),
  - `evidence_strength` (`"not_applicable"` if `administrative`; else `"direct"` | `"supported"` | `"inferred"` | `"speculative"`),
  - `source_locators` (`[]` if `administrative`; else non-empty list of `"file p.X Fig.Y"` locators),
  - `body` (list of strings or `{text, level, bold}`), `columns` (optional list of `{heading, bullets}`),
  - `figures` (list of `{path, caption, source_locator, crop?}`),
  - `tables` (list of `{headers, rows, caption, source_locator}`),
  - `planned_seconds` (positive number; sum must equal `constraints.total_seconds`),
  - `speaker_notes` (non-empty string), `uncertainty` (non-empty string).

## 3. `page_review.json` Schema (Input to `render_preview.py --review`)

```json
{
  "slides": [
    {
      "slide": 1,
      "status": "pass",
      "observations": "Title centered in ctrTitle placeholder; subtitle clean; no edge bleed.",
      "checks": {
        "layout": "pass",
        "bounds": "pass",
        "fonts": "pass",
        "colors": "pass",
        "figures": "not_applicable",
        "footer": "pass",
        "notes_sources": "pass",
        "export_consistency": "pass"
      }
    }
  ]
}
```

Allowed `checks` values: `"pass"`, `"fail"`, `"unknown"`, `"not_applicable"`.
If `status == "pass"`, every check must be `"pass"` or `"not_applicable"`.

## 4. Six-Dimension Whole-Deck Audit Gate (`scripts/audit_delivery.py`)

| Dimension | Error Conditions (Exit 1) | Warning Conditions (Review) |
|---|---|---|
| 1. Template & Inheritance | Unknown layout, altered theme SHA-256, altered slide size, duplicate shape IDs, broken rels, bad notes reverse rel | — |
| 2. Bounds & Consistency | Shape outside slide bounds, pairwise shape overlap > 12% | Shape within 0.15 in of edge, overlap 4–12%, cross-layout title `y` drift > 0.15 in |
| 3. Typography & Contrast | Resolved body/table font < `--min-font-pt` (12), caption < `--min-caption-pt` (11), footer/slide-number < `--min-footer-pt` (9), WCAG contrast < 3.0:1 | Title < 24 pt, WCAG contrast 3.0–4.5:1, missing theme font, title size drift > 6 pt |
| 4. Figures & Data | Aspect distortion > 3% | Effective DPI < 100, starting-deck media hash not carried over |
| 5. Narrative & Evidence | Wrong slide count, wrong seconds sum, missing claim/locators/notes | Notes > 85% lexical overlap with visible slide text |
| 6. Export & Contract | Missing/invalid PDF or PNGs, stale PPTX/PDF SHA-256 in `render_report.json`, missing `result.json` contract fields, missing/bad `change_log.jsonl` | Unreviewed render (`status != "pass"` when `--require-reviewed` omitted) |
