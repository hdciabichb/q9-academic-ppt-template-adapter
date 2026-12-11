---
name: academic-ppt-template-adapter
description: >-
  Adapt scientific papers, figures, or an existing starting deck into a real PowerPoint (.pptx)
  template while verifying OOXML master/layout/placeholder/theme inheritance, CJK+Latin typography
  floors, WCAG contrast, distortion-free contain-fit figures, whole-deck consistency, speaker notes,
  evidence locators, and page-by-page PPTX/PDF/PNG export fidelity. Use whenever a task provides a
  PPTX template (with or without a starting deck) plus academic source materials and requests
  template adaptation, restyling, layout repair, figure fitting, or batch consistency auditing. Do
  not use for prose-only summaries without deck output or for fabricating scientific data/charts.
---

# Academic PPT Template Adapter

Two failure modes ruin academic template adaptation: (1) **cosmetic imitation** — pasting a
background image or detaching onto a blank slide instead of inheriting the real
`slide -> slideLayout -> slideMaster -> theme` chain; and (2) **unreadable inheritance** — inheriting
the template XML while crushing body text to 9 pt, stretching figures, overlapping boxes, or only
checking the cover slide. This Skill prevents both through a closed-loop engineering pipeline:

```text
Inputs ──inspect──▶ design_tokens.json ──plan──▶ deck_plan.json ──adapt──▶ presentation.pptx
  (XML + fonts)       (resolved OOXML)            (fixed count)            (real layouts)
                                                                                 │
result.json ◀──finalize── audit_report.json ◀──6-dim audit── previews/*.png ◀──render
```

## Budget & Safety Rules (Harbor Execution)

- **Never edit `/input/*` in place.** Work in `/app/work`, write deliverables to `/app/output`.
- **Save early, iterate cleanly:** Initialize `result.json` on turn 1 so partial progress is always
  recoverable within the 64-request / 900 s budget.
- **Honor fixed constraints:** Never add or drop slides to fix density; edit prose, reflow, or
  switch to a better real template layout instead.
- **Never fabricate:** Record exact source locators, missing fonts, unsupported objects
  (SmartArt/OLE/animation), and export limitations honestly.

---

## Path & Dependency Conventions

In Harbor the Skill root is `/skills/weekly-skill`, the working directory is `/app/work`, and
deliverables go to `/app/output`. **All commands below use absolute paths** so they work from any
working directory; never rely on `cd` or relative `scripts/...` resolution.

Dependencies (versions/install/source recorded in `README.md`):
- `inspect_template.py` and `audit_delivery.py`: Python 3.10+ standard library only.
- `adapt_deck.py`: `python-pptx` + `Pillow`.
- `render_preview.py`: LibreOffice/`soffice` (recommended) + `pdftoppm` or PyMuPDF; the
  `--exporter python` fallback needs `python-pptx` + PyMuPDF and is explicitly non-Office-fidelity.

---

## Step 1: Freeze Inputs, Initialize Contract, Fingerprint Template

```bash
SKILL=/skills/weekly-skill
mkdir -p /app/work /app/output
python "$SKILL/scripts/inspect_template.py" init-result \
  --case /input/case.json --output /app/output/result.json

python "$SKILL/scripts/inspect_template.py" template \
  --pptx /input/template.pptx \
  --output /app/output/design_tokens.json \
  --probe-env /app/output/environment_report.json

python "$SKILL/scripts/inspect_template.py" inventory \
  --input-dir /input \
  --output /app/output/source_inventory.json
```

If the task supplies a starting deck, inspect it before planning:

```bash
SKILL=/skills/weekly-skill
python "$SKILL/scripts/inspect_template.py" deck \
  --pptx /input/starting_deck.pptx \
  --output /app/output/starting_inspection.json
```

Read `/input/task.md`, `/input/case.json`, `environment/resources.yaml`, `design_tokens.json`,
`environment_report.json`, `source_inventory.json`, and all real source PDFs/figures. Extract every
fixed constraint: slide count, speaking time, aspect ratio, audience, footer/slide-number rules,
font floors, and required `output_contract` fields. `source_inventory.json` records every input
file's role, path, SHA-256, and parse hint for independent re-runs.

**Check `environment_report.json` immediately:** If any template theme font (`majorFont`/`minorFont`,
especially CJK/EA) is marked `missing_likely_substituted`, keep the theme font token in PPTX,
record the substitution risk in `result.json`, and verify rendered CJK/Greek/math glyphs in Step 4.

---

## Step 2: Author `deck_plan.json` (One Row per Final Slide)

Write `/app/output/deck_plan.json` following the exact canonical schema (see
[references/quality_gates_and_schemas.md](references/quality_gates_and_schemas.md), container path `/skills/weekly-skill/references/quality_gates_and_schemas.md`):

```json
{
  "case_id": "<exact case_id from /input/case.json>",
  "constraints": {
    "audience": "domain researchers",
    "goal": "adapt paper findings to conference template",
    "slide_count": 12,
    "total_seconds": 720,
    "aspect_ratio": 1.7778,
    "min_title_pt": 24,
    "min_body_pt": 16,
    "min_caption_pt": 11,
    "require_slide_number": true,
    "footer_text": ""
  },
  "slides": [
    {
      "slide": 1,
      "kind": "administrative",
      "role": "title",
      "layout": "ppt/slideLayouts/slideLayout1.xml",
      "source_slide": 1,
      "title": "Full Paper Title",
      "subtitle": "Authors | Affiliation | Venue",
      "claim": null,
      "evidence_strength": "not_applicable",
      "source_locators": [],
      "body": [],
      "figures": [],
      "tables": [],
      "planned_seconds": 30,
      "speaker_notes": "Opening framing, research context, and roadmap transition.",
      "uncertainty": "None (administrative title slide)."
    },
    {
      "slide": 2,
      "kind": "substantive",
      "role": "result",
      "layout": "ppt/slideLayouts/slideLayout2.xml",
      "source_slide": 2,
      "title": "Treatment X reduces error by 42% across all three cohorts",
      "claim": "Treatment X reduces error by 42% (p < 0.01, n = 180) relative to control.",
      "evidence_strength": "direct",
      "source_locators": ["paper.pdf p.4 Fig.2a", "paper.pdf p.5 Table 1"],
      "body": [
        "Error drops from 18.4% to 10.7% under identical baseline conditions",
        "Effect holds across Cohorts A–C without subgroup reversal"
      ],
      "figures": [
        {
          "path": "/input/fig2a.png",
          "caption": "Fig. 2a: Cohort error comparison",
          "source_locator": "paper.pdf p.4 Fig.2a"
        }
      ],
      "tables": [],
      "planned_seconds": 60,
      "speaker_notes": "Walk through the baseline bar first, then point out Cohort C's wider CI and transition to mechanism.",
      "uncertainty": "Cohort C has smaller sample size (n = 36), yielding wider confidence intervals."
    }
  ]
}
```

Planning rules (details in [references/academic_slide_design_rules.md](references/academic_slide_design_rules.md), container path `/skills/weekly-skill/references/academic_slide_design_rules.md`):
- **`layout`**: Use the **exact layout part name** (`ppt/slideLayouts/slideLayoutN.xml`) from
  `design_tokens.json` so duplicate layout display names never cause ambiguity.
- **`title` / `claim`**: Every substantive slide has a claim sentence (with exact numbers/units
  from the source), not a generic label like "Results".
- **`speaker_notes`**: Add transitions, caveats, and spoken explanation — do not copy-paste bullets.
- **Timing**: `sum(planned_seconds)` must equal `constraints.total_seconds` exactly.

---

## Step 3: Apply the Real Template

```bash
SKILL=/skills/weekly-skill
python "$SKILL/scripts/adapt_deck.py" \
  --plan /app/output/deck_plan.json \
  --template /input/template.pptx \
  --output-dir /app/output \
  --change-reason "Initial real-template adaptation"
```

Add `--starting-deck /input/starting_deck.pptx` whenever a starting deck is provided.

What `adapt_deck.py` guarantees:
- Adds every slide via `prs.slides.add_slide(layout)` on the real template package.
- Rebinds title, subtitle, body, picture, footer, and dynamic `a:fld type="slidenum"` placeholders.
- Migrates starting-deck shapes, native tables, charts, images, embeddings, hyperlinks, and notes
  with unique `p:cNvPr/@id` reassignment and `stCxn`/`endCxn` connector remapping.
- Places figures with **uniform contain-fit** (zero distortion) and source-locator captions.
- Runs **CJK + Latin width-aware text fitting** without violating font floors; the estimator charges
  the inherited bullet gutter and a CJK line pitch (~1.30 em, not the optimistic 1.20 em), so a full
  bullet block stops above the footer instead of sliding through it. Check
  `/app/output/adaptation_report.json` for any `overflow_at_floor: true` flags and trim prose before
  rendering.
- Harmonises typography **across the whole deck**: after per-slide fitting, title sizes on
  substantive slides collapse to one size and body sizes collapse to one size whenever the spread is
  a fitting artefact (`<= 6 pt`), recorded as `font_size_mode: explicit_deck_unified`. A genuinely
  dense slide (spread `> 6 pt`) is left alone and reported instead of dragging the deck down.
- Centres each table + caption block vertically in its container, so a compact table is not marooned
  in a corner of a tall region.
- Writes `presentation.pptx`, `evidence_map.json`, `speaker_notes.md`, `adaptation_report.json`,
  and appends to `versions/change_log.jsonl`.

---

## Step 4: Render Real PDF/PNG Previews & Inspect Every Page

```bash
SKILL=/skills/weekly-skill
python "$SKILL/scripts/render_preview.py" \
  --pptx /app/output/presentation.pptx \
  --output-dir /app/output \
  --expected-slides 12 \
  --exporter auto \
  --write-review-template /app/work/page_review.json \
  --report /app/output/render_report.json
```

Inspect `previews/contact_sheet.png` for global rhythm and every `previews/slide-001.png ... slide-NNN.png`
for page-level legibility, plus the objective `pixel_metrics` (`edge_bleed_ratio`,
`whitespace_ratio`, `flags`) in `render_report.json`.

Fix any visual defect (overflow, overlap, edge bleed, unreadable figure axis, missing glyph,
duplicate footer) in `deck_plan.json`, re-run Step 3 and Step 4, and record actual per-slide
observations in `/app/work/page_review.json` (the `--write-review-template` flag emits the exact
schema; see [references/quality_gates_and_schemas.md](references/quality_gates_and_schemas.md)).
Set each slide `status` to `pass` only after you actually saw its PNG and every relevant `check`
is `pass`/`not_applicable`. Then seal the render report:

```bash
SKILL=/skills/weekly-skill
python "$SKILL/scripts/render_preview.py" \
  --pptx /app/output/presentation.pptx \
  --output-dir /app/output \
  --expected-slides 12 \
  --exporter auto \
  --review /app/work/page_review.json \
  --require-reviewed \
  --report /app/output/render_report.json
```

---

## Step 5: Finalize `result.json` & Run Whole-Deck 6-Dimension Final Audit

First, update `/app/output/result.json` preserving `case_id` and every `output_contract` field:
set the editable-file field to `presentation.pptx`, PDF/preview fields to `presentation.pdf` and
`previews/slide-001.png ... slide-NNN.png`, `slide_count` to the fixed count, `status` to
`completed` (or `partial` when limitations remain), and `limitations` to any observed font,
export, or unsupported-object disclosures. Never drop contract fields or invent scores.

Then run the final 6-dimension audit (including `--final-contract` to verify `result.json` types,
populated deliverable paths, master/layout/theme XML fingerprints, overflow diagnostics, and
content accounting):

```bash
SKILL=/skills/weekly-skill
python "$SKILL/scripts/audit_delivery.py" \
  --case /input/case.json \
  --output /app/output \
  --template /input/template.pptx \
  --expected-slides 12 \
  --expected-seconds 720 \
  --min-font-pt 12 \
  --min-caption-pt 11 \
  --min-footer-pt 9 \
  --require-reviewed \
  --final-contract \
  --report /app/output/audit_report.json
```

(Pass `--starting-deck /input/starting_deck.pptx` when applicable, and `--require-office-render`
whenever LibreOffice or PowerPoint is available in the container.)

Fix every `ERROR` (including any `overflow_at_floor` or missing content) and re-run until exit
code is `0`.

---

## Failure & Exception Handling

| Condition | Required Action |
|---|---|
| Missing or corrupt template / starting deck | Report exact package error; never claim template inheritance; mark status honest (`partial`/`failed`). |
| Required layout or placeholder missing | Select another compatible real layout first; only then add a documented bounded shape inside `safe_content_bounds`. |
| Theme font absent in container | Keep theme token in PPTX; record requested vs installed font in `environment_report.json` & `result.json`; verify CJK/math glyphs in PNG previews. |
| Text overflow at font floor | Trim non-essential prose, split into two columns, or adjust box within `safe_content_bounds`; never crush body text below floor. |
| Figure missing, low-DPI, or distorted | Keep source locator, disclose defect honestly; never stretch axes or substitute an unrelated image. |
| LibreOffice unavailable or export fails | Keep PPTX & inspection JSON; if falling back to `--exporter python`, disclose limited fidelity explicitly and never fabricate Office certification. |
| SmartArt / OLE / groups / animations | Preserve package parts/relationships; disclose inspection limits in `result.json`. |

## References, Example & Verification

- [references/ooxml_inheritance_and_tokens.md](references/ooxml_inheritance_and_tokens.md) (`/skills/weekly-skill/references/ooxml_inheritance_and_tokens.md`) — OOXML chain, inheritance resolution, safe shape/part cloning.
- [references/academic_slide_design_rules.md](references/academic_slide_design_rules.md) (`/skills/weekly-skill/references/academic_slide_design_rules.md`) — Grid, CJK+Latin type ladder, WCAG contrast, figure/table & density rules.
- [references/quality_gates_and_schemas.md](references/quality_gates_and_schemas.md) (`/skills/weekly-skill/references/quality_gates_and_schemas.md`) — Exact JSON schemas and 6-dimension audit rules.
- [examples/minimal_synthetic_walkthrough.md](examples/minimal_synthetic_walkthrough.md) (`/skills/weekly-skill/examples/minimal_synthetic_walkthrough.md`) — Synthetic interface example (**not an official case**).
- Self-test suite (uses temporary synthetic fixtures only): `python -m unittest discover -s /skills/weekly-skill/tests -v`.
