# Minimal Synthetic Interface Walkthrough

> **Notice:** This is a **synthetic 2-slide interface example** created solely to demonstrate CLI
> invocation, JSON schemas, and expected output structure. It is **not** a competition case and does
> **not** represent official Harbor evaluation results.

## 1. Synthetic Inputs (`/input/`)

- `/input/case.json`:
```json
{
  "case_id": "synthetic-demo-001",
  "output_contract": {
    "status": {"type": "string"},
    "presentation_pptx": {"type": "string"},
    "presentation_pdf": {"type": "string"},
    "previews": {"type": "array"},
    "limitations": {"type": "array"}
  }
}
```
- `/input/template.pptx`: A real 16:9 template containing `ppt/slideLayouts/slideLayout1.xml`
  (Title Slide) and `ppt/slideLayouts/slideLayout2.xml` (Title and Content).
- `/input/fig1.png`: A synthetic 1200×750 chart image.

## 2. Step-by-Step Commands

```bash
# Paths are absolute for Harbor execution (Skill root /skills/weekly-skill).
SKILL=/skills/weekly-skill

# Step 1: Initialize result.json, fingerprint template + environment, inventory inputs
python "$SKILL/scripts/inspect_template.py" init-result \
  --case /input/case.json --output /app/output/result.json

python "$SKILL/scripts/inspect_template.py" template \
  --pptx /input/template.pptx \
  --output /app/output/design_tokens.json \
  --require-aspect 1.7778 \
  --probe-env /app/output/environment_report.json

python "$SKILL/scripts/inspect_template.py" inventory \
  --input-dir /input \
  --output /app/output/source_inventory.json

# Step 2: Author /app/output/deck_plan.json (shown below)

# Step 3: Apply real template
python "$SKILL/scripts/adapt_deck.py" \
  --plan /app/output/deck_plan.json \
  --template /input/template.pptx \
  --output-dir /app/output \
  --change-reason "Synthetic walkthrough initial build"

# Step 4: Render PDF, PNGs, contact sheet, pixel metrics & a review-template skeleton
python "$SKILL/scripts/render_preview.py" \
  --pptx /app/output/presentation.pptx \
  --output-dir /app/output \
  --expected-slides 2 \
  --exporter auto \
  --write-review-template /app/work/page_review.json \
  --report /app/output/render_report.json

# After visually inspecting previews/slide-001.png and slide-002.png, edit
# /app/work/page_review.json (status -> pass, checks -> pass/not_applicable) and seal:
python "$SKILL/scripts/render_preview.py" \
  --pptx /app/output/presentation.pptx \
  --output-dir /app/output \
  --expected-slides 2 \
  --exporter auto \
  --review /app/work/page_review.json \
  --require-reviewed \
  --report /app/output/render_report.json

# Step 5: Whole-deck 6-dimension audit
python "$SKILL/scripts/audit_delivery.py" \
  --case /input/case.json \
  --output /app/output \
  --template /input/template.pptx \
  --expected-slides 2 \
  --expected-seconds 120 \
  --min-font-pt 12 \
  --min-caption-pt 11 \
  --min-footer-pt 9 \
  --require-reviewed \
  --report /app/output/audit_report.json
```

## 3. Synthetic `deck_plan.json`

```json
{
  "case_id": "synthetic-demo-001",
  "constraints": {
    "audience": "synthetic test reviewers",
    "goal": "demonstrate 2-slide real-template adaptation",
    "slide_count": 2,
    "total_seconds": 120,
    "aspect_ratio": 1.7778,
    "min_title_pt": 24,
    "min_body_pt": 16,
    "min_caption_pt": 11,
    "require_slide_number": true,
    "footer_text": "Synthetic Demo | Not an Official Case"
  },
  "slides": [
    {
      "slide": 1,
      "kind": "administrative",
      "role": "title",
      "layout": "ppt/slideLayouts/slideLayout1.xml",
      "title": "Synthetic Template Adaptation Interface Demo",
      "subtitle": "Demonstrating Real OOXML Inheritance and Contain-Fit Figures",
      "claim": null,
      "evidence_strength": "not_applicable",
      "source_locators": [],
      "body": [],
      "figures": [],
      "tables": [],
      "planned_seconds": 40,
      "speaker_notes": "Introduce the synthetic two-slide workflow and explain how layout inheritance is verified.",
      "uncertainty": "None (synthetic administrative cover slide)."
    },
    {
      "slide": 2,
      "kind": "substantive",
      "role": "result",
      "layout": "ppt/slideLayouts/slideLayout2.xml",
      "title": "Uniform contain-fit preserves aspect ratio across all figure boxes",
      "claim": "Contain-fit maintains 0.0% aspect distortion on the synthetic 1200x750 figure.",
      "evidence_strength": "direct",
      "source_locators": ["synthetic_paper.pdf p.1 Fig.1"],
      "body": [
        "Single uniform scale factor prevents axis stretching",
        "Caption and source locator remain below the image without overlap"
      ],
      "figures": [
        {
          "path": "/input/fig1.png",
          "caption": "Fig. 1: Synthetic aspect-ratio test figure",
          "source_locator": "synthetic_paper.pdf p.1 Fig.1"
        }
      ],
      "tables": [],
      "planned_seconds": 80,
      "speaker_notes": "Point out that the figure is centered inside the right-hand safe zone and transitions cleanly to audit.",
      "uncertainty": "Synthetic data for interface verification only."
    }
  ]
}
```

## 4. Indicative Output (illustrative, not an official run)

Console trace you should see (paths abbreviated):

```text
OK: initialized /app/output/result.json (case_id=synthetic-demo-001, fields=5)
OK: template.pptx — 13.333x7.5 in (aspect 1.7777), 1 master(s), 11 layout(s)
OK: inventoried 3 file(s) from /input
ADAPTED: 2 slide(s) -> /app/output/presentation.pptx (warnings=0)
RENDERED: 2 page(s) via libreoffice; status=review_required
RENDERED: 2 page(s) via libreoffice; status=pass
AUDIT PASS: 0 error(s), 0 warning(s) -> /app/output/audit_report.json
```

Key output files, and what to look at:

| File | What "good" looks like |
|---|---|
| `presentation.pptx` | 2 slides whose `slideLayout` part names match the plan; title/body text carries no `rPr/@sz` when it inherits cleanly. |
| `previews/slide-001.png`, `slide-002.png` | Legible CJK/Latin text inside the 版心, figure axis labels intact, footer + page number present. |
| `previews/contact_sheet.png` | Both pages share one title size and one body size. |
| `adaptation_report.json` | `content_accounting.missing_items == []`; `fit_diagnostics[*].overflow_at_floor == false`; any cross-page harmonisation shows `font_size_mode: explicit_deck_unified`. |
| `evidence_map.json` | One entry per slide with the claim, `source_locators`, and `uncertainty`. |
| `render_report.json` | `exporter` is `libreoffice` / `powerpoint` (never `python` for sign-off) and `status == "pass"` after page review. |
| `audit_report.json` | `error_count == 0`; every dimension reports the same slide count as the plan. |

If `overflow_at_floor` is `true`, do **not** proceed to Step 4 as if the page were fine — cut prose or
switch layout and re-run Step 3, because the estimator has already been made pessimistic and a
remaining overflow will be visible in the render.
