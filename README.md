# Academic PPT Template Adapter (`academic-ppt-template-adapter`)

A reusable Agent Skill and CLI toolkit for adapting academic papers, figures, or existing slide decks into **real PowerPoint (`.pptx`) templates** with verifiable OOXML inheritance, CJK+Latin typography discipline, distortion-free figure fitting, deck-wide typographic harmonisation, and whole-deck six-dimension auditing.

## Directory Layout

```text
.
├── SKILL.md                                  # Agent-loadable Skill definition (YAML frontmatter + 5-step workflow)
├── SUBMISSION.md                             # Competition summary (好任务 / 好作品 / 好效果)
├── GITHUB_URL.txt                            # Public repository link for the GitHub bonus item
├── README.md                                 # Public overview, setup, and reuse guide
├── references/
│   ├── ooxml_inheritance_and_tokens.md       # OOXML master/layout/theme chain & safe part cloning
│   ├── academic_slide_design_rules.md        # Grid, CJK+Latin type scale, WCAG contrast, figure/table rules
│   └── quality_gates_and_schemas.md          # Canonical JSON schemas & 6-dimension audit rules
├── scripts/
│   ├── inspect_template.py                   # Pure-stdlib OOXML fingerprinter, deck inspector, font probe, input inventory & init-result
│   ├── adapt_deck.py                         # Real-template adapter (from-scratch & starting-deck migration)
│   ├── render_preview.py                     # PDF/PNG exporter, contact sheet, pixel diagnostics & review-template writer
│   └── audit_delivery.py                     # Pure-stdlib whole-deck 6-dimension quality & contract auditor
├── examples/
│   └── minimal_synthetic_walkthrough.md      # Synthetic 2-slide interface walkthrough (not a competition case)
└── tests/
    └── test_suite.py                         # Self-contained unittest suite (temp dirs only, zero binary artifacts)
```

## Dependencies & Verified Versions

- **Python 3.10+** (verified on Python 3.13; standard library only for `inspect_template.py` and `audit_delivery.py`)
- **Template adaptation**: `python-pptx` (verified `1.0.2`), `Pillow` (verified `12.x–13.x`)
- **PDF & PNG export**: `libreoffice` / `soffice` + `pdftoppm` (`poppler-utils`) or `PyMuPDF` (`fitz`, verified `1.24.14–2.0`); Windows PowerPoint COM backend additionally requires `pywin32`

Example installation (Debian/Ubuntu):
```bash
sudo apt-get update && sudo apt-get install -y libreoffice poppler-utils
pip install python-pptx Pillow PyMuPDF
```

Offline / missing-LibreOffice fallback: `render_preview.py --exporter python` produces a clearly labeled `limited_draft_only` PDF/PNG preview (never marked `export_consistency: pass` and never claiming Office fidelity).

## Quick Verification

```bash
PYTHONDONTWRITEBYTECODE=1 python -m unittest discover -s tests -v
```

Using `PYTHONDONTWRITEBYTECODE=1` prevents Python from creating `__pycache__/*.pyc` binary bytecode files inside the skill directory. All tests generate temporary synthetic PPTX/PNG inputs inside `tempfile.TemporaryDirectory()`.

> In Harbor the Skill is installed at `/skills/weekly-skill` while the agent works in `/app/work`;
> therefore `SKILL.md` and the example invoke every script with the absolute
> `/skills/weekly-skill/scripts/...` path instead of a relative `scripts/...` path.

## Boundaries & Honest Disclosure

- This package contains **only UTF-8 text files** (code, rules, schemas, documentation, and tests). Real binary deliverables (`presentation.pptx`, `presentation.pdf`, `previews/*.png`) are produced at runtime in `/app/output`.
- Automated OOXML and pixel checks verify structural inheritance, bounds, overlaps, typography floors, WCAG contrast, figure aspect ratio, and export SHA-256 continuity, but never substitute for scientific accuracy review.
