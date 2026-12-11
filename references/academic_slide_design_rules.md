# Academic Slide Design Rules (Template-First)

When a template supplies its own grid, typography, and colors, **the template wins**. The rules
below define the legibility floors, proportion discipline, and figure/table standards enforced
across every slide in the deck.

## 1. Canvas, Safe Bounds, and Margins

- Every content shape sits inside `safe_content_bounds` reported by `design_tokens.json`.
- Maintain at least **0.20 in** clear outer margin on all four edges (`audit_delivery.py` warns
  within 0.15 in; `render_preview.py` flags outer-margin pixel bleed > 6%).
- Keep a clean gap between the title band, body/figure area, and footer/slide-number baseline so
  boxes never collide.

## 2. CJK + Latin Typography Ladder & Anti-Shrink-Ray Policy

| Element Role | Target Size | Hard Floor | Discipline |
|---|---|---|---|
| Cover Title | 36–44 pt | 28 pt | Single or clean 2-line wrap |
| Slide Claim Title | 26–30 pt | **24 pt** | 1-line scientific claim, not a 1-word label |
| Body Text / Bullets | 18–20 pt | **16 pt** (hard audit floor 12 pt) | ≤ 6 bullets, concise clauses, line spacing 1.15–1.25 |
| Table Cells | 12–14 pt | **12 pt** | Right-align numeric columns; units in headers |
| Figure Captions / Sources | 11–12 pt | **11 pt** | Always carry figure number & paper locator |
| Footer / Slide Number | 9–11 pt | 9 pt | Inherited placeholder; dynamic `slidenum` field |

> `adapt_deck.py` **preserves template-inherited font sizes** (writing no explicit `rPr/@sz`
> override) whenever the template's resolved placeholder size from `txStyles`/layout/master is at
> or above the role's floor and the text fits without overflowing. It writes an explicit size only
> when stepping down to prevent overflow, clamping a sub-floor template size, or populating a
> fallback bounded textbox, and records `font_size_mode` (`inherited` vs `explicit_override`) in
> `adaptation_report.json`. Theme **font family** and **color** tokens remain inherited throughout.

### Overflow Estimation Must Be Pessimistic

Two systematic under-estimates put a last bullet through the footer even though the plan reported
"fits":

1. **Bullet gutter.** A level-0 paragraph with an inherited bullet loses ~27 pt of line width to
   `marL` before the first glyph. Estimating wrap against the raw box width predicts too few lines.
2. **CJK line pitch.** East-Asian faces carry an ascent/descent gap well above 1.20 em; Office
   renders a 32 pt CJK paragraph at roughly 1.30 em per line. `1.20 x font-size` under-predicts
   the block height by ~8 % — enough to cross the footer band on a 4.95 in placeholder.

`adapt_deck.py` therefore charges both, keeps a 4 % safety margin (`FIT_SAFETY`), and only then
steps the size down towards the floor. Treat `overflow_at_floor: true` in `adaptation_report.json`
as a hard stop: cut prose or switch layout, never shrink below the floor.

### Deck-Wide Typographic Harmony

Per-slide fitting alone produces a deck whose titles drift between 29/34/38/44 pt and whose body
size changes page to page — a whole-deck consistency defect even when every single page is legal.
After all slides are built, `adapt_deck.py` unifies:

| Slot | Rule | Recorded as |
|---|---|---|
| Substantive title | collapse to the smallest fitting size | `explicit_deck_unified` + `title_size_unified_from_pt` |
| Body text | collapse to the smallest fitting size when the spread is `<= 6 pt` | `explicit_deck_unified` + `body_size_unified_from_pt` |
| Body text, spread `> 6 pt` | leave per-slide and warn — a genuinely dense slide must not drag the deck down | warning only |

### Fixed Resolution Order for Text Overflow
1. **Cut filler prose** that does not carry the scientific claim (never exaggerate or drop caveats).
2. **Reflow or restructure** (switch to Two Content layout or adjust text/figure split within safe bounds).
3. **Step down font size** only within the floor (`adapt_deck.py` stops at `--min-body-pt`).
4. **Never add extra slides** when the brief specifies a fixed slide count.

## 3. Color & Accessibility

- Use **one theme accent** (`accent1`) for the focal finding; keep everything else neutral.
- Enforce **WCAG 2.1 contrast**: `>= 4.5:1` for body text, `>= 3.0:1` for large titles/graphics.
- Never encode scientific distinctions by red/green color alone — pair with direct labels, markers,
  or line styles.

## 4. Distortion-Free Figures & Native Tables

- **Contain-fit only**: Compute one uniform scale `s = min(box_w / eff_w, box_h / eff_h)` and center
  the figure. `audit_delivery.py` fails any image with aspect distortion > 3%.
- **Intentional crop**: Crop only empty outer margins (`crop: {l, t, r, b}`); never clip axis
  labels, units, legends, scale bars, error bars, or significance markers.
- **Resolution**: Flag any upscaled raster figure with effective DPI < 100 (`audit_delivery.py`
  warns automatically).
- **Source fidelity**: Keep raster charts as faithful images (disclosing limited editability) when
  raw tabular data is absent; never invent underlying numbers to redraw a chart.
- **Native tables**: Keep ≤ 6 rows × 5 columns on a slide; match decimal precision to the paper.
  Keep a 14 pt accent header row and ≥ 12 pt body cells; right-align numeric columns and put units
  in the headers. Centre the table + caption block vertically in its container so a compact table
  is not stranded at the top of a tall region, and keep the caption immediately beneath the table.

## 5. Speaker Notes & Delivery Timing

- Every slide's `speaker_notes` must add spoken value (transitions, caveats, methodological nuance)
  rather than copy-pasting visible bullet text (`audit_delivery.py` warns at > 85% lexical overlap).
- Ensure `sum(planned_seconds) == constraints.total_seconds` exactly, allocating realistic time per
  slide (typically 40–90 s for result/method slides, 20–40 s for title/outline slides).
