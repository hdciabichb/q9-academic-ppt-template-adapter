# OOXML Inheritance, Design Tokens, and Safe Cloning

## 1. The Verifiable Inheritance Chain

A PPTX file is an Open Packaging Conventions (OPC) ZIP archive. Visual similarity alone never
proves template inheritance; the XML relationship graph must resolve cleanly:

```text
ppt/presentation.xml
  ├── p:sldMasterIdLst ──▶ ppt/slideMasters/slideMasterN.xml
  │     ├── theme rel ───▶ ppt/theme/themeN.xml  (a:clrScheme, a:fontScheme)
  │     ├── p:txStyles ──▶ titleStyle / bodyStyle / otherStyle
  │     ├── p:clrMap ────▶ bg1/tx1/bg2/tx2/accent1..6 mapping
  │     └── layout rels ─▶ ppt/slideLayouts/slideLayoutM.xml
  └── p:sldIdLst ────────▶ ppt/slides/slideK.xml
        ├── exactly ONE slideLayout rel ──▶ ppt/slideLayouts/slideLayoutM.xml
        └── optional notesSlide / media / chart / hyperlink rels
```

### Geometry & Typography Inheritance Resolution

An inherited placeholder on `slideK.xml` often omits `<a:xfrm>` or `<a:rPr sz="..."/>` because
PowerPoint resolves them up the chain:

1. **Geometry**: `slide shape xfrm` -> `layout placeholder (match by idx, then semantic type)` -> `master placeholder`.
2. **Text style**: `run rPr` -> `paragraph defRPr` -> `shape lstStyle` -> `layout ph lstStyle` -> `master ph lstStyle` -> `master txStyles (titleStyle/bodyStyle/otherStyle)` -> `theme fontScheme/clrScheme`.

`scripts/inspect_template.py` resolves this chain automatically and reports `geometry_source`
(`explicit`, `inherited_layout`, `inherited_master`) and `resolved_font_sizes_pt`.

## 2. Semantic Placeholder Binding

Never identify layouts by array index (`prs.slide_layouts[1]`) because indices shift across
templates. Always select by **exact layout part name** (`ppt/slideLayouts/slideLayout2.xml`) or a
verified unique layout name.

| Slide Role | Preferred Layout Placeholders | Fallback Inside `safe_content_bounds` |
|---|---|---|
| `title` (cover) | `ctrTitle` + `subTitle` | `title` + bounded subtitle box |
| `section` / roadmap | `title` (section header) | `title` + `body` |
| `claim` / `method` / `conclusion` | `title` + `body`/`obj` | `title` + bounded body box |
| `comparison` (two-column) | `title` + 2× `body`/`obj` | `title` + two equal-width bounded boxes |
| `result` (figure + takeaway) | `title` + `body` + `pic`/`obj` | `title` + 42% text / 58% figure split |
| `table` | `title` + `tbl`/`obj` | `title` + native table in safe bounds |

## 3. Theme Tokens & Font Substitution

- **Color tokens (`a:clrScheme`)**: Use theme `accent1` for the primary focal highlight, `dk1`/`tx1`
  for primary text, `dk2`/`tx2` for captions/secondary text, and `lt1`/`bg1` for slide background.
  Always verify WCAG 2.1 contrast (`>= 4.5:1` body, `>= 3.0:1` large titles).
- **Font tokens (`+mj-lt`, `+mj-ea`, `+mn-lt`, `+mn-ea`)**: A font name in XML is only a request.
  `inspect_template.py --probe-env` checks `fc-list` (Linux/macOS) or Windows Fonts and flags
  missing theme fonts as `missing_likely_substituted`. Keep the template's font tokens intact in
  PPTX, disclose substitutions in `result.json`, and inspect rendered PNGs for CJK, Greek (`α`, `β`,
  `μ`), and math glyph integrity.

## 4. Safe Starting-Deck Migration Safeguards

When migrating content from `--starting-deck` onto `template.pptx`, `scripts/adapt_deck.py`:
1. Rebinds title, subtitle, and body `txBody` paragraphs into destination template placeholders
   while preserving the destination placeholder's `bodyPr` and `lstStyle`.
2. Strips stale `<p:ph>` tags from extra copied shapes so they cannot collide with destination
   layout placeholders.
3. Reassigns every copied `<p:cNvPr id="..."/>` (including shapes nested inside groups) to fresh
   unique integers and remaps `<a:stCxn>` / `<a:endCxn>` connector IDs.
4. Clones related media (`ImagePart`), charts, embeddings, and external/internal hyperlinks into
   the destination package with remapped `r:id`/`r:embed`/`r:link` attributes.
5. Scales coordinates uniformly when source and template slide sizes differ, preventing axis or
   aspect-ratio distortion.
6. Combines preserved starting-deck notes with planned notes without losing original references.
