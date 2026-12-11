#!/usr/bin/env python3
"""Whole-deck 6-dimension quality, inheritance, layout-consistency, and contract auditor.

Pure Python standard library (imports inspect_template.py).

Checks all 6 task dimensions across EVERY slide:
  1. Template & OOXML inheritance (slide -> layout -> master -> theme fingerprint, unique IDs)
  2. Geometry, outer margins, pairwise shape overlap matrix, and cross-slide title drift
  3. Typography floors (resolved explicit + inherited font sizes) and WCAG 2.1 contrast ratios
  4. Figure aspect-ratio distortion, effective DPI, media integrity, and starting-deck preservation
  5. Narrative contract: fixed slide count, speaking-time sum, claims, locators, non-duplicate notes
  6. Export & result.json contract continuity (PPTX/PDF SHA-256, PNGs, change_log.jsonl)

Exit codes:
  0 = pass (zero errors; warnings may exist for visual review)
  1 = audit failed (one or more errors)
  2 = invalid CLI / unreadable input
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import inspect_template as it  # noqa: E402

EMU_PER_INCH = 914400
PNG_SIG = b"\x89PNG\r\n\x1a\n"


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def overlap_fraction(a: Dict[str, Any], b: Dict[str, Any]) -> float:
    ax0, ay0 = a["x_emu"], a["y_emu"]
    ax1, ay1 = ax0 + a["w_emu"], ay0 + a["h_emu"]
    bx0, by0 = b["x_emu"], b["y_emu"]
    bx1, by1 = bx0 + b["w_emu"], by0 + b["h_emu"]
    ix = max(0, min(ax1, bx1) - max(ax0, bx0))
    iy = max(0, min(ay1, by1) - max(ay0, by0))
    if ix == 0 or iy == 0:
        return 0.0
    inter = ix * iy
    min_area = min(max(1, a["w_emu"] * a["h_emu"]), max(1, b["w_emu"] * b["h_emu"]))
    return inter / min_area


def token_overlap_ratio(a: str, b: str) -> float:
    """Estimate lexical overlap between slide text and speaker notes to catch copy-paste notes."""
    ta = {w.lower() for w in a.split() if len(w) > 2}
    tb = {w.lower() for w in b.split() if len(w) > 2}
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / max(1, len(tb))


_FOOTER_FALLBACK_NAMES = {"footer", "slide number", "footer (fallback)", "slide number (fallback)"}


def is_footer_fallback(shape_name: Optional[str]) -> bool:
    return (shape_name or "").strip().lower() in _FOOTER_FALLBACK_NAMES


def role_font_floor(
    shape_name: Optional[str],
    placeholder_type: Optional[str],
    min_body_pt: float,
    min_caption_pt: float,
    min_footer_pt: float,
) -> Optional[float]:
    """Return the hard font floor for a shape, or None when the shape is exempt."""
    if placeholder_type in ("ftr", "dt", "sldNum"):
        return None
    nl = (shape_name or "").strip().lower()
    if "caption" in nl:
        return min_caption_pt
    if nl in _FOOTER_FALLBACK_NAMES:
        return min_footer_pt
    return min_body_pt


def audit(args: argparse.Namespace) -> Dict[str, Any]:
    errors: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []

    def add_err(dim: str, msg: str, slide: Optional[int] = None, fix: Optional[str] = None) -> None:
        item: Dict[str, Any] = {"dimension": dim, "message": msg}
        if slide is not None:
            item["slide"] = slide
        if fix:
            item["remediation"] = fix
        errors.append(item)

    def add_warn(dim: str, msg: str, slide: Optional[int] = None, fix: Optional[str] = None) -> None:
        item: Dict[str, Any] = {"dimension": dim, "message": msg}
        if slide is not None:
            item["slide"] = slide
        if fix:
            item["remediation"] = fix
        warnings.append(item)

    out_dir: Path = args.output
    final_pptx = out_dir / args.pptx_name
    if not final_pptx.is_file():
        add_err("export", f"Final PPTX missing: {final_pptx}", fix="Run scripts/adapt_deck.py first")
        return {"status": "fail", "errors": errors, "warnings": warnings}

    # Inspect template, final deck, and optional starting deck
    tpl_tokens = it.extract_template_tokens(args.template)
    final_deck = it.inspect_deck(final_pptx)
    write_json(out_dir / "final_inspection.json", final_deck)

    start_deck = None
    if args.starting_deck and args.starting_deck.is_file():
        start_deck = it.inspect_deck(args.starting_deck)

    # ------------------------------------------------------------------
    # Dimension 1: Template & OOXML Inheritance Integrity
    # ------------------------------------------------------------------
    tpl_theme_hashes = {
        (m.get("theme") or {}).get("sha256")
        for m in tpl_tokens["slide_masters"]
        if (m.get("theme") or {}).get("sha256")
    }
    tpl_layout_index = tpl_tokens["layout_index"]
    tpl_layout_parts = set(tpl_layout_index.keys())

    for serr in final_deck.get("structural_errors", []):
        add_err("template_inheritance", serr)

    if final_deck["slide_size"]["cx_emu"] != tpl_tokens["slide_size"]["cx_emu"] or \
       final_deck["slide_size"]["cy_emu"] != tpl_tokens["slide_size"]["cy_emu"]:
        add_err(
            "template_inheritance",
            f"Final slide size {final_deck['slide_size']} differs from template {tpl_tokens['slide_size']}",
            fix="Build slides directly from the real template PPTX without altering sldSz",
        )

    if final_deck["slide_count"] != args.expected_slides:
        add_err(
            "narrative_contract",
            f"Final PPTX has {final_deck['slide_count']} slide(s), expected {args.expected_slides}",
            fix="Keep the fixed slide count; solve density by editing prose rather than adding/dropping slides",
        )

    cx = final_deck["slide_size"]["cx_emu"]
    cy = final_deck["slide_size"]["cy_emu"]
    margin_warn = int(0.15 * EMU_PER_INCH)

    title_y_by_layout: Dict[str, List[Tuple[int, float]]] = defaultdict(list)
    title_pt_by_layout: Dict[str, List[Tuple[int, float]]] = defaultdict(list)

    for s in final_deck["slides"]:
        snum = s["slide"]
        lpart = s.get("layout_part")
        if not lpart or lpart not in tpl_layout_parts:
            add_err(
                "template_inheritance",
                f"Slide {snum} layout {lpart!r} is not in the original template layouts",
                slide=snum,
                fix="Assign a real layout part from design_tokens.json",
            )
        if not args.allow_theme_change and s.get("theme_sha256") not in tpl_theme_hashes:
            add_err(
                "template_inheritance",
                f"Slide {snum} theme fingerprint {s.get('theme_sha256')} does not match original template theme",
                slide=snum,
            )
        # F08: verify master & layout XML fingerprints match original template
        if not args.allow_theme_change and lpart in tpl_layout_index:
            exp_lyt_sha = tpl_layout_index[lpart].get("sha256")
            exp_mst_sha = tpl_layout_index[lpart].get("master_sha256")
            if exp_lyt_sha and s.get("layout_sha256") and s.get("layout_sha256") != exp_lyt_sha:
                add_err(
                    "template_inheritance",
                    f"Slide {snum} layout XML ({lpart}) was modified relative to original template",
                    slide=snum,
                    fix="Preserve original template slideLayout XML without modifying its background or placeholders",
                )
            if exp_mst_sha and s.get("master_sha256") and s.get("master_sha256") != exp_mst_sha:
                add_err(
                    "template_inheritance",
                    f"Slide {snum} master XML was modified relative to original template",
                    slide=snum,
                    fix="Preserve original template slideMaster XML",
                )

        # ------------------------------------------------------------------
        # Dimension 2: Bounds, Pairwise Shape Overlaps & Cross-Slide Consistency
        # ------------------------------------------------------------------
        content_shapes: List[Dict[str, Any]] = []
        slide_visible_texts: List[str] = []

        for sh in s["shapes"]:
            geom = sh.get("geometry")
            if sh.get("kind") == "shape" and sh.get("text"):
                slide_visible_texts.append(sh["text"])

            if geom is not None:
                x0, y0 = geom["x_emu"], geom["y_emu"]
                x1, y1 = x0 + geom["w_emu"], y0 + geom["h_emu"]
                # Hard out-of-slide check (tolerance 0.05 in)
                tol = int(0.05 * EMU_PER_INCH)
                if x0 < -tol or y0 < -tol or x1 > cx + tol or y1 > cy + tol:
                    add_err(
                        "bounds_layout",
                        f"Shape '{sh.get('name')}' extends outside slide canvas "
                        f"({geom['x_in']}, {geom['y_in']}, {geom['w_in']}x{geom['h_in']} in)",
                        slide=snum,
                        fix="Keep all shapes inside safe_content_bounds",
                    )
                elif (x0 < margin_warn or y0 < margin_warn or x1 > cx - margin_warn or y1 > cy - margin_warn):
                    # Ignore decorative full-bleed background shapes covering >80% of canvas,
                    # plus template/footnote placeholder and fallback footer/slide-number boxes.
                    area_frac = (geom["w_emu"] * geom["h_emu"]) / max(1, cx * cy)
                    if area_frac < 0.80 and sh.get("placeholder_type") not in ("ftr", "dt", "sldNum") \
                            and not is_footer_fallback(sh.get("name")):
                        add_warn(
                            "bounds_layout",
                            f"Shape '{sh.get('name')}' sits within 0.15 in of slide edge",
                            slide=snum,
                        )

                # Collect visible non-empty shapes for overlap detection
                has_content = (
                    sh.get("kind") in ("picture", "table", "chart")
                    or (sh.get("kind") == "shape" and bool((sh.get("text") or "").strip()))
                )
                area_frac = (geom["w_emu"] * geom["h_emu"]) / max(1, cx * cy)
                if has_content and area_frac < 0.85:
                    content_shapes.append(sh)

                # Track title geometry/font consistency by layout
                if sh.get("placeholder_type") in ("title", "ctrTitle") and lpart:
                    title_y_by_layout[lpart].append((snum, geom["y_in"]))
                    rsizes = sh.get("resolved_font_sizes_pt") or []
                    if rsizes:
                        title_pt_by_layout[lpart].append((snum, max(rsizes)))

            # ------------------------------------------------------------------
            # Dimension 3: Typography Floors & WCAG Contrast
            # ------------------------------------------------------------------
            if sh.get("kind") == "shape" and (sh.get("text") or "").strip():
                ptype = sh.get("placeholder_type")
                is_footer = ptype in ("ftr", "dt", "sldNum") or is_footer_fallback(sh.get("name"))
                floor_pt = role_font_floor(
                    sh.get("name"), ptype, args.min_font_pt, args.min_caption_pt, args.min_footer_pt
                )
                rsizes = sh.get("resolved_font_sizes_pt") or []
                if rsizes:
                    min_sz = min(rsizes)
                    if floor_pt is not None and min_sz < floor_pt:
                        add_err(
                            "typography_contrast",
                            f"Shape '{sh.get('name')}' has text at {min_sz} pt, below hard floor {floor_pt} pt",
                            slide=snum,
                            fix="Shorten prose or reflow instead of shrinking below the font floor",
                        )
                    elif ptype in ("title", "ctrTitle") and min_sz < 24.0:
                        add_warn(
                            "typography_contrast",
                            f"Title '{sh.get('name')}' is {min_sz} pt (< 24 pt recommended academic title floor)",
                            slide=snum,
                        )
                min_cr = sh.get("min_contrast_ratio")
                if min_cr is not None:
                    if min_cr < 3.0:
                        add_err(
                            "typography_contrast",
                            f"Shape '{sh.get('name')}' has critically low WCAG contrast ratio {min_cr}:1 (< 3.0)",
                            slide=snum,
                            fix="Use theme dk1/lt1 text color with >= 4.5:1 contrast against background",
                        )
                    elif min_cr < 4.5 and not is_footer:
                        add_warn(
                            "typography_contrast",
                            f"Shape '{sh.get('name')}' has moderate WCAG contrast ratio {min_cr}:1 (< 4.5)",
                            slide=snum,
                        )

        # Pairwise shape overlap check
        for i in range(len(content_shapes)):
            for j in range(i + 1, len(content_shapes)):
                sa, sb = content_shapes[i], content_shapes[j]
                ov = overlap_fraction(sa["geometry"], sb["geometry"])
                if ov > 0.12:
                    add_err(
                        "bounds_layout",
                        f"Significant overlap ({ov:.0%}) between '{sa.get('name')}' and '{sb.get('name')}'",
                        slide=snum,
                        fix="Adjust shape boxes or use a multi-placeholder layout so shapes do not collide",
                    )
                elif ov > 0.04:
                    add_warn(
                        "bounds_layout",
                        f"Minor overlap ({ov:.0%}) between '{sa.get('name')}' and '{sb.get('name')}'",
                        slide=snum,
                    )

        # ------------------------------------------------------------------
        # Dimension 4: Figures & Resolution Integrity
        # ------------------------------------------------------------------
        for pic in s["pictures"]:
            dist = pic.get("aspect_distortion")
            if dist is not None and dist > 0.03:
                add_err(
                    "figures_data",
                    f"Picture '{pic.get('name')}' has aspect distortion {dist:.1%} (> 3%)",
                    slide=snum,
                    fix="Apply uniform contain-fit scaling without independent width/height stretching",
                )
            dpi = pic.get("effective_dpi")
            if dpi is not None and dpi < 100.0:
                add_warn(
                    "figures_data",
                    f"Picture '{pic.get('name')}' has low effective resolution ({dpi} DPI < 100 DPI)",
                    slide=snum,
                )

        # Notes presence & copy-paste check
        notes_txt = s.get("notes_text", "")
        if not notes_txt.strip():
            add_err("narrative_contract", f"Slide {snum} has empty speaker notes", slide=snum)
        else:
            vis_joined = " ".join(slide_visible_texts)
            if len(notes_txt.split()) >= 8 and token_overlap_ratio(vis_joined, notes_txt) > 0.85:
                add_warn(
                    "narrative_contract",
                    f"Slide {snum} speaker notes heavily duplicate visible slide text (>85% lexical overlap)",
                    slide=snum,
                    fix="Put transition cues, caveats, and spoken explanation in notes rather than repeating bullets",
                )

    # Cross-slide title consistency check
    for lpart, y_list in title_y_by_layout.items():
        if len(y_list) >= 2:
            ys = [y for _, y in y_list]
            if max(ys) - min(ys) > 0.15:
                add_warn(
                    "bounds_layout",
                    f"Title vertical position drifts by {max(ys) - min(ys):.2f} in across slides using {lpart}",
                )
    for lpart, pt_list in title_pt_by_layout.items():
        if len(pt_list) >= 2:
            pts = [p for _, p in pt_list]
            if max(pts) - min(pts) > 6.0:
                add_warn(
                    "typography_contrast",
                    f"Title font size varies by {max(pts) - min(pts):.1f} pt across slides using {lpart}",
                )

    # Starting-deck media preservation check
    if start_deck is not None:
        start_media = {
            pic["media_sha256"]
            for sl in start_deck["slides"]
            for pic in sl.get("pictures", [])
            if pic.get("media_sha256")
        }
        final_media = {
            pic["media_sha256"]
            for sl in final_deck["slides"]
            for pic in sl.get("pictures", [])
            if pic.get("media_sha256")
        }
        missing_media = start_media - final_media
        if missing_media:
            add_warn(
                "figures_data",
                f"{len(missing_media)} starting-deck image media hash(es) not present in final deck; verify whether intentionally replaced",
            )

    # Environment missing-font warning
    env_path = out_dir / "environment_report.json"
    if env_path.is_file():
        env_data = read_json(env_path)
        for mf in env_data.get("missing_theme_fonts", []):
            add_warn(
                "typography_contrast",
                f"Template theme font '{mf}' is not installed in this environment; verify rendered glyphs in PDF/PNG",
            )

    # ------------------------------------------------------------------
    # Dimension 5: Plan, Evidence Map & Speaker Notes Contract
    # ------------------------------------------------------------------
    plan_path = out_dir / "deck_plan.json"
    if not plan_path.is_file():
        add_err("narrative_contract", f"Missing {plan_path}")
    else:
        plan = read_json(plan_path)
        slides_plan = plan.get("slides", [])
        if len(slides_plan) != args.expected_slides:
            add_err("narrative_contract", f"deck_plan.json has {len(slides_plan)} slides, expected {args.expected_slides}")
        try:
            total_s = sum(Decimal(str(x.get("planned_seconds", 0))) for x in slides_plan)
            if args.expected_seconds is not None and total_s != Decimal(str(args.expected_seconds)):
                add_err(
                    "narrative_contract",
                    f"deck_plan.json planned_seconds sum to {total_s}, expected {args.expected_seconds}",
                )
        except InvalidOperation:
            add_err("narrative_contract", "deck_plan.json contains non-numeric planned_seconds")

    ev_path = out_dir / "evidence_map.json"
    if not ev_path.is_file():
        add_err("narrative_contract", f"Missing {ev_path}")
    else:
        ev = read_json(ev_path)
        ev_slides = ev.get("slides", [])
        if len(ev_slides) != args.expected_slides:
            add_err("narrative_contract", f"evidence_map.json has {len(ev_slides)} entries, expected {args.expected_slides}")
        for e in ev_slides:
            if e.get("kind") != "administrative":
                if not e.get("claim"):
                    add_err("narrative_contract", f"evidence_map slide {e.get('slide')} lacks claim", slide=e.get("slide"))
                if not e.get("sources"):
                    add_err("narrative_contract", f"evidence_map slide {e.get('slide')} lacks source locators", slide=e.get("slide"))

    # ------------------------------------------------------------------
    # Dimension 6: Export, Preview, Change Log & result.json Contract
    # ------------------------------------------------------------------
    pdf_path = out_dir / "presentation.pdf"
    if not pdf_path.is_file() or not pdf_path.read_bytes().startswith(b"%PDF-"):
        add_err("export", f"Missing or invalid PDF: {pdf_path}", fix="Run scripts/render_preview.py")

    for n in range(1, args.expected_slides + 1):
        png_p = out_dir / "previews" / f"slide-{n:03d}.png"
        if not png_p.is_file() or not png_p.read_bytes().startswith(PNG_SIG):
            add_err("export", f"Missing or invalid PNG preview: {png_p}", slide=n)

    render_path = out_dir / "render_report.json"
    if not render_path.is_file():
        add_err("export", f"Missing {render_path}", fix="Run scripts/render_preview.py")
    else:
        rr = read_json(render_path)
        if rr.get("pptx_sha256") != final_deck["package_sha256"]:
            add_err(
                "export",
                "render_report.json pptx_sha256 does not match final presentation.pptx (stale render!)",
                fix="Re-run scripts/render_preview.py on the final PPTX",
            )
        if pdf_path.is_file() and rr.get("pdf_sha256") != sha256_file(pdf_path):
            add_err("export", "render_report.json pdf_sha256 does not match presentation.pdf")
        if rr.get("exporter") == "python":
            if args.require_office_render:
                add_err(
                    "export",
                    "render_report.json used limited Python fallback renderer; Office/LibreOffice render required",
                    fix="Install/run LibreOffice (soffice) or PowerPoint to generate Office-fidelity PDF/PNG previews",
                )
            else:
                add_warn(
                    "export",
                    "render_report.json used limited Python draft renderer (non-Office fidelity)",
                )
        if rr.get("status") != "pass":
            if args.require_reviewed:
                add_err(
                    "export",
                    f"render_report.json status is '{rr.get('status')}', expected 'pass' after page-level review",
                    fix="Inspect PNG previews and re-run render_preview.py with --review page_review.json",
                )
            else:
                add_warn(
                    "export",
                    f"render_report.json status is '{rr.get('status')}'; record page-level visual review before final delivery",
                )

    # F07 & F01: consume adaptation_report.json overflow & content-accounting diagnostics
    adapt_rep_path = out_dir / "adaptation_report.json"
    if adapt_rep_path.is_file():
        ad_rep = read_json(adapt_rep_path)
        for s_rep in ad_rep.get("slides", []):
            snum = s_rep.get("slide")
            for fd in s_rep.get("fit_diagnostics", []):
                if fd.get("overflow_at_floor"):
                    add_err(
                        "bounds_layout",
                        f"Slide {snum} slot '{fd.get('slot')}' overflows even at font floor "
                        f"({fd.get('est_lines')} est lines > {fd.get('cap_lines')} capacity at {fd.get('chosen_pt')}pt)",
                        slide=snum,
                        fix="Shorten prose, split columns, or reflow inside safe_content_bounds without adding slides",
                    )
            acct = s_rep.get("content_accounting") or {}
            if acct.get("missing_items"):
                add_err(
                    "narrative_contract",
                    f"Slide {snum} dropped planned content: {', '.join(acct['missing_items'])}",
                    slide=snum,
                )

    # Change log check
    clog = out_dir / "versions" / "change_log.jsonl"
    if not clog.is_file():
        add_err("export", f"Missing {clog}")
    else:
        lines = [ln for ln in clog.read_text(encoding="utf-8").splitlines() if ln.strip()]
        if not lines:
            add_err("export", "versions/change_log.jsonl is empty")
        else:
            for i, ln in enumerate(lines, 1):
                try:
                    obj = json.loads(ln)
                    if not isinstance(obj, dict) or not obj.get("version"):
                        add_err("export", f"change_log.jsonl line {i} lacks 'version'")
                except json.JSONDecodeError:
                    add_err("export", f"change_log.jsonl line {i} is invalid JSON")

    # F06: result.json recursive contract type & deliverable path validation
    def _validate_contract_value(key_path: str, val: Any, spec: Any) -> None:
        if not isinstance(spec, dict):
            return
        expected_type = spec.get("type")
        if expected_type is not None:
            allowed = expected_type if isinstance(expected_type, list) else [expected_type]
            type_ok = False
            for t in allowed:
                if t == "null" and val is None:
                    type_ok = True
                elif t == "integer" and isinstance(val, int) and not isinstance(val, bool):
                    type_ok = True
                elif t == "number" and isinstance(val, (int, float)) and not isinstance(val, bool):
                    type_ok = True
                elif t == "boolean" and isinstance(val, bool):
                    type_ok = True
                elif t == "string" and isinstance(val, str):
                    type_ok = True
                elif t == "array" and isinstance(val, list):
                    type_ok = True
                elif t == "object" and isinstance(val, dict):
                    type_ok = True
            if not type_ok:
                add_err(
                    "export",
                    f"result.json field '{key_path}' has type {type(val).__name__}, expected {allowed}",
                )
                return
        if isinstance(spec.get("enum"), list) and val not in spec["enum"]:
            add_err("export", f"result.json field '{key_path}' value {val!r} not in allowed enum {spec['enum']}")
        if isinstance(spec.get("properties"), dict) and isinstance(val, dict):
            for ck, cspec in spec["properties"].items():
                if ck not in val:
                    add_err("export", f"result.json missing nested field '{key_path}.{ck}'")
                else:
                    _validate_contract_value(f"{key_path}.{ck}", val[ck], cspec)

    res_path = out_dir / "result.json"
    if not res_path.is_file():
        add_err("export", f"Missing {res_path}", fix="Run scripts/inspect_template.py init-result")
    else:
        res_data = read_json(res_path)
        case_data = read_json(args.case)
        if res_data.get("case_id") != case_data.get("case_id"):
            add_err("export", f"result.json case_id={res_data.get('case_id')!r} != case.json {case_data.get('case_id')!r}")
        if "output_contract" in case_data:
            raw_contract = case_data["output_contract"]
            req_skel = it.contract_skeleton(raw_contract)
            spec_map: Dict[str, Any] = {}
            if isinstance(raw_contract, dict):
                spec_map = raw_contract.get("properties") if isinstance(raw_contract.get("properties"), dict) else raw_contract
            elif isinstance(raw_contract, list):
                for item in raw_contract:
                    if isinstance(item, dict) and (item.get("name") or item.get("field")):
                        spec_map[item.get("name") or item.get("field")] = item
            for k in req_skel:
                if k not in res_data:
                    add_err("export", f"result.json missing output_contract field '{k}'")
                elif k in spec_map:
                    _validate_contract_value(k, res_data[k], spec_map[k])

            # Check deliverable path existence when populated (or strictly under --final-contract)
            for k, v in res_data.items():
                kl = k.lower()
                if any(tok in kl for tok in ("pptx", "pdf")) and isinstance(v, str):
                    if v.strip():
                        p_cand = Path(v) if Path(v).is_absolute() else (out_dir / v)
                        if not p_cand.is_file():
                            add_err("export", f"result.json field '{k}' points to missing file: {v}")
                    elif args.final_contract:
                        add_err("export", f"result.json field '{k}' is empty under --final-contract")
                elif "preview" in kl and isinstance(v, list):
                    if v:
                        for item in v:
                            if isinstance(item, str) and item.strip():
                                p_cand = Path(item) if Path(item).is_absolute() else (out_dir / item)
                                if not p_cand.is_file():
                                    add_err("export", f"result.json preview path does not exist: {item}")
                    elif args.final_contract:
                        add_err("export", f"result.json field '{k}' is empty under --final-contract")
                elif kl == "slide_count" and isinstance(v, int) and not isinstance(v, bool):
                    if args.final_contract and v != args.expected_slides:
                        add_err("export", f"result.json slide_count={v} != expected {args.expected_slides}")
                elif kl == "status" and args.final_contract and (not isinstance(v, str) or not v.strip() or v == "partial"):
                    add_warn("export", f"result.json status is {v!r}; verify whether final status should be 'completed'")

    summary = {
        "status": "pass" if not errors else "fail",
        "error_count": len(errors),
        "warning_count": len(warnings),
        "slide_count": final_deck["slide_count"],
        "final_pptx_sha256": final_deck["package_sha256"],
        "errors": errors,
        "warnings": warnings,
    }
    return summary


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--starting-deck", type=Path, default=None)
    parser.add_argument("--pptx-name", default="presentation.pptx")
    parser.add_argument("--expected-slides", type=int, required=True)
    parser.add_argument("--expected-seconds", type=float, default=None)
    parser.add_argument("--min-font-pt", type=float, default=12.0)
    parser.add_argument("--min-caption-pt", type=float, default=11.0)
    parser.add_argument("--min-footer-pt", type=float, default=9.0)
    parser.add_argument("--allow-theme-change", action="store_true")
    parser.add_argument("--require-reviewed", action="store_true")
    parser.add_argument("--require-office-render", action="store_true")
    parser.add_argument("--final-contract", action="store_true")
    parser.add_argument("--report", type=Path, default=None)
    args = parser.parse_args(argv)

    report_path = args.report or (args.output / "audit_report.json")
    try:
        report = audit(args)
        write_json(report_path, report)
        print(
            f"AUDIT {report['status'].upper()}: {report['error_count']} error(s), "
            f"{report['warning_count']} warning(s) -> {report_path}"
        )
        for e in report["errors"]:
            s_tag = f" [slide {e['slide']}]" if "slide" in e else ""
            print(f"  ERROR ({e['dimension']}){s_tag}: {e['message']}", file=sys.stderr)
        return 0 if report["status"] == "pass" else 1
    except Exception as exc:
        print(f"AUDIT INPUT ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
