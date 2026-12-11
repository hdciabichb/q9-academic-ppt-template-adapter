#!/usr/bin/env python3
"""Apply a real PPTX template to a structured deck_plan.json (from-scratch or starting-deck migration).

Guarantees:
- Every output slide is created through an actual template slideLayout -> slideMaster -> theme chain.
- Title, subtitle, body, picture, footer, and dynamic slide-number placeholders are bound semantically.
- When --starting-deck is provided, native shapes, tables, charts, images, hyperlinks, and speaker
  notes are migrated with unique p:cNvPr/@id reassignment, connector remapping, and part cloning.
- All figures use uniform contain-fit (zero aspect distortion) with optional documented crop and
  source-locator captions.
- CJK + Latin width-aware text fitting enforces strict typography floors and reports overflow risk
  instead of silently shrinking text below legibility.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import math
import posixpath
import re
import sys
import unicodedata
import uuid
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.opc.packuri import PackURI
    from pptx.opc.package import Part
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Emu, Inches, Pt
    from PIL import Image
except ImportError as exc:
    Presentation = None
    IMPORT_ERROR = exc
else:
    IMPORT_ERROR = None

# Import pure-stdlib template token extractor from sibling script
sys.path.insert(0, str(Path(__file__).resolve().parent))
import inspect_template as it  # noqa: E402

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE} if Presentation else set()
SUBTITLE_TYPES = {PP_PLACEHOLDER.SUBTITLE} if Presentation else set()
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT} if Presentation else set()
PIC_TYPES = {PP_PLACEHOLDER.PICTURE} if Presentation else set()
FOOTER_TYPES = {PP_PLACEHOLDER.FOOTER} if Presentation else set()
DATE_TYPES = {PP_PLACEHOLDER.DATE} if Presentation else set()
SLIDENUM_TYPES = {PP_PLACEHOLDER.SLIDE_NUMBER} if Presentation else set()
ALL_FOOTER_TYPES = FOOTER_TYPES | DATE_TYPES | SLIDENUM_TYPES

STRENGTHS = {"direct", "supported", "inferred", "speculative", "not_applicable"}
NUMBER_CELL_RE = re.compile(r"^[+-]?\d[\d,\.]*\s*(%|±.*|ms|s|µM|uM|nm|mm|cm|kg|g|mg|K|°C)?$")


class AdaptError(Exception):
    """Invalid plan, missing template/layout, or adaptation failure."""


def read_json(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise AdaptError(f"Cannot read JSON {path}: {exc}") from exc


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def parse_hex_rgb(hex_color: Optional[str], fallback: Tuple[int, int, int] = (27, 36, 48)) -> RGBColor:
    if hex_color:
        s = hex_color.strip().lstrip("#")
        if len(s) == 6:
            try:
                return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
            except ValueError:
                pass
    return RGBColor(*fallback)


# ---------------------------------------------------------------------------
# Plan Normalization & Validation
# ---------------------------------------------------------------------------

def normalize_and_validate_plan(raw_plan: Any) -> Tuple[Dict[str, Any], List[str], List[str]]:
    """Validate deck_plan.json strictly while forgiving minor alias keys with explicit warnings."""
    errors: List[str] = []
    warnings: List[str] = []
    if not isinstance(raw_plan, dict):
        return {}, ["deck_plan.json must be a JSON object"], warnings

    plan = copy.deepcopy(raw_plan)
    constraints = plan.get("constraints")
    if not isinstance(constraints, dict):
        constraints = {}
        # Forgive top-level slide_count / expected_seconds if constraints omitted
        if "slide_count" in plan:
            constraints["slide_count"] = plan["slide_count"]
            warnings.append("Normalized top-level slide_count into constraints.slide_count")
        if "total_seconds" in plan or "expected_seconds" in plan:
            constraints["total_seconds"] = plan.get("total_seconds", plan.get("expected_seconds"))
            warnings.append("Normalized top-level seconds into constraints.total_seconds")
        plan["constraints"] = constraints

    for field in ("audience", "goal"):
        if not isinstance(constraints.get(field), str) or not constraints[field].strip():
            errors.append(f"constraints.{field} must be a non-empty string")

    slide_count = constraints.get("slide_count")
    if isinstance(slide_count, bool) or not isinstance(slide_count, int) or slide_count < 1:
        errors.append("constraints.slide_count must be a positive integer")
        slide_count = 0

    try:
        total_seconds = Decimal(str(constraints.get("total_seconds")))
        if total_seconds <= 0:
            raise InvalidOperation
    except (InvalidOperation, ValueError):
        total_seconds = Decimal(0)
        errors.append("constraints.total_seconds must be a positive number")

    slides = plan.get("slides")
    if not isinstance(slides, list):
        errors.append("slides must be an array")
        slides = []
        plan["slides"] = slides

    sum_seconds = Decimal(0)
    slide_nums: List[Any] = []
    for i, slide in enumerate(slides):
        lbl = f"slides[{i}]"
        if not isinstance(slide, dict):
            errors.append(f"{lbl} must be an object")
            continue

        # Forgiving alias normalization with warnings
        if "slide" not in slide and "index" in slide:
            slide["slide"] = slide["index"]
            warnings.append(f"{lbl}: normalized alias 'index' -> 'slide'")
        if "planned_seconds" not in slide and "seconds" in slide:
            slide["planned_seconds"] = slide["seconds"]
            warnings.append(f"{lbl}: normalized alias 'seconds' -> 'planned_seconds'")
        if "speaker_notes" not in slide and "notes" in slide:
            slide["speaker_notes"] = slide["notes"]
            warnings.append(f"{lbl}: normalized alias 'notes' -> 'speaker_notes'")
        if "source_locators" not in slide and "sources" in slide:
            slide["source_locators"] = slide["sources"]
            warnings.append(f"{lbl}: normalized alias 'sources' -> 'source_locators'")

        slide_nums.append(slide.get("slide"))

        try:
            sec = Decimal(str(slide.get("planned_seconds")))
            if sec <= 0:
                raise InvalidOperation
            sum_seconds += sec
        except (InvalidOperation, ValueError):
            errors.append(f"{lbl}.planned_seconds must be a positive number")

        if not isinstance(slide.get("layout"), str) or not slide["layout"].strip():
            errors.append(f"{lbl}.layout must name an actual template layout or layout part")

        if not isinstance(slide.get("speaker_notes"), str) or not slide["speaker_notes"].strip():
            errors.append(f"{lbl}.speaker_notes must be a non-empty string")

        if not isinstance(slide.get("uncertainty"), str) or not slide["uncertainty"].strip():
            errors.append(f"{lbl}.uncertainty must be a non-empty string")

        kind = slide.get("kind") or ("administrative" if slide.get("role") in {"title", "acknowledgement", "divider"} else "substantive")
        slide["kind"] = kind

        if kind == "administrative":
            if slide.get("claim") is not None:
                errors.append(f"{lbl}: administrative slide must have claim=null")
            if slide.get("evidence_strength", "not_applicable") != "not_applicable":
                errors.append(f"{lbl}: administrative slide must have evidence_strength='not_applicable'")
            slide["evidence_strength"] = "not_applicable"
            if slide.get("source_locators"):
                errors.append(f"{lbl}: administrative slide must have empty source_locators")
            slide.setdefault("source_locators", [])
        else:
            if not isinstance(slide.get("claim"), str) or not slide["claim"].strip():
                errors.append(f"{lbl}.claim is required for substantive slides")
            locs = slide.get("source_locators")
            if not isinstance(locs, list) or not locs:
                errors.append(f"{lbl}.source_locators must be a non-empty list for substantive slides")
            strength = slide.get("evidence_strength", "direct")
            if strength not in (STRENGTHS - {"not_applicable"}):
                errors.append(f"{lbl}.evidence_strength must be one of {sorted(STRENGTHS - {'not_applicable'})}")
            slide["evidence_strength"] = strength

    if slide_count > 0 and slide_nums != list(range(1, slide_count + 1)):
        errors.append(f"slides must be numbered 1..{slide_count} in order; got {slide_nums}")
    if total_seconds > 0 and sum_seconds != total_seconds:
        errors.append(f"planned_seconds sum to {sum_seconds}, expected constraints.total_seconds={total_seconds}")

    return plan, sorted(set(errors)), warnings


# ---------------------------------------------------------------------------
# CJK + Latin Text-Fit Estimator (Anti-Shrink-Ray Engine)
# ---------------------------------------------------------------------------

BULLET_INDENT_PT = 27.0      # OOXML default level-1 marL (342900 EMU) consumed by the bullet gutter
CJK_LINE_FACTOR = 1.30       # CJK faces carry an ascent/descent gap well above 1.20 em
LATIN_LINE_FACTOR = 1.22
FIT_SAFETY = 0.96            # never plan text flush against the box edge


def char_width_em(ch: str) -> float:
    ea = unicodedata.east_asian_width(ch)
    if ea in ("W", "F"):
        return 1.02
    if ch.isdigit():
        return 0.56
    if ch.isupper():
        return 0.64
    if ch.isspace():
        return 0.30
    return 0.52


def cjk_ratio(text: str) -> float:
    """Share of visible characters that are East-Asian wide (drives the line-height factor)."""
    visible = [c for c in text if not c.isspace()]
    if not visible:
        return 0.0
    wide = sum(1 for c in visible if unicodedata.east_asian_width(c) in ("W", "F"))
    return wide / len(visible)


def paragraph_line_factor(text: str, requested_spacing: float) -> float:
    """Effective line pitch in multiples of the font size; CJK needs a taller pitch than Latin."""
    floor = CJK_LINE_FACTOR if cjk_ratio(text) > 0.25 else LATIN_LINE_FACTOR
    return max(requested_spacing, floor)


def estimate_wrapped_lines(text: str, box_w_pt: float, font_pt: float, indent_pt: float = 0.0) -> int:
    usable_w = max(font_pt * 2.0, box_w_pt - indent_pt)
    if not text.strip():
        return 1
    lines = 0
    for raw_line in text.splitlines():
        if not raw_line.strip():
            lines += 1
            continue
        cur_w = 0.0
        line_count = 1
        for ch in raw_line:
            w = char_width_em(ch) * font_pt
            if cur_w + w > usable_w and cur_w > 0:
                line_count += 1
                cur_w = w
            else:
                cur_w += w
        lines += line_count
    return max(1, lines)


def choose_font_size_with_floor(
    paragraphs: List[Tuple[str, int]],
    box_w_emu: int,
    box_h_emu: int,
    target_pt: float,
    floor_pt: float,
    line_spacing: float = 1.2,
    space_after_pt: float = 6.0,
    bullet_indent_pt: float = 0.0,
) -> Tuple[float, bool, int, int]:
    """Return (chosen_pt, overflows_at_floor, estimated_lines, capacity_lines).

    The estimator is deliberately pessimistic: it subtracts the bullet gutter that the inherited
    list style consumes at level 0 and uses a CJK-aware line pitch, because Office renders
    East-Asian text taller than a naive ``1.2 x font-size`` model predicts. Planning against the
    optimistic model is exactly how decks end up with a last bullet sliding under the footer.
    """
    box_w_pt = max(36.0, (box_w_emu / EMU_PER_PT) - 14.0)  # subtract L/R internal margins
    box_h_pt = max(18.0, (box_h_emu / EMU_PER_PT) - 10.0)  # subtract T/B internal margins
    usable_h_pt = box_h_pt * FIT_SAFETY

    def total_height(fpt: float) -> Tuple[float, int, float]:
        total_lines = 0
        h = 0.0
        widest_factor = line_spacing
        for txt, lvl in paragraphs:
            indent = bullet_indent_pt + lvl * 18.0
            n_lines = estimate_wrapped_lines(txt, box_w_pt, fpt, indent_pt=indent)
            factor = paragraph_line_factor(txt, line_spacing)
            widest_factor = max(widest_factor, factor)
            total_lines += n_lines
            h += n_lines * fpt * factor
        h += max(0, len(paragraphs) - 1) * space_after_pt
        return h, total_lines, widest_factor

    cand = max(target_pt, floor_pt)
    while cand > floor_pt + 1e-6:
        h, n_lines, factor = total_height(cand)
        if h <= usable_h_pt:
            cap = max(1, int(usable_h_pt / (cand * factor)))
            return (round(cand, 1), False, n_lines, cap)
        cand = max(floor_pt, cand - 1.0)

    h, n_lines, factor = total_height(floor_pt)
    cap = max(1, int(usable_h_pt / (floor_pt * factor)))
    return (round(floor_pt, 1), h > usable_h_pt, n_lines, cap)


# ---------------------------------------------------------------------------
# Template & Placeholder Helpers
# ---------------------------------------------------------------------------

def remove_existing_slides(prs: Any) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def select_layout(prs: Any, requested: str) -> Any:
    """Resolve layout across ALL slide masters (not only master 0)."""
    all_layouts = [lyt for master in prs.slide_masters for lyt in master.slide_layouts]
    matches = [
        lyt for lyt in all_layouts
        if requested in {lyt.name, str(lyt.part.partname).lstrip("/")}
    ]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        parts = ", ".join(str(m.part.partname).lstrip("/") for m in matches)
        raise AdaptError(f"Ambiguous layout name {requested!r}; use exact part name: {parts}")
    avail = ", ".join(f"{l.name} ({str(l.part.partname).lstrip('/')})" for l in all_layouts)
    raise AdaptError(f"Layout {requested!r} not found in template. Available: {avail}")


def is_ph_of_types(shape: Any, types: set[Any]) -> bool:
    try:
        return shape.is_placeholder and shape.placeholder_format.type in types
    except (ValueError, AttributeError):
        return False


def _find_layout_token_placeholder(
    shape: Any,
    layout_token_info: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    if not getattr(shape, "is_placeholder", False):
        return None
    idx_str = str(shape.placeholder_format.idx)
    phs = layout_token_info.get("placeholders", [])
    # 1. Exact idx match (treat missing idx on title/ctrTitle as "0" per OOXML default)
    for ph in phs:
        raw_idx = ph.get("idx")
        norm_idx = "0" if (raw_idx is None and ph.get("type") in ("title", "ctrTitle")) else (str(raw_idx) if raw_idx is not None else None)
        if norm_idx == idx_str:
            return ph
    # 2. Semantic type fallback
    ptype = shape.placeholder_format.type
    want_types = (
        {"title", "ctrTitle"} if ptype in TITLE_TYPES
        else {"subTitle"} if ptype in SUBTITLE_TYPES
        else {"body", "obj"} if ptype in BODY_TYPES
        else {"pic"} if ptype in PIC_TYPES
        else set()
    )
    for ph in phs:
        if ph.get("type") in want_types:
            return ph
    return None


def get_resolved_placeholder_box(
    shape: Any,
    layout_token_info: Dict[str, Any],
    fallback_bounds: Dict[str, Any],
) -> Tuple[int, int, int, int]:
    """Return (x_emu, y_emu, w_emu, h_emu) for a shape, falling back to layout token geometry."""
    if None not in (shape.left, shape.top, shape.width, shape.height):
        return int(shape.left), int(shape.top), int(shape.width), int(shape.height)
    matched = _find_layout_token_placeholder(shape, layout_token_info)
    if matched and matched.get("geometry"):
        g = matched["geometry"]
        return g["x_emu"], g["y_emu"], g["w_emu"], g["h_emu"]
    return (
        fallback_bounds["x_emu"],
        fallback_bounds["y_emu"],
        fallback_bounds["w_emu"],
        fallback_bounds["h_emu"],
    )


def get_inherited_placeholder_font_pt(
    shape: Any,
    layout_token_info: Dict[str, Any],
) -> Optional[float]:
    """Return resolved inherited font size (pt) from layout/master/txStyles if available."""
    matched = _find_layout_token_placeholder(shape, layout_token_info)
    if matched:
        fpt = (matched.get("resolved_style") or {}).get("font_pt")
        if isinstance(fpt, (int, float)) and fpt > 0:
            return float(fpt)
    return None


def body_bullet_indent_pt(shape: Any) -> float:
    """Bullet gutter the inherited list style consumes at level 0 (0 for plain textboxes)."""
    try:
        if not getattr(shape, "is_placeholder", False):
            return 0.0
        if not is_ph_of_types(shape, BODY_TYPES):
            return 0.0
    except (ValueError, AttributeError):
        return 0.0
    # A placeholder whose own bodyPr disables bullets does not consume the gutter.
    try:
        bodyPr = shape.text_frame._txBody.find(qn("a:bodyPr"))
    except (AttributeError, ValueError):
        bodyPr = None
    if bodyPr is not None:
        for child in bodyPr:
            if child.tag in (qn("a:buNone"),):
                return 0.0
    return BULLET_INDENT_PT


def resolve_placeholder_font_fit(
    shape: Any,
    layout_token_info: Dict[str, Any],
    paragraphs: List[Tuple[str, int]],
    box_w_emu: int,
    box_h_emu: int,
    default_target_pt: float,
    floor_pt: float,
    line_spacing: float = 1.2,
    space_after_pt: float = 6.0,
    bullet_indent_pt: Optional[float] = None,
) -> Tuple[Optional[float], float, bool, int, int, str, Optional[float]]:
    """Preserve template inherited font size when compliant & non-overflowing; override only when needed.

    Returns: (write_font_pt_or_none, effective_pt, overflow_at_floor, est_lines, cap_lines, mode, inherited_pt)
    """
    if bullet_indent_pt is None:
        bullet_indent_pt = body_bullet_indent_pt(shape)
    inherited_pt = get_inherited_placeholder_font_pt(shape, layout_token_info)
    target_pt = inherited_pt if (inherited_pt is not None and inherited_pt >= floor_pt) else default_target_pt
    chosen_pt, over, est_l, cap_l = choose_font_size_with_floor(
        paragraphs,
        box_w_emu,
        box_h_emu,
        target_pt=target_pt,
        floor_pt=floor_pt,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
        bullet_indent_pt=bullet_indent_pt,
    )
    if (
        inherited_pt is not None
        and inherited_pt >= floor_pt
        and abs(chosen_pt - inherited_pt) < 0.05
        and not over
    ):
        return None, inherited_pt, False, est_l, cap_l, "inherited", inherited_pt
    return chosen_pt, chosen_pt, over, est_l, cap_l, "explicit_override", inherited_pt


def set_dynamic_slidenum(shape: Any, slide_number: int) -> None:
    """Populate a placeholder/textbox with a native a:fld type='slidenum' field."""
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p_el = p._p
    fld = OxmlElement("a:fld")
    fld.set("id", "{" + str(uuid.uuid5(uuid.NAMESPACE_DNS, f"slidenum-{slide_number}")).upper() + "}")
    fld.set("type", "slidenum")
    rpr = OxmlElement("a:rPr")
    rpr.set("lang", "en-US")
    rpr.set("smtClean", "0")
    fld.append(rpr)
    t = OxmlElement("a:t")
    t.text = str(slide_number)
    fld.append(t)
    p_el.append(fld)


_INLINE_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")


def _split_inline_bold(text: str, base_bold: bool) -> List[Tuple[str, bool]]:
    if base_bold or "**" not in text:
        return [(text, base_bold)]
    segs: List[Tuple[str, bool]] = []
    pos = 0
    for m in _INLINE_BOLD_RE.finditer(text):
        if m.start() > pos:
            segs.append((text[pos:m.start()], False))
        segs.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        segs.append((text[pos:], False))
    return segs or [(text, base_bold)]


def write_text_paragraphs(
    shape: Any,
    items: List[Tuple[str, int, bool]],
    font_pt: Optional[float] = None,
    line_spacing: float = 1.2,
    space_after_pt: float = 6.0,
    align: Optional[Any] = None,
    color_rgb: Optional[RGBColor] = None,
) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, (text, level, bold) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = max(0, min(8, level))
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after_pt) if i < len(items) - 1 else Pt(0)
        if align is not None:
            p.alignment = align
        for seg_text, seg_bold in _split_inline_bold(text, bold):
            run = p.add_run()
            run.text = seg_text
            if font_pt is not None:
                run.font.size = Pt(font_pt)
            if seg_bold:
                run.font.bold = True
            if color_rgb is not None:
                run.font.color.rgb = color_rgb


def normalize_body_items(body: Any) -> List[Tuple[str, int, bool]]:
    items: List[Tuple[str, int, bool]] = []
    if isinstance(body, str) and body.strip():
        for line in body.splitlines():
            if line.strip():
                items.append((line.strip(), 0, False))
    elif isinstance(body, list):
        for entry in body:
            if isinstance(entry, str) and entry.strip():
                items.append((entry.strip(), 0, False))
            elif isinstance(entry, dict):
                txt = str(entry.get("text", "")).strip()
                if txt:
                    items.append((txt, int(entry.get("level", 0)), bool(entry.get("bold", False))))
    return items


# ---------------------------------------------------------------------------
# Contain-Fit Figure Placement & Native Tables
# ---------------------------------------------------------------------------

def contain_fit_box(
    img_w: int,
    img_h: int,
    box_x: int,
    box_y: int,
    box_w: int,
    box_h: int,
    crop: Optional[Dict[str, float]] = None,
) -> Tuple[int, int, int, int, float]:
    """Compute centered uniform-scale contain-fit rect inside (box_x, box_y, box_w, box_h)."""
    c = crop or {"l": 0.0, "t": 0.0, "r": 0.0, "b": 0.0}
    eff_w = img_w * max(0.05, 1.0 - c.get("l", 0.0) - c.get("r", 0.0))
    eff_h = img_h * max(0.05, 1.0 - c.get("t", 0.0) - c.get("b", 0.0))
    scale = min(box_w / eff_w, box_h / eff_h)
    disp_w = int(round(eff_w * scale))
    disp_h = int(round(eff_h * scale))
    x = box_x + (box_w - disp_w) // 2
    y = box_y + (box_h - disp_h) // 2
    eff_dpi = min(eff_w / (disp_w / EMU_PER_INCH), eff_h / (disp_h / EMU_PER_INCH))
    return x, y, disp_w, disp_h, round(eff_dpi, 1)


def resolve_input_path(raw_path: str, base_dirs: List[Path]) -> Path:
    p = Path(raw_path)
    if p.is_file():
        return p
    for base in base_dirs:
        cand = base / raw_path
        if cand.is_file():
            return cand
    raise AdaptError(f"Referenced figure file does not exist: {raw_path}")


def place_figure(
    slide: Any,
    fig_spec: Dict[str, Any],
    box: Tuple[int, int, int, int],
    base_dirs: List[Path],
    caption_pt: float,
    caption_color: RGBColor,
) -> Dict[str, Any]:
    img_path = resolve_input_path(str(fig_spec["path"]), base_dirs)
    with Image.open(img_path) as im:
        img_w, img_h = im.size

    caption = str(fig_spec.get("caption") or "").strip()
    locator = str(fig_spec.get("source_locator") or "").strip()
    cap_text = caption
    if locator and locator not in caption:
        cap_text = f"{caption} ({locator})" if caption else f"Source: {locator}"

    bx, by, bw, bh = box
    caption_h = int(0.42 * EMU_PER_INCH) if cap_text else 0
    img_box_h = max(int(0.8 * EMU_PER_INCH), bh - caption_h - (int(0.06 * EMU_PER_INCH) if cap_text else 0))

    crop = fig_spec.get("crop") or {}
    x, y, w, h, eff_dpi = contain_fit_box(img_w, img_h, bx, by, bw, img_box_h, crop)
    pic = slide.shapes.add_picture(str(img_path), Emu(x), Emu(y), width=Emu(w), height=Emu(h))
    if crop:
        pic.crop_left = float(crop.get("l", 0.0))
        pic.crop_top = float(crop.get("t", 0.0))
        pic.crop_right = float(crop.get("r", 0.0))
        pic.crop_bottom = float(crop.get("b", 0.0))

    if cap_text:
        cap_y = y + h + int(0.05 * EMU_PER_INCH)
        cap_h = max(int(0.28 * EMU_PER_INCH), (by + bh) - cap_y)
        tb = slide.shapes.add_textbox(Emu(bx), Emu(cap_y), Emu(bw), Emu(cap_h))
        tb.name = "Figure caption"
        write_text_paragraphs(
            tb,
            [(cap_text, 0, False)],
            font_pt=caption_pt,
            line_spacing=1.15,
            space_after_pt=0,
            align=PP_ALIGN.CENTER,
            color_rgb=caption_color,
        )

    return {
        "path": str(img_path),
        "native_px": [img_w, img_h],
        "display_box_in": [round(x / EMU_PER_INCH, 3), round(y / EMU_PER_INCH, 3), round(w / EMU_PER_INCH, 3), round(h / EMU_PER_INCH, 3)],
        "effective_dpi": eff_dpi,
        "crop": crop,
        "caption": cap_text,
    }


def place_native_table(
    slide: Any,
    tbl_spec: Dict[str, Any],
    box: Tuple[int, int, int, int],
    accent_rgb: RGBColor,
    text_rgb: RGBColor,
    caption_pt: float,
    min_table_pt: float = 12.0,
) -> Dict[str, Any]:
    headers = [str(h) for h in (tbl_spec.get("headers") or [])]
    rows = [[str(c) for c in r] for r in (tbl_spec.get("rows") or [])]
    n_cols = max(len(headers), max((len(r) for r in rows), default=0))
    n_rows = (1 if headers else 0) + len(rows)
    if n_cols == 0 or n_rows == 0:
        raise AdaptError("Table specification has zero rows or columns")

    bx, by, bw, bh = box
    cap = str(tbl_spec.get("caption") or "").strip()
    loc = str(tbl_spec.get("source_locator") or "").strip()
    cap_text = f"{cap} ({loc})" if (cap and loc and loc not in cap) else (cap or (f"Source: {loc}" if loc else ""))
    cap_h = int(0.35 * EMU_PER_INCH) if cap_text else 0
    avail_h = max(int(0.8 * EMU_PER_INCH), bh - cap_h - (int(0.06 * EMU_PER_INCH) if cap_text else 0))

    # Density-aware font sizing & compact table height (avoid stretching small tables over entire slide)
    col_w_pt = max(40.0, (bw / EMU_PER_PT) / n_cols - 10.0)
    all_rows = ([headers] if headers else []) + rows
    target_pt = max(min_table_pt, 14.0)
    chosen_pt = min_table_pt
    row_lines: List[int] = []
    for cand in range(int(round(target_pt)), int(round(min_table_pt)) - 1, -1):
        fpt = float(cand)
        rl = [max(estimate_wrapped_lines(c, col_w_pt, fpt) for c in (r or [""])) for r in all_rows]
        needed_pt = sum(lines * (fpt * 1.25) + 12.0 for lines in rl)
        if needed_pt * EMU_PER_PT <= avail_h:
            chosen_pt = fpt
            row_lines = rl
            break
    if not row_lines:
        chosen_pt = min_table_pt
        row_lines = [max(estimate_wrapped_lines(c, col_w_pt, chosen_pt) for c in (r or [""])) for r in all_rows]

    desired_h_emu = int(round(sum(lines * (chosen_pt * 1.35) + 14.0 for lines in row_lines) * EMU_PER_PT))
    tbl_h = min(avail_h, max(int(0.75 * EMU_PER_INCH), desired_h_emu))
    cell_font_pt = chosen_pt

    # Center the whole table+caption block vertically inside its container so a compact table does
    # not sit marooned at the top of a tall region (the "undersized table in a corner" failure).
    cap_gap = int(0.06 * EMU_PER_INCH) if cap_text else 0
    cap_block_h = (cap_gap + cap_h) if cap_text else 0
    block_h = tbl_h + cap_block_h
    tbl_x, tbl_y = bx, by + max(0, (bh - block_h) // 2)

    shape = slide.shapes.add_table(n_rows, n_cols, Emu(tbl_x), Emu(tbl_y), Emu(bw), Emu(tbl_h))
    table = shape.table
    # Distribute row heights proportionally to wrapped lines
    total_units = sum(max(1, l) for l in row_lines)
    for r_i, lines in enumerate(row_lines):
        table.rows[r_i].height = Emu(max(int(0.28 * EMU_PER_INCH), int(round(tbl_h * max(1, lines) / total_units))))

    row_idx = 0
    if headers:
        for c in range(n_cols):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = accent_rgb
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = headers[c] if c < len(headers) else ""
            write_text_paragraphs(
                cell,
                [(val, 0, True)],
                font_pt=cell_font_pt,
                line_spacing=1.1,
                space_after_pt=0,
                align=PP_ALIGN.CENTER,
                color_rgb=RGBColor(255, 255, 255),
            )
        row_idx = 1

    for r_offset, row_vals in enumerate(rows):
        for c in range(n_cols):
            cell = table.cell(row_idx + r_offset, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(247, 249, 252) if r_offset % 2 == 1 else RGBColor(255, 255, 255)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = row_vals[c] if c < len(row_vals) else ""
            is_num = bool(NUMBER_CELL_RE.match(val.strip()))
            write_text_paragraphs(
                cell,
                [(val, 0, False)],
                font_pt=cell_font_pt,
                line_spacing=1.1,
                space_after_pt=0,
                align=PP_ALIGN.RIGHT if is_num else PP_ALIGN.LEFT,
                color_rgb=text_rgb,
            )

    if cap_text:
        cap_y = tbl_y + tbl_h + cap_gap
        tb = slide.shapes.add_textbox(Emu(tbl_x), Emu(cap_y), Emu(bw), Emu(max(int(0.28 * EMU_PER_INCH), cap_h)))
        tb.name = "Table caption"
        write_text_paragraphs(
            tb,
            [(cap_text, 0, False)],
            font_pt=caption_pt,
            line_spacing=1.15,
            space_after_pt=0,
            align=PP_ALIGN.LEFT,
            color_rgb=RGBColor(90, 102, 115),
        )
    return {
        "rows": n_rows,
        "cols": n_cols,
        "cell_font_pt": round(cell_font_pt, 1),
        "table_height_in": round(tbl_h / EMU_PER_INCH, 3),
        "overflow_risk": desired_h_emu > avail_h,
    }


# ---------------------------------------------------------------------------
# Starting-Deck Migration (Shape / Media / Chart / Link / ID Remapping)
# ---------------------------------------------------------------------------

def next_free_shape_id(slide: Any) -> int:
    max_id = 1
    for cnv in slide.shapes._spTree.iter(qn("p:cNvPr")):
        raw = cnv.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def reassign_shape_ids(elem: Any, start_id: int) -> Tuple[int, Dict[str, str]]:
    """Assign fresh unique p:cNvPr/@id values and remap connector stCxn/endCxn."""
    id_map: Dict[str, str] = {}
    cur = start_id
    for cnv in elem.iter(qn("p:cNvPr")):
        old = cnv.get("id")
        new = str(cur)
        cur += 1
        if old is not None:
            id_map[old] = new
        cnv.set("id", new)
    for tag_name in ("a:stCxn", "a:endCxn"):
        for cxn in elem.iter(qn(tag_name)):
            old = cxn.get("id")
            if old in id_map:
                cxn.set("id", id_map[old])
    return cur, id_map


def unique_packuri(pkg: Any, template_partname: str) -> PackURI:
    existing = {str(p.partname) for p in pkg.iter_parts()}
    if template_partname not in existing:
        return PackURI(template_partname)
    base, ext = posixpath.splitext(template_partname)
    base = re.sub(r"\d+$", "", base)
    n = 1
    while f"{base}{n}{ext}" in existing:
        n += 1
    return PackURI(f"{base}{n}{ext}")


def clone_related_part(src_part: Any, dst_slide_part: Any, memo: Dict[str, Any]) -> Any:
    key = str(src_part.partname)
    if key in memo:
        return memo[key]
    dst_pkg = dst_slide_part.package
    new_uri = unique_packuri(dst_pkg, key)
    new_part = Part(new_uri, src_part.content_type, src_part.blob, dst_pkg)
    memo[key] = new_part
    for rel in src_part.rels.values():
        if rel.is_external:
            new_part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            target = rel.target_part
            if "slideLayout" in str(target.partname) or "slideMaster" in str(target.partname):
                continue
            cloned_child = clone_related_part(target, dst_slide_part, memo)
            new_part.rels.get_or_add(rel.reltype, cloned_child)
    return new_part


def remap_element_rels(
    elem: Any,
    src_slide: Any,
    dst_slide: Any,
    slide_part_map: Dict[str, Any],
    part_memo: Dict[str, Any],
) -> None:
    rel_attrs = (qn("r:id"), qn("r:embed"), qn("r:link"))
    for node in elem.iter():
        for attr in rel_attrs:
            old_rid = node.get(attr)
            if not old_rid or old_rid not in src_slide.part.rels:
                continue
            rel = src_slide.part.rels[old_rid]
            if rel.is_external:
                new_rid = dst_slide.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
                node.set(attr, new_rid)
            else:
                target_part = rel.target_part
                tname = str(target_part.partname).lstrip("/")
                if tname in slide_part_map:
                    new_rid = dst_slide.part.rels.get_or_add(rel.reltype, slide_part_map[tname].part)
                    node.set(attr, new_rid)
                elif "media/" in tname:
                    _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(target_part.blob))
                    node.set(attr, new_rid)
                elif "slideLayout" not in tname and "notesSlide" not in tname:
                    cloned = clone_related_part(target_part, dst_slide.part, part_memo)
                    new_rid = dst_slide.part.rels.get_or_add(rel.reltype, cloned)
                    node.set(attr, new_rid)


def scale_xfrm_uniform(
    elem: Any,
    src_w: int,
    src_h: int,
    dst_w: int,
    dst_h: int,
) -> None:
    if src_w == dst_w and src_h == dst_h:
        return
    scale = min(dst_w / src_w, dst_h / src_h)
    dx = int(round((dst_w - src_w * scale) / 2.0))
    dy = int(round((dst_h - src_h * scale) / 2.0))
    xfrm = elem.find(f".//{qn('a:xfrm')}")
    if xfrm is None:
        return
    off = xfrm.find(qn("a:off"))
    ext = xfrm.find(qn("a:ext"))
    if off is not None and ext is not None:
        x = int(round(int(off.get("x", "0")) * scale)) + dx
        y = int(round(int(off.get("y", "0")) * scale)) + dy
        cx = int(round(int(ext.get("cx", "0")) * scale))
        cy = int(round(int(ext.get("cy", "0")) * scale))
        off.set("x", str(max(0, x)))
        off.set("y", str(max(0, y)))
        ext.set("cx", str(max(1, cx)))
        ext.set("cy", str(max(1, cy)))


def copy_txbody_into_placeholder(
    src_shape: Any,
    dst_placeholder: Any,
    src_slide: Any,
    dst_slide: Any,
    slide_part_map: Dict[str, Any],
    part_memo: Dict[str, Any],
) -> None:
    src_tx = src_shape._element.find(qn("p:txBody"))
    dst_tx = dst_placeholder._element.find(qn("p:txBody"))
    if src_tx is None or dst_tx is None:
        return
    # Preserve destination bodyPr & lstStyle (template inheritance), copy paragraphs + remap hyperlinks
    for p in list(dst_tx.findall(qn("a:p"))):
        dst_tx.remove(p)
    for p in src_tx.findall(qn("a:p")):
        p_copy = copy.deepcopy(p)
        remap_element_rels(p_copy, src_slide, dst_slide, slide_part_map, part_memo)
        dst_tx.append(p_copy)


def _shape_cnvpr_id(shape: Any) -> Optional[str]:
    cnv = shape._element.find(f".//{qn('p:cNvPr')}")
    return cnv.get("id") if cnv is not None else None


def migrate_starting_slide(
    src_slide: Any,
    dst_slide: Any,
    src_size: Tuple[int, int],
    dst_size: Tuple[int, int],
    slide_part_map: Dict[str, Any],
    part_memo: Dict[str, Any],
    override_title: Optional[str],
    override_body: List[Tuple[str, int, bool]],
) -> Dict[str, Any]:
    """Migrate a starting-deck slide into a real template layout slide with slide-wide ID & rel remapping."""
    dst_titles = [s for s in dst_slide.placeholders if is_ph_of_types(s, TITLE_TYPES)]
    dst_subtitles = [s for s in dst_slide.placeholders if is_ph_of_types(s, SUBTITLE_TYPES)]
    dst_bodies = [s for s in dst_slide.placeholders if is_ph_of_types(s, BODY_TYPES)]

    used_title = False
    used_subtitle = False
    used_body_idx = 0
    next_id = next_free_shape_id(dst_slide)
    slide_id_map: Dict[str, str] = {}
    cloned_elements: List[Any] = []

    for src_shape in src_slide.shapes:
        if is_ph_of_types(src_shape, ALL_FOOTER_TYPES):
            continue  # footers/slide numbers are handled by template inheritance
        src_sid = _shape_cnvpr_id(src_shape)
        if is_ph_of_types(src_shape, TITLE_TYPES) and dst_titles and not used_title:
            if not override_title:
                copy_txbody_into_placeholder(src_shape, dst_titles[0], src_slide, dst_slide, slide_part_map, part_memo)
            dst_sid = _shape_cnvpr_id(dst_titles[0])
            if src_sid and dst_sid:
                slide_id_map[src_sid] = dst_sid
            used_title = True
            continue
        if is_ph_of_types(src_shape, SUBTITLE_TYPES) and dst_subtitles and not used_subtitle:
            copy_txbody_into_placeholder(src_shape, dst_subtitles[0], src_slide, dst_slide, slide_part_map, part_memo)
            dst_sid = _shape_cnvpr_id(dst_subtitles[0])
            if src_sid and dst_sid:
                slide_id_map[src_sid] = dst_sid
            used_subtitle = True
            continue
        if is_ph_of_types(src_shape, BODY_TYPES) and used_body_idx < len(dst_bodies):
            if not override_body:
                copy_txbody_into_placeholder(
                    src_shape, dst_bodies[used_body_idx], src_slide, dst_slide, slide_part_map, part_memo
                )
            dst_sid = _shape_cnvpr_id(dst_bodies[used_body_idx])
            if src_sid and dst_sid:
                slide_id_map[src_sid] = dst_sid
            used_body_idx += 1
            continue

        # Clone non-placeholder or overflow shapes (pictures, tables, charts, connectors, custom shapes)
        cloned = copy.deepcopy(src_shape._element)
        nv_pr = cloned.find(f".//{qn('p:nvPr')}")
        if nv_pr is not None:
            ph_el = nv_pr.find(qn("p:ph"))
            if ph_el is not None:
                nv_pr.remove(ph_el)
        # Pass A: assign fresh unique IDs and accumulate into slide-wide slide_id_map
        for cnv in cloned.iter(qn("p:cNvPr")):
            old_id = cnv.get("id")
            new_id = str(next_id)
            next_id += 1
            if old_id is not None:
                slide_id_map[old_id] = new_id
            cnv.set("id", new_id)
        remap_element_rels(cloned, src_slide, dst_slide, slide_part_map, part_memo)
        scale_xfrm_uniform(cloned, src_size[0], src_size[1], dst_size[0], dst_size[1])
        cloned_elements.append(cloned)

    # Pass B: rewrite all connector stCxn/endCxn using the complete slide-wide ID map
    for cloned in cloned_elements:
        for tag_name in ("a:stCxn", "a:endCxn"):
            for cxn in cloned.iter(qn(tag_name)):
                old_ref = cxn.get("id")
                if old_ref in slide_id_map:
                    cxn.set("id", slide_id_map[old_ref])
        dst_slide.shapes._spTree.append(cloned)

    orig_notes = ""
    if src_slide.has_notes_slide and src_slide.notes_slide.notes_text_frame:
        orig_notes = src_slide.notes_slide.notes_text_frame.text.strip()

    return {
        "rebound_title": used_title,
        "rebound_subtitle": used_subtitle,
        "rebound_bodies": used_body_idx,
        "cloned_non_placeholder_shapes": len(cloned_elements),
        "original_notes_present": bool(orig_notes),
        "original_notes": orig_notes,
    }


# ---------------------------------------------------------------------------
# Main Adaptation Driver
# ---------------------------------------------------------------------------

def adapt(args: argparse.Namespace) -> Dict[str, Any]:
    if Presentation is None:
        raise AdaptError(f"python-pptx / Pillow unavailable: {IMPORT_ERROR}")

    raw_plan = read_json(args.plan)
    plan, plan_errors, plan_warnings = normalize_and_validate_plan(raw_plan)
    if plan_errors:
        raise AdaptError("Invalid deck_plan.json:\n  - " + "\n  - ".join(plan_errors))

    if not args.template.is_file():
        raise AdaptError(f"Template PPTX not found: {args.template}")

    # Extract template design tokens first (pure stdlib)
    tokens = it.extract_template_tokens(args.template)
    layout_token_map: Dict[str, Dict[str, Any]] = {}
    master_theme_map: Dict[str, Dict[str, Any]] = {}
    for m in tokens["slide_masters"]:
        master_theme_map[m["part"]] = m.get("theme") or {}
        for lyt in m.get("layouts", []):
            layout_token_map[lyt["part"]] = lyt

    prs = Presentation(str(args.template))
    remove_existing_slides(prs)

    src_prs = None
    if args.starting_deck:
        if not args.starting_deck.is_file():
            raise AdaptError(f"Starting deck not found: {args.starting_deck}")
        src_prs = Presentation(str(args.starting_deck))

    constraints = plan["constraints"]
    min_title_pt = float(args.min_title_pt or constraints.get("min_title_pt") or 24.0)
    min_body_pt = float(args.min_body_pt or constraints.get("min_body_pt") or 16.0)
    min_table_pt = float(args.min_table_pt or constraints.get("min_table_pt") or 12.0)
    min_caption_pt = float(args.min_caption_pt or constraints.get("min_caption_pt") or 11.0)
    default_footer = str(constraints.get("footer_text") or "").strip()
    require_slidenum = bool(constraints.get("require_slide_number", True))

    base_dirs = [args.plan.parent.resolve(), args.template.parent.resolve(), Path.cwd()]
    if args.starting_deck:
        base_dirs.insert(0, args.starting_deck.parent.resolve())

    # Pass 1: create all slides through real template layouts (so internal slide links can map)
    created_slides: List[Tuple[Dict[str, Any], Any, str]] = []
    slide_part_map: Dict[str, Any] = {}
    for s_spec in plan["slides"]:
        layout = select_layout(prs, s_spec["layout"])
        slide = prs.slides.add_slide(layout)
        lyt_part = str(layout.part.partname).lstrip("/")
        created_slides.append((s_spec, slide, lyt_part))
        if src_prs is not None and s_spec.get("source_slide") is not None:
            src_idx = int(s_spec["source_slide"])
            if 1 <= src_idx <= len(src_prs.slides):
                src_part_name = str(src_prs.slides[src_idx - 1].part.partname).lstrip("/")
                slide_part_map[src_part_name] = slide

    # Pass 2: populate content, migrate starting-deck shapes, fit text/figures/tables, notes
    part_memo: Dict[str, Any] = {}
    slide_reports: List[Dict[str, Any]] = []
    evidence_entries: List[Dict[str, Any]] = []
    notes_md_lines: List[str] = [
        f"# Speaker Notes — Case {plan.get('case_id', 'unknown')}",
        "",
        f"- Audience: {constraints.get('audience')}",
        f"- Goal: {constraints.get('goal')}",
        f"- Fixed slides: {constraints.get('slide_count')} | Total seconds: {constraints.get('total_seconds')}",
        "",
    ]
    all_warnings: List[str] = list(plan_warnings)
    title_fits: List[Dict[str, Any]] = []
    body_fits: List[Dict[str, Any]] = []

    for s_spec, slide, lyt_part in created_slides:
        s_num = int(s_spec["slide"])
        lyt_info = layout_token_map.get(lyt_part, {})
        safe_bounds = lyt_info.get("safe_content_bounds") or {
            "x_emu": int(0.5 * EMU_PER_INCH),
            "y_emu": int(1.3 * EMU_PER_INCH),
            "w_emu": int(prs.slide_width - 1.0 * EMU_PER_INCH),
            "h_emu": int(prs.slide_height - 1.9 * EMU_PER_INCH),
        }
        master_part = lyt_info.get("master_part", "")
        theme_colours = (master_theme_map.get(master_part) or {}).get("colours") or {}
        accent_rgb = parse_hex_rgb(theme_colours.get("accent1"), (31, 78, 121))
        text_rgb = parse_hex_rgb(theme_colours.get("dk1"), (27, 36, 48))
        muted_rgb = parse_hex_rgb(theme_colours.get("dk2"), (90, 102, 115))

        s_report: Dict[str, Any] = {
            "slide": s_num,
            "kind": s_spec["kind"],
            "role": s_spec.get("role", ""),
            "layout_part": lyt_part,
            "layout_name": lyt_info.get("name"),
            "fit_diagnostics": [],
            "figures": [],
            "tables": [],
        }

        title_text = str(s_spec.get("title") or "").strip()
        subtitle_text = str(s_spec.get("subtitle") or "").strip()
        body_items = normalize_body_items(s_spec.get("body"))

        # Optional starting-deck migration
        orig_notes = ""
        if src_prs is not None and s_spec.get("source_slide") is not None:
            src_idx = int(s_spec["source_slide"])
            if 1 <= src_idx <= len(src_prs.slides):
                mig = migrate_starting_slide(
                    src_prs.slides[src_idx - 1],
                    slide,
                    (int(src_prs.slide_width), int(src_prs.slide_height)),
                    (int(prs.slide_width), int(prs.slide_height)),
                    slide_part_map,
                    part_memo,
                    override_title=title_text or None,
                    override_body=body_items,
                )
                orig_notes = mig.pop("original_notes", "")
                s_report["migration"] = mig
            else:
                all_warnings.append(f"slide {s_num}: source_slide={src_idx} out of range for starting deck")

        # 1. Title placeholder
        if title_text:
            title_phs = [p for p in slide.placeholders if is_ph_of_types(p, TITLE_TYPES)]
            if title_phs:
                tph = title_phs[0]
                bx, by, bw, bh = get_resolved_placeholder_box(tph, lyt_info, safe_bounds)
                target_t = 36.0 if s_spec.get("role") == "title" else 28.0
                write_pt, eff_pt, over, est_l, cap_l, fmode, inh_pt = resolve_placeholder_font_fit(
                    tph, lyt_info, [(title_text, 0)], bw, bh,
                    default_target_pt=target_t, floor_pt=min_title_pt, line_spacing=1.15, space_after_pt=0.0,
                )
                write_text_paragraphs(tph, [(title_text, 0, False)], font_pt=write_pt, line_spacing=1.15, space_after_pt=0)
                diag = {
                    "slot": "title", "chosen_pt": eff_pt, "font_size_mode": fmode,
                    "inherited_pt": inh_pt, "overflow_at_floor": over,
                    "est_lines": est_l, "cap_lines": cap_l,
                }
                s_report["fit_diagnostics"].append(diag)
                title_fits.append({
                    "slide": s_num, "shape": tph, "text": title_text,
                    "effective_pt": eff_pt, "role": s_spec.get("role"),
                    "kind": s_spec["kind"], "diag": diag,
                })
                if over:
                    all_warnings.append(f"slide {s_num}: title may overflow even at floor {min_title_pt}pt; shorten title")
            else:
                # Documented bounded fallback inside top band
                tb = slide.shapes.add_textbox(
                    Emu(safe_bounds["x_emu"]), Emu(int(0.35 * EMU_PER_INCH)),
                    Emu(safe_bounds["w_emu"]), Emu(int(0.85 * EMU_PER_INCH)),
                )
                write_text_paragraphs(tb, [(title_text, 0, True)], font_pt=max(min_title_pt, 26.0), color_rgb=text_rgb)
                s_report["fit_diagnostics"].append({"slot": "title", "fallback_bounded_shape": True})

        # 2. Subtitle placeholder
        if subtitle_text:
            sub_phs = [p for p in slide.placeholders if is_ph_of_types(p, SUBTITLE_TYPES)]
            if sub_phs:
                write_text_paragraphs(sub_phs[0], [(subtitle_text, 0, False)], font_pt=20.0, line_spacing=1.2)
            else:
                tb = slide.shapes.add_textbox(
                    Emu(safe_bounds["x_emu"]), Emu(safe_bounds["y_emu"]),
                    Emu(safe_bounds["w_emu"]), Emu(int(0.7 * EMU_PER_INCH)),
                )
                write_text_paragraphs(tb, [(subtitle_text, 0, False)], font_pt=18.0, color_rgb=muted_rgb)

        # 3. Body / Columns / Figures / Tables layout allocation
        columns = s_spec.get("columns") or []
        figures = s_spec.get("figures") or []
        tables = s_spec.get("tables") or []
        body_phs = [p for p in slide.placeholders if is_ph_of_types(p, BODY_TYPES)]
        pic_phs = [p for p in slide.placeholders if is_ph_of_types(p, PIC_TYPES)]

        sb_x, sb_y, sb_w, sb_h = (
            safe_bounds["x_emu"], safe_bounds["y_emu"], safe_bounds["w_emu"], safe_bounds["h_emu"]
        )
        gutter = int(0.22 * EMU_PER_INCH)

        def _place_all_visuals(v_box: Tuple[int, int, int, int]) -> None:
            """Place ALL figures and ALL tables cleanly inside v_box without dropping any item."""
            visuals: List[Tuple[str, Dict[str, Any]]] = [("figure", f) for f in figures] + [("table", t) for t in tables]
            if not visuals:
                return
            vx, vy, vw, vh = v_box
            n_vis = len(visuals)
            # Side-by-side when wide container and <= 3 visuals; stacked when narrow
            side_by_side = (vw >= vh * 1.15) and (n_vis <= 3) and not (len(figures) >= 1 and len(tables) >= 1 and vw < int(8.5 * EMU_PER_INCH))
            if side_by_side and n_vis > 1:
                slot_w = (vw - gutter * (n_vis - 1)) // n_vis
                for idx_v, (vkind, vspec) in enumerate(visuals):
                    box_v = (vx + idx_v * (slot_w + gutter), vy, slot_w, vh)
                    if vkind == "figure":
                        s_report["figures"].append(place_figure(slide, vspec, box_v, base_dirs, min_caption_pt, muted_rgb))
                    else:
                        s_report["tables"].append(place_native_table(slide, vspec, box_v, accent_rgb, text_rgb, min_caption_pt, min_table_pt))
            else:
                slot_h = (vh - gutter * (n_vis - 1)) // n_vis
                for idx_v, (vkind, vspec) in enumerate(visuals):
                    box_v = (vx, vy + idx_v * (slot_h + gutter), vw, slot_h)
                    if vkind == "figure":
                        s_report["figures"].append(place_figure(slide, vspec, box_v, base_dirs, min_caption_pt, muted_rgb))
                    else:
                        s_report["tables"].append(place_native_table(slide, vspec, box_v, accent_rgb, text_rgb, min_caption_pt, min_table_pt))

        has_visuals = bool(figures or tables)

        if columns:
            n_cols = len(columns)
            # If visuals ALSO exist alongside columns, split safe_bounds vertically (48% columns top, 52% visuals bottom)
            if has_visuals:
                col_band_h = int((sb_h - gutter) * 0.48)
                vis_band_y = sb_y + col_band_h + gutter
                vis_band_h = sb_h - col_band_h - gutter
                col_band = (sb_x, sb_y, sb_w, col_band_h)
                vis_band = (sb_x, vis_band_y, sb_w, vis_band_h)
            else:
                col_band = (sb_x, sb_y, sb_w, sb_h)
                vis_band = None

            cb_x, cb_y, cb_w, cb_h = col_band
            use_native_multi_ph = (len(body_phs) >= n_cols) and not has_visuals
            col_targets: List[Tuple[Any, Tuple[int, int, int, int], List[Tuple[str, int, bool]]]] = []
            col_w = (cb_w - gutter * (n_cols - 1)) // n_cols

            for idx_c, col in enumerate(columns):
                heading = str(col.get("heading") or "").strip()
                c_items = normalize_body_items(col.get("bullets") or col.get("body"))
                if heading:
                    c_items = [(heading, 0, True)] + c_items
                if use_native_multi_ph:
                    target_sh = body_phs[idx_c]
                    cbox = get_resolved_placeholder_box(target_sh, lyt_info, safe_bounds)
                else:
                    # Unified non-overlapping equal-width geometry across all columns (fixes F09)
                    cx = cb_x + idx_c * (col_w + gutter)
                    cbox = (cx, cb_y, col_w, cb_h)
                    if idx_c < len(body_phs):
                        target_sh = body_phs[idx_c]
                        target_sh.left, target_sh.top, target_sh.width, target_sh.height = (
                            Emu(cbox[0]), Emu(cbox[1]), Emu(cbox[2]), Emu(cbox[3])
                        )
                    else:
                        target_sh = slide.shapes.add_textbox(Emu(cbox[0]), Emu(cbox[1]), Emu(cbox[2]), Emu(cbox[3]))
                col_targets.append((target_sh, cbox, c_items))

            # Fit each column, then unify effective font size across columns when fallback geometry is used
            raw_fits = []
            for target_sh, cbox, c_items in col_targets:
                raw_fits.append(resolve_placeholder_font_fit(
                    target_sh, lyt_info, [(t, l) for t, l, _ in c_items], cbox[2], cbox[3],
                    default_target_pt=18.0, floor_pt=min_body_pt,
                ))
            unified_pt = min(f[1] for f in raw_fits) if raw_fits else 18.0
            need_unify = (not use_native_multi_ph) or (max(f[1] for f in raw_fits) - min(f[1] for f in raw_fits) > 0.5)

            for idx_c, ((target_sh, cbox, c_items), fit) in enumerate(zip(col_targets, raw_fits)):
                write_pt, eff_pt, over, est_l, cap_l, fmode, inh_pt = fit
                if need_unify:
                    write_pt = unified_pt
                    eff_pt = unified_pt
                    fmode = "explicit_unified_columns"
                write_text_paragraphs(target_sh, c_items, font_pt=write_pt)
                s_report["fit_diagnostics"].append({
                    "slot": f"column_{idx_c + 1}", "chosen_pt": eff_pt, "font_size_mode": fmode,
                    "inherited_pt": inh_pt, "overflow_at_floor": over,
                    "est_lines": est_l, "cap_lines": cap_l,
                })
                if over:
                    all_warnings.append(f"slide {s_num}: column {idx_c + 1} overflows at floor {min_body_pt}pt")

            if vis_band is not None:
                _place_all_visuals(vis_band)

        elif body_items and has_visuals:
            # Split safe area cleanly: 42% text left, 58% visuals right (or dual placeholders)
            if len(body_phs) >= 2:
                b_box = get_resolved_placeholder_box(body_phs[0], lyt_info, safe_bounds)
                v_box = get_resolved_placeholder_box(body_phs[1], lyt_info, safe_bounds)
                text_target = body_phs[0]
            elif body_phs and pic_phs and len(figures) == 1 and not tables:
                b_box = get_resolved_placeholder_box(body_phs[0], lyt_info, safe_bounds)
                v_box = get_resolved_placeholder_box(pic_phs[0], lyt_info, safe_bounds)
                text_target = body_phs[0]
            else:
                left_w = int((sb_w - gutter) * 0.42)
                right_w = sb_w - gutter - left_w
                b_box = (sb_x, sb_y, left_w, sb_h)
                v_box = (sb_x + left_w + gutter, sb_y, right_w, sb_h)
                if body_phs:
                    text_target = body_phs[0]
                    text_target.left, text_target.top, text_target.width, text_target.height = (
                        Emu(b_box[0]), Emu(b_box[1]), Emu(b_box[2]), Emu(b_box[3])
                    )
                else:
                    text_target = slide.shapes.add_textbox(Emu(b_box[0]), Emu(b_box[1]), Emu(b_box[2]), Emu(b_box[3]))

            write_pt, eff_pt, over, est_l, cap_l, fmode, inh_pt = resolve_placeholder_font_fit(
                text_target, lyt_info, [(t, l) for t, l, _ in body_items], b_box[2], b_box[3],
                default_target_pt=18.0, floor_pt=min_body_pt,
            )
            write_text_paragraphs(text_target, body_items, font_pt=write_pt)
            body_diag = {
                "slot": "body", "chosen_pt": eff_pt, "font_size_mode": fmode,
                "inherited_pt": inh_pt, "overflow_at_floor": over,
                "est_lines": est_l, "cap_lines": cap_l,
            }
            s_report["fit_diagnostics"].append(body_diag)
            body_fits.append({
                "slide": s_num, "shape": text_target, "items": list(body_items),
                "effective_pt": eff_pt, "diag": body_diag,
            })
            if over:
                all_warnings.append(f"slide {s_num}: body text overflows at floor {min_body_pt}pt")

            _place_all_visuals(v_box)

        else:
            # Body-only OR visual-only
            if body_items:
                if body_phs:
                    text_target = body_phs[0]
                    b_box = get_resolved_placeholder_box(text_target, lyt_info, safe_bounds)
                else:
                    b_box = (sb_x, sb_y, sb_w, sb_h)
                    text_target = slide.shapes.add_textbox(Emu(sb_x), Emu(sb_y), Emu(sb_w), Emu(sb_h))
                write_pt, eff_pt, over, est_l, cap_l, fmode, inh_pt = resolve_placeholder_font_fit(
                    text_target, lyt_info, [(t, l) for t, l, _ in body_items], b_box[2], b_box[3],
                    default_target_pt=19.0, floor_pt=min_body_pt,
                )
                write_text_paragraphs(text_target, body_items, font_pt=write_pt)
                body_diag = {
                    "slot": "body", "chosen_pt": eff_pt, "font_size_mode": fmode,
                    "inherited_pt": inh_pt, "overflow_at_floor": over,
                    "est_lines": est_l, "cap_lines": cap_l,
                }
                s_report["fit_diagnostics"].append(body_diag)
                body_fits.append({
                    "slide": s_num, "shape": text_target, "items": list(body_items),
                    "effective_pt": eff_pt, "diag": body_diag,
                })
                if over:
                    all_warnings.append(f"slide {s_num}: body text overflows at floor {min_body_pt}pt")

            if has_visuals:
                if len(figures) == 1 and not tables and pic_phs:
                    fbox = get_resolved_placeholder_box(pic_phs[0], lyt_info, safe_bounds)
                    s_report["figures"].append(place_figure(slide, figures[0], fbox, base_dirs, min_caption_pt, muted_rgb))
                else:
                    _place_all_visuals((sb_x, sb_y, sb_w, sb_h))

        # Content accounting check (F01: never silently drop planned figures/tables)
        missing_items: List[str] = []
        if len(s_report["figures"]) != len(figures):
            missing_items.append(f"figures: planned {len(figures)}, placed {len(s_report['figures'])}")
        if len(s_report["tables"]) != len(tables):
            missing_items.append(f"tables: planned {len(tables)}, placed {len(s_report['tables'])}")
        s_report["content_accounting"] = {
            "planned_figures": len(figures),
            "placed_figures": len(s_report["figures"]),
            "planned_tables": len(tables),
            "placed_tables": len(s_report["tables"]),
            "missing_items": missing_items,
        }
        if missing_items:
            raise AdaptError(f"slide {s_num}: content dropped: {', '.join(missing_items)}")

        # 4. Footer & dynamic slide number (reuse template placeholders first)
        footer_text = str(s_spec.get("footer") if s_spec.get("footer") is not None else default_footer).strip()
        if footer_text:
            ftr_phs = [p for p in slide.placeholders if is_ph_of_types(p, FOOTER_TYPES)]
            if ftr_phs:
                write_text_paragraphs(ftr_phs[0], [(footer_text, 0, False)], font_pt=11.0, space_after_pt=0)
            else:
                fy = int(prs.slide_height - 0.48 * EMU_PER_INCH)
                tb = slide.shapes.add_textbox(Emu(safe_bounds["x_emu"]), Emu(fy), Emu(int(prs.slide_width * 0.65)), Emu(int(0.28 * EMU_PER_INCH)))
                tb.name = "Footer"
                write_text_paragraphs(tb, [(footer_text, 0, False)], font_pt=11.0, space_after_pt=0, color_rgb=muted_rgb)

        want_num = s_spec.get("slide_number", require_slidenum and s_spec.get("role") != "title")
        if want_num:
            num_phs = [p for p in slide.placeholders if is_ph_of_types(p, SLIDENUM_TYPES)]
            if num_phs:
                set_dynamic_slidenum(num_phs[0], s_num)
            else:
                nx = int(prs.slide_width - 0.9 * EMU_PER_INCH)
                ny = int(prs.slide_height - 0.48 * EMU_PER_INCH)
                tb = slide.shapes.add_textbox(Emu(nx), Emu(ny), Emu(int(0.65 * EMU_PER_INCH)), Emu(int(0.28 * EMU_PER_INCH)))
                tb.name = "Slide number"
                set_dynamic_slidenum(tb, s_num)

        # 5. Speaker notes (combine planned notes + preserved original notes without duplication)
        planned_notes = s_spec["speaker_notes"].strip()
        final_notes = planned_notes
        if orig_notes and orig_notes not in planned_notes:
            final_notes = f"{planned_notes}\n\n[Preserved starting-deck notes]\n{orig_notes}"
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = final_notes

        # Evidence map & markdown notes
        evidence_entries.append({
            "slide": s_num,
            "kind": s_spec["kind"],
            "role": s_spec.get("role", ""),
            "layout_part": lyt_part,
            "claim": s_spec.get("claim"),
            "evidence_strength": s_spec["evidence_strength"],
            "sources": s_spec.get("source_locators", []),
            "speaker_notes": final_notes,
            "uncertainty": s_spec["uncertainty"],
        })
        notes_md_lines.extend([
            f"## Slide {s_num} ({s_spec.get('role') or s_spec['kind']}, {s_spec['planned_seconds']}s)",
            f"- **Layout**: `{lyt_part}`",
            f"- **Claim**: {s_spec.get('claim') or 'N/A (administrative)'}",
            f"- **Sources**: {', '.join(str(x) for x in s_spec.get('source_locators', [])) or 'None'}",
            f"- **Uncertainty**: {s_spec['uncertainty']}",
            "",
            final_notes,
            "",
        ])
        slide_reports.append(s_report)

    # 6. Deck-wide title size unification (whole-deck consistency, not only the first pages)
    # 7. Deck-wide body size harmonisation (only when the spread is a tuning artefact, not a real
    # density difference: a 16pt wall-of-text slide must not drag the whole deck down).
    if len(body_fits) > 1:
        body_sizes = [b["effective_pt"] for b in body_fits]
        spread = max(body_sizes) - min(body_sizes)
        unified_body_pt = min(body_sizes)
        if 0.05 < spread <= 6.0 and unified_body_pt > min_body_pt:
            adjusted: List[int] = []
            for b in body_fits:
                if abs(b["effective_pt"] - unified_body_pt) > 0.05:
                    write_text_paragraphs(b["shape"], b["items"], font_pt=unified_body_pt)
                    b["diag"]["chosen_pt"] = unified_body_pt
                    b["diag"]["font_size_mode"] = "explicit_deck_unified"
                    b["diag"]["body_size_unified_from_pt"] = b["effective_pt"]
                    adjusted.append(b["slide"])
            if adjusted:
                all_warnings.append(
                    f"body size unified to {unified_body_pt}pt across content slides "
                    f"(adjusted slides: {', '.join(str(s) for s in adjusted)})"
                )
        elif spread > 6.0:
            all_warnings.append(
                f"body size spread is {spread}pt across content slides; left per-slide to respect "
                f"density differences (set columns or split the dense slide instead)"
            )

    substantive_titles = [t for t in title_fits if t["role"] != "title"]
    if len(substantive_titles) > 1:
        unified_title_pt = min(t["effective_pt"] for t in substantive_titles)
        changed: List[int] = []
        for t in substantive_titles:
            if abs(t["effective_pt"] - unified_title_pt) > 0.05:
                write_text_paragraphs(
                    t["shape"], [(t["text"], 0, False)],
                    font_pt=unified_title_pt, line_spacing=1.15, space_after_pt=0,
                )
                t["diag"]["chosen_pt"] = unified_title_pt
                t["diag"]["font_size_mode"] = "explicit_deck_unified"
                t["diag"]["title_size_unified_from_pt"] = t["effective_pt"]
                changed.append(t["slide"])
        if changed:
            all_warnings.append(
                f"title size unified to {unified_title_pt}pt across substantive slides "
                f"(adjusted slides: {', '.join(str(s) for s in changed)})"
            )

    # Save outputs
    args.output_dir.mkdir(parents=True, exist_ok=True)
    out_pptx = args.output_dir / args.pptx_name
    prs.save(str(out_pptx))

    write_json(args.output_dir / "evidence_map.json", {
        "case_id": plan.get("case_id"),
        "slide_count": len(evidence_entries),
        "slides": evidence_entries,
    })
    (args.output_dir / "speaker_notes.md").write_text("\n".join(notes_md_lines), encoding="utf-8")

    adapt_report = {
        "status": "ok_with_warnings" if all_warnings else "ok",
        "case_id": plan.get("case_id"),
        "template_pptx": str(args.template),
        "template_sha256": tokens["package_sha256"],
        "starting_deck_pptx": str(args.starting_deck) if args.starting_deck else None,
        "output_pptx": str(out_pptx),
        "output_pptx_sha256": sha256_file(out_pptx),
        "slide_count": len(slide_reports),
        "warnings": sorted(set(all_warnings)),
        "slides": slide_reports,
    }
    write_json(args.output_dir / "adaptation_report.json", adapt_report)

    # Append to versions/change_log.jsonl
    changelog_path = args.output_dir / "versions" / "change_log.jsonl"
    changelog_path.parent.mkdir(parents=True, exist_ok=True)
    version_num = 1
    if changelog_path.is_file():
        existing_lines = [ln for ln in changelog_path.read_text(encoding="utf-8").splitlines() if ln.strip()]
        version_num = len(existing_lines) + 1
    log_entry = {
        "version": f"v{version_num}",
        "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "change": args.change_reason or "Applied real PPTX template via adapt_deck.py",
        "reason": args.change_reason or "Template adaptation build",
        "files": [args.pptx_name, "evidence_map.json", "speaker_notes.md", "adaptation_report.json"],
        "affected_slides": list(range(1, len(slide_reports) + 1)),
        "status": adapt_report["status"],
        "output_pptx_sha256": adapt_report["output_pptx_sha256"],
    }
    with changelog_path.open("a", encoding="utf-8") as fh:
        fh.write(json.dumps(log_entry, ensure_ascii=False, sort_keys=True) + "\n")

    return adapt_report


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", type=Path, required=True, help="Path to deck_plan.json")
    parser.add_argument("--template", type=Path, required=True, help="Path to real template.pptx")
    parser.add_argument("--starting-deck", type=Path, default=None, help="Optional starting_deck.pptx to migrate")
    parser.add_argument("--output-dir", type=Path, required=True, help="Output directory (e.g. /app/output)")
    parser.add_argument("--pptx-name", default="presentation.pptx", help="Output PPTX filename")
    parser.add_argument("--min-title-pt", type=float, default=None)
    parser.add_argument("--min-body-pt", type=float, default=None)
    parser.add_argument("--min-table-pt", type=float, default=None)
    parser.add_argument("--min-caption-pt", type=float, default=None)
    parser.add_argument("--change-reason", default=None, help="Change log description for versions/change_log.jsonl")
    args = parser.parse_args(argv)

    try:
        report = adapt(args)
        print(
            f"ADAPTED: {report['slide_count']} slide(s) -> {report['output_pptx']} "
            f"(warnings={len(report['warnings'])})"
        )
        for w in report["warnings"]:
            print(f"  WARN: {w}", file=sys.stderr)
        return 0
    except AdaptError as exc:
        print(f"ADAPT ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
