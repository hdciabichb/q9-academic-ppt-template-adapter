#!/usr/bin/env python3
"""Deep OOXML PPTX template fingerprinter, deck inspector, environment probe, and contract initializer.

Pure Python standard library (zero external dependencies).

Subcommands:
  init-result   Initialize or merge /app/output/result.json from /input/case.json output_contract.
  template      Extract full design_tokens.json (with resolved master/layout/theme inheritance)
                and optionally environment_report.json (tools + font availability).
  deck          Inspect any PPTX (template, starting deck, or final deck) into structured JSON
                covering relationships, resolved geometry, typography, images, tables, charts,
                notes, footers, and structural integrity checks.
  inventory     Inventory all input files with inferred roles, SHA-256, and parse hints.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib
import json
import math
import os
import platform
import posixpath
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path, PurePosixPath
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"

NS = {
    "p": P_NS,
    "a": A_NS,
    "r": R_NS,
    "rel": REL_NS,
    "c": C_NS,
    "dgm": DGM_NS,
}

COLOUR_SLOTS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)

TITLE_PH_TYPES = {"title", "ctrTitle"}
SUBTITLE_PH_TYPES = {"subTitle"}
BODY_PH_TYPES = {"body", "obj"}
FOOTER_PH_TYPES = {"ftr", "dt", "sldNum"}


class InspectError(Exception):
    """Unreadable package, invalid JSON, or malformed CLI input."""


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def emu_to_in(emu: Optional[int]) -> Optional[float]:
    return round(emu / EMU_PER_INCH, 4) if emu is not None else None


def emu_to_pt(emu: Optional[int]) -> Optional[float]:
    return round(emu / EMU_PER_PT, 2) if emu is not None else None


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def canonical_xml_sha256(root: ET.Element) -> str:
    """Stable SHA-256 over canonicalized XML (immune to harmless whitespace/attr-order diffs)."""
    raw = ET.tostring(root, encoding="unicode")
    try:
        canon = ET.canonicalize(raw, strip_text=True)
    except Exception:
        canon = raw
    return sha256_bytes(canon.encode("utf-8"))


def read_json(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise InspectError(f"Cannot read JSON {path}: {exc}") from exc


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )


def read_xml(zf: zipfile.ZipFile, part: str) -> Optional[ET.Element]:
    try:
        with zf.open(part) as fh:
            return ET.fromstring(fh.read())
    except (KeyError, ET.ParseError):
        return None


def resolve_part(source_part: str, target: str) -> str:
    if target.startswith("/"):
        norm = posixpath.normpath(target.lstrip("/"))
    else:
        base_dir = posixpath.dirname(source_part)
        norm = posixpath.normpath(posixpath.join(base_dir, target))
    return norm.lstrip("/")


def read_relationships(zf: zipfile.ZipFile, part: str) -> Dict[str, Dict[str, str]]:
    """Return {rId: {target, type, mode}} for internal and external relationships."""
    directory, filename = posixpath.split(part)
    rels_part = posixpath.join(directory, "_rels", filename + ".rels")
    root = read_xml(zf, rels_part)
    out: Dict[str, Dict[str, str]] = {}
    if root is None:
        return out
    for rel in root:
        if local_name(rel.tag) != "Relationship":
            continue
        rid = rel.get("Id")
        target = rel.get("Target")
        if not rid or not target:
            continue
        mode = rel.get("TargetMode", "Internal")
        resolved = target if mode == "External" else resolve_part(part, target)
        out[rid] = {
            "target": resolved,
            "raw_target": target,
            "type": rel.get("Type", ""),
            "mode": mode,
        }
    return out


# ---------------------------------------------------------------------------
# Color & WCAG contrast helpers
# ---------------------------------------------------------------------------

def hex_to_rgb(hex_color: str) -> Optional[Tuple[int, int, int]]:
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        return None
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return None


def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(round(c)))) for c in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def apply_color_transforms(hex_color: str, elem: ET.Element) -> str:
    """Apply OOXML lumMod / lumOff / tint / shade transforms approximately in RGB/HSL."""
    rgb = hex_to_rgb(hex_color)
    if rgb is None:
        return hex_color
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    for child in elem:
        tag = local_name(child.tag)
        val_str = child.get("val")
        if not val_str:
            continue
        try:
            factor = int(val_str) / 100000.0
        except ValueError:
            continue
        if tag == "tint":
            r = r + (1.0 - r) * (1.0 - factor)
            g = g + (1.0 - g) * (1.0 - factor)
            b = b + (1.0 - b) * (1.0 - factor)
        elif tag == "shade":
            r *= factor
            g *= factor
            b *= factor
        elif tag == "lumMod":
            r = min(1.0, r * factor)
            g = min(1.0, g * factor)
            b = min(1.0, b * factor)
        elif tag == "lumOff":
            r = min(1.0, max(0.0, r + factor))
            g = min(1.0, max(0.0, g + factor))
            b = min(1.0, max(0.0, b + factor))
    return rgb_to_hex((int(round(r * 255)), int(round(g * 255)), int(round(b * 255))))


def relative_luminance(hex_color: str) -> Optional[float]:
    rgb = hex_to_rgb(hex_color)
    if rgb is None:
        return None
    channels = []
    for c in rgb:
        s = c / 255.0
        channels.append(s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4)
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def contrast_ratio(fg_hex: Optional[str], bg_hex: Optional[str]) -> Optional[float]:
    if not fg_hex or not bg_hex:
        return None
    l1 = relative_luminance(fg_hex)
    l2 = relative_luminance(bg_hex)
    if l1 is None or l2 is None:
        return None
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def resolve_ooxml_color(
    container: Optional[ET.Element],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> Optional[str]:
    if container is None:
        return None
    for child in container:
        tag = local_name(child.tag)
        if tag == "srgbClr":
            val = child.get("val")
            if val:
                return apply_color_transforms("#" + val.upper(), child)
        elif tag == "sysClr":
            val = child.get("lastClr")
            if val:
                return apply_color_transforms("#" + val.upper(), child)
        elif tag == "schemeClr":
            slot = child.get("val", "")
            mapped = clr_map.get(slot, slot)
            base = theme_colours.get(mapped) or theme_colours.get(slot)
            if base:
                return apply_color_transforms(base, child)
    return None


# ---------------------------------------------------------------------------
# Pure-stdlib image dimension reader (PNG / JPEG / GIF / BMP)
# ---------------------------------------------------------------------------

def image_dimensions_from_bytes(data: bytes) -> Optional[Tuple[int, int]]:
    if len(data) < 24:
        return None
    # PNG
    if data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        w, h = struct.unpack(">II", data[16:24])
        return (w, h) if w > 0 and h > 0 else None
    # GIF
    if data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        return (w, h) if w > 0 and h > 0 else None
    # BMP
    if data[:2] == b"BM" and len(data) >= 26:
        w, h = struct.unpack("<ii", data[18:26])
        return (abs(w), abs(h)) if w != 0 and h != 0 else None
    # JPEG
    if data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 9 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            while i < n and data[i] == 0xFF:
                i += 1
            if i >= n:
                break
            marker = data[i]
            i += 1
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", data[i:i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 7 <= n:
                    h, w = struct.unpack(">HH", data[i + 3:i + 7])
                    return (w, h) if w > 0 and h > 0 else None
            if seg_len < 2:
                break
            i += seg_len
    return None


# ---------------------------------------------------------------------------
# Theme, Master, Layout, Placeholder & Style Resolution
# ---------------------------------------------------------------------------

def parse_theme(zf: zipfile.ZipFile, theme_part: str) -> Dict[str, Any]:
    raw_bytes = None
    try:
        raw_bytes = zf.read(theme_part)
        root = ET.fromstring(raw_bytes)
    except (KeyError, ET.ParseError):
        return {"part": theme_part, "error": "unreadable theme part"}

    out: Dict[str, Any] = {
        "part": theme_part,
        "sha256": sha256_bytes(raw_bytes),
        "name": root.get("name"),
        "colours": {},
        "fonts": {},
    }
    clr_scheme = root.find("a:themeElements/a:clrScheme", NS)
    if clr_scheme is not None:
        out["colour_scheme_name"] = clr_scheme.get("name")
        for slot in COLOUR_SLOTS:
            node = clr_scheme.find(f"a:{slot}", NS)
            out["colours"][slot] = resolve_ooxml_color(node, {}, {})

    font_scheme = root.find("a:themeElements/a:fontScheme", NS)
    if font_scheme is not None:
        out["font_scheme_name"] = font_scheme.get("name")
        for role in ("majorFont", "minorFont"):
            node = font_scheme.find(f"a:{role}", NS)
            if node is None:
                continue
            role_entry: Dict[str, Optional[str]] = {}
            for script in ("latin", "ea", "cs"):
                child = node.find(f"a:{script}", NS)
                tf = child.get("typeface") if child is not None else None
                role_entry[script] = tf if tf else None
            # Also check <a:font script="Hans" typeface="..."/> for CJK EA fallback
            for font_node in node.findall("a:font", NS):
                script_code = font_node.get("script")
                if script_code in ("Hans", "Hant", "Jpan") and not role_entry.get("ea"):
                    role_entry["ea"] = font_node.get("typeface")
            out["fonts"][role] = role_entry
    return out


def resolve_theme_font_token(
    typeface: Optional[str],
    theme_fonts: Dict[str, Dict[str, Optional[str]]],
) -> Optional[str]:
    if not typeface:
        return None
    mapping = {
        "+mj-lt": ("majorFont", "latin"),
        "+mj-ea": ("majorFont", "ea"),
        "+mj-cs": ("majorFont", "cs"),
        "+mn-lt": ("minorFont", "latin"),
        "+mn-ea": ("minorFont", "ea"),
        "+mn-cs": ("minorFont", "cs"),
    }
    if typeface in mapping:
        role, script = mapping[typeface]
        return (theme_fonts.get(role) or {}).get(script) or typeface
    return typeface


def parse_xfrm(xfrm: Optional[ET.Element]) -> Optional[Dict[str, Any]]:
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        x = int(off.get("x", "0"))
        y = int(off.get("y", "0"))
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
    except ValueError:
        return None
    return {
        "x_emu": x,
        "y_emu": y,
        "w_emu": cx,
        "h_emu": cy,
        "x_in": emu_to_in(x),
        "y_in": emu_to_in(y),
        "w_in": emu_to_in(cx),
        "h_in": emu_to_in(cy),
    }


def extract_lst_style_level(
    lst_style: Optional[ET.Element],
    level: int,
    theme_fonts: Dict[str, Dict[str, Optional[str]]],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> Dict[str, Any]:
    """Extract font_pt, latin_font, ea_font, color_hex from lvl(N+1)pPr/defRPr."""
    if lst_style is None:
        return {}
    lvl_tag = f"a:lvl{min(max(level, 0), 8) + 1}pPr"
    ppr = lst_style.find(lvl_tag, NS)
    if ppr is None:
        ppr = lst_style.find("a:defPPr", NS)
    if ppr is None:
        return {}
    rpr = ppr.find("a:defRPr", NS)
    if rpr is None:
        return {}
    info: Dict[str, Any] = {}
    sz = rpr.get("sz")
    if sz:
        try:
            info["font_pt"] = round(int(sz) / 100.0, 2)
        except ValueError:
            pass
    latin = rpr.find("a:latin", NS)
    if latin is not None and latin.get("typeface"):
        info["latin_font"] = resolve_theme_font_token(latin.get("typeface"), theme_fonts)
        info["latin_token"] = latin.get("typeface")
    ea = rpr.find("a:ea", NS)
    if ea is not None and ea.get("typeface"):
        info["ea_font"] = resolve_theme_font_token(ea.get("typeface"), theme_fonts)
        info["ea_token"] = ea.get("typeface")
    solid = rpr.find("a:solidFill", NS)
    color = resolve_ooxml_color(solid, theme_colours, clr_map)
    if color:
        info["color_hex"] = color
    if rpr.get("b") is not None:
        info["bold"] = rpr.get("b") == "1"
    return info


def parse_master_tx_styles(
    master_root: ET.Element,
    theme_fonts: Dict[str, Dict[str, Optional[str]]],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> Dict[str, Dict[str, Any]]:
    tx_styles = master_root.find("p:txStyles", NS)
    result: Dict[str, Dict[str, Any]] = {}
    if tx_styles is None:
        return result
    for style_name in ("titleStyle", "bodyStyle", "otherStyle"):
        node = tx_styles.find(f"p:{style_name}", NS)
        if node is not None:
            levels: Dict[str, Dict[str, Any]] = {}
            for lvl in range(5):
                lvl_info = extract_lst_style_level(node, lvl, theme_fonts, theme_colours, clr_map)
                if lvl_info:
                    levels[str(lvl)] = lvl_info
            result[style_name] = levels
    return result


def parse_background_color(
    root: Optional[ET.Element],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> Optional[str]:
    if root is None:
        return None
    bg = root.find("p:cSld/p:bg", NS)
    if bg is None:
        return None
    bg_pr = bg.find("p:bgPr", NS)
    if bg_pr is not None:
        solid = bg_pr.find("a:solidFill", NS)
        c = resolve_ooxml_color(solid, theme_colours, clr_map)
        if c:
            return c
    bg_ref = bg.find("p:bgRef", NS)
    if bg_ref is not None:
        c = resolve_ooxml_color(bg_ref, theme_colours, clr_map)
        if c:
            return c
    return None


def parse_placeholders_from_root(
    root: ET.Element,
    theme_fonts: Dict[str, Dict[str, Optional[str]]],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> List[Dict[str, Any]]:
    placeholders: List[Dict[str, Any]] = []
    sp_tree = root.find("p:cSld/p:spTree", NS)
    if sp_tree is None:
        return placeholders
    for sp in sp_tree.findall("p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
        xfrm = sp.find("p:spPr/a:xfrm", NS)
        geom = parse_xfrm(xfrm)
        lst_style = sp.find("p:txBody/a:lstStyle", NS)
        lvl0 = extract_lst_style_level(lst_style, 0, theme_fonts, theme_colours, clr_map)
        placeholders.append({
            "name": cnv.get("name") if cnv is not None else None,
            "id": cnv.get("id") if cnv is not None else None,
            "type": ph.get("type") or "obj",
            "raw_type": ph.get("type"),
            "idx": ph.get("idx"),
            "geometry": geom,
            "geometry_source": "explicit" if geom is not None else "inherited",
            "style_lvl0": lvl0,
        })
    return placeholders


def match_placeholder(
    ph_type: Optional[str],
    ph_idx: Optional[str],
    candidates: List[Dict[str, Any]],
) -> Optional[Dict[str, Any]]:
    # 1. Exact idx match
    if ph_idx is not None:
        for cand in candidates:
            if cand.get("idx") == ph_idx:
                return cand
    # 2. Semantic type match
    norm_type = ph_type or "obj"
    for cand in candidates:
        if (cand.get("type") or "obj") == norm_type:
            return cand
    # 3. Title/body family fallback
    if norm_type in TITLE_PH_TYPES:
        for cand in candidates:
            if cand.get("type") in TITLE_PH_TYPES:
                return cand
    if norm_type in BODY_PH_TYPES:
        for cand in candidates:
            if cand.get("type") in BODY_PH_TYPES:
                return cand
    return None


def resolve_placeholder_chain(
    layout_phs: List[Dict[str, Any]],
    master_phs: List[Dict[str, Any]],
    tx_styles: Dict[str, Dict[str, Any]],
    theme_fonts: Dict[str, Dict[str, Optional[str]]],
    theme_colours: Dict[str, Optional[str]],
    clr_map: Dict[str, str],
) -> List[Dict[str, Any]]:
    """Resolve layout placeholders' effective geometry and level-0 typography via master inheritance."""
    resolved_list: List[Dict[str, Any]] = []
    for ph in layout_phs:
        entry = dict(ph)
        master_match = match_placeholder(ph.get("raw_type"), ph.get("idx"), master_phs)
        if entry["geometry"] is None and master_match and master_match.get("geometry"):
            entry["geometry"] = dict(master_match["geometry"])
            entry["geometry_source"] = "inherited_master"
        # Resolve effective level-0 style: layout lstStyle -> master ph lstStyle -> master txStyles -> theme
        ph_type = entry.get("type") or "obj"
        if ph_type in TITLE_PH_TYPES:
            style_bucket = "titleStyle"
            default_font_role = "majorFont"
        elif ph_type in BODY_PH_TYPES or ph_type in SUBTITLE_PH_TYPES:
            style_bucket = "bodyStyle"
            default_font_role = "minorFont"
        else:
            style_bucket = "otherStyle"
            default_font_role = "minorFont"

        merged_style: Dict[str, Any] = {}
        # Lowest priority: theme defaults
        merged_style["latin_font"] = (theme_fonts.get(default_font_role) or {}).get("latin")
        merged_style["ea_font"] = (theme_fonts.get(default_font_role) or {}).get("ea")
        merged_style["color_hex"] = theme_colours.get(clr_map.get("tx1", "dk1"))
        # Next: master txStyles
        tx_lvl0 = (tx_styles.get(style_bucket) or {}).get("0") or {}
        merged_style.update({k: v for k, v in tx_lvl0.items() if v is not None})
        # Next: master placeholder lstStyle
        if master_match and master_match.get("style_lvl0"):
            merged_style.update({k: v for k, v in master_match["style_lvl0"].items() if v is not None})
        # Highest: layout placeholder lstStyle
        if entry.get("style_lvl0"):
            merged_style.update({k: v for k, v in entry["style_lvl0"].items() if v is not None})

        entry["resolved_style"] = merged_style
        resolved_list.append(entry)
    return resolved_list


def compute_safe_content_bounds(
    slide_cx: int,
    slide_cy: int,
    placeholders: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Compute safe content area (EMU & inches) derived from actual layout placeholders."""
    margin_x = int(0.35 * EMU_PER_INCH)
    margin_top = int(0.35 * EMU_PER_INCH)
    margin_bottom = int(0.45 * EMU_PER_INCH)

    title_bottom = margin_top
    footer_top = slide_cy - margin_bottom
    body_boxes: List[Dict[str, Any]] = []

    for ph in placeholders:
        geom = ph.get("geometry")
        if not geom:
            continue
        ptype = ph.get("type")
        if ptype in TITLE_PH_TYPES:
            title_bottom = max(title_bottom, geom["y_emu"] + geom["h_emu"] + int(0.12 * EMU_PER_INCH))
        elif ptype in FOOTER_PH_TYPES:
            if geom["y_emu"] > slide_cy * 0.6:
                footer_top = min(footer_top, geom["y_emu"] - int(0.08 * EMU_PER_INCH))
        elif ptype in BODY_PH_TYPES or ptype in ("pic", "tbl", "chart"):
            body_boxes.append(geom)

    if body_boxes:
        x0 = min(b["x_emu"] for b in body_boxes)
        y0 = min(b["y_emu"] for b in body_boxes)
        x1 = max(b["x_emu"] + b["w_emu"] for b in body_boxes)
        y1 = max(b["y_emu"] + b["h_emu"] for b in body_boxes)
    else:
        x0 = margin_x
        y0 = min(title_bottom, int(slide_cy * 0.25))
        x1 = slide_cx - margin_x
        y1 = max(y0 + int(1.0 * EMU_PER_INCH), footer_top)

    # Clamp inside slide with at least 0.2 in outer safety
    pad = int(0.2 * EMU_PER_INCH)
    x0 = max(pad, min(x0, slide_cx - pad))
    y0 = max(pad, min(y0, slide_cy - pad))
    x1 = max(x0 + int(1.0 * EMU_PER_INCH), min(x1, slide_cx - pad))
    y1 = max(y0 + int(0.8 * EMU_PER_INCH), min(y1, slide_cy - pad))

    return {
        "x_emu": x0,
        "y_emu": y0,
        "w_emu": x1 - x0,
        "h_emu": y1 - y0,
        "x_in": emu_to_in(x0),
        "y_in": emu_to_in(y0),
        "w_in": emu_to_in(x1 - x0),
        "h_in": emu_to_in(y1 - y0),
    }


def extract_template_tokens(pptx_path: Path) -> Dict[str, Any]:
    if not pptx_path.is_file():
        raise InspectError(f"PPTX file does not exist: {pptx_path}")
    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except zipfile.BadZipFile as exc:
        raise InspectError(f"Invalid PPTX ZIP package {pptx_path}: {exc}") from exc

    with zf:
        names = set(zf.namelist())
        pres_part = "ppt/presentation.xml"
        pres_root = read_xml(zf, pres_part)
        if pres_root is None:
            raise InspectError(f"Missing or unreadable {pres_part} in {pptx_path}")

        sld_sz = pres_root.find("p:sldSz", NS)
        if sld_sz is None:
            raise InspectError(f"Missing p:sldSz in {pres_part}")
        cx = int(sld_sz.get("cx", "0"))
        cy = int(sld_sz.get("cy", "0"))
        if cx <= 0 or cy <= 0:
            raise InspectError(f"Invalid slide dimensions cx={cx}, cy={cy}")

        report: Dict[str, Any] = {
            "pptx": str(pptx_path),
            "package_sha256": sha256_file(pptx_path),
            "part_count": len(names),
            "slide_size": {
                "cx_emu": cx,
                "cy_emu": cy,
                "width_in": emu_to_in(cx),
                "height_in": emu_to_in(cy),
                "aspect": round(cx / cy, 4),
                "preset": sld_sz.get("type"),
            },
            "slide_masters": [],
            "layout_index": {},
        }

        pres_rels = read_relationships(zf, pres_part)
        master_parts = sorted({
            rel["target"]
            for rel in pres_rels.values()
            if rel["mode"] == "Internal" and "slideMaster" in rel["type"]
        })
        if not master_parts:
            # Fallback by path prefix if relationship type string varies
            master_parts = sorted({
                rel["target"]
                for rel in pres_rels.values()
                if rel["mode"] == "Internal" and "slideMasters/" in rel["target"]
            })
        if not master_parts:
            raise InspectError("No slideMaster relationship found in presentation.xml")

        for master_part in master_parts:
            master_root = read_xml(zf, master_part)
            master_entry: Dict[str, Any] = {"part": master_part, "layouts": []}
            if master_root is None:
                master_entry["error"] = "unreadable slideMaster part"
                report["slide_masters"].append(master_entry)
                continue
            master_entry["sha256"] = canonical_xml_sha256(master_root)

            master_rels = read_relationships(zf, master_part)
            theme_parts = [
                rel["target"]
                for rel in master_rels.values()
                if rel["mode"] == "Internal" and "theme" in rel["target"]
            ]
            theme_info = parse_theme(zf, theme_parts[0]) if theme_parts else {"colours": {}, "fonts": {}}
            master_entry["theme"] = theme_info

            clr_map_node = master_root.find("p:clrMap", NS)
            clr_map = dict(clr_map_node.attrib) if clr_map_node is not None else {
                "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
                "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
                "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
                "hlink": "hlink", "folHlink": "folHlink",
            }
            master_entry["clr_map"] = clr_map

            theme_colours = theme_info.get("colours") or {}
            theme_fonts = theme_info.get("fonts") or {}
            master_bg = parse_background_color(master_root, theme_colours, clr_map) or theme_colours.get(clr_map.get("bg1", "lt1")) or "#FFFFFF"
            master_entry["background_hex"] = master_bg

            tx_styles = parse_master_tx_styles(master_root, theme_fonts, theme_colours, clr_map)
            master_entry["tx_styles"] = tx_styles

            hf = master_root.find("p:hf", NS)
            if hf is not None:
                master_entry["header_footer"] = {k: hf.get(k) for k in ("sldNum", "hdr", "ftr", "dt")}

            master_phs = parse_placeholders_from_root(master_root, theme_fonts, theme_colours, clr_map)
            master_entry["placeholders"] = master_phs

            layout_parts = sorted({
                rel["target"]
                for rel in master_rels.values()
                if rel["mode"] == "Internal" and "slideLayout" in rel["target"]
            })
            for layout_part in layout_parts:
                layout_root = read_xml(zf, layout_part)
                if layout_root is None:
                    master_entry["layouts"].append({"part": layout_part, "error": "unreadable layout"})
                    continue
                csld = layout_root.find("p:cSld", NS)
                layout_name = csld.get("name") if csld is not None else None
                layout_bg = parse_background_color(layout_root, theme_colours, clr_map) or master_bg
                raw_phs = parse_placeholders_from_root(layout_root, theme_fonts, theme_colours, clr_map)
                resolved_phs = resolve_placeholder_chain(
                    raw_phs, master_phs, tx_styles, theme_fonts, theme_colours, clr_map
                )
                safe_bounds = compute_safe_content_bounds(cx, cy, resolved_phs)
                layout_info = {
                    "part": layout_part,
                    "sha256": canonical_xml_sha256(layout_root),
                    "name": layout_name,
                    "type": layout_root.get("type"),
                    "master_part": master_part,
                    "master_sha256": master_entry["sha256"],
                    "background_hex": layout_bg,
                    "placeholders": resolved_phs,
                    "safe_content_bounds": safe_bounds,
                    "semantic_roles": sorted({p["type"] for p in resolved_phs if p.get("type")}),
                }
                master_entry["layouts"].append(layout_info)
                report["layout_index"][layout_part] = {
                    "name": layout_name,
                    "sha256": layout_info["sha256"],
                    "master_part": master_part,
                    "master_sha256": master_entry["sha256"],
                    "semantic_roles": layout_info["semantic_roles"],
                    "safe_content_bounds": safe_bounds,
                }

            report["slide_masters"].append(master_entry)

        # Count ordered slides
        sld_id_lst = pres_root.find("p:sldIdLst", NS)
        ordered_slides: List[str] = []
        if sld_id_lst is not None:
            for sld_id in sld_id_lst.findall("p:sldId", NS):
                rid = sld_id.get(f"{{{R_NS}}}id")
                if rid and rid in pres_rels:
                    ordered_slides.append(pres_rels[rid]["target"])
        report["slide_count"] = len(ordered_slides)
        report["limitations"] = [
            "OOXML inheritance resolution covers slide -> layout -> master -> txStyles -> theme; "
            "PowerPoint/LibreOffice exact line wrapping and kerning still require rendered PDF/PNG inspection.",
            "Font names in theme XML are requests; check environment_report.json for actual system font availability.",
            "SmartArt, OLE embeddings, animations, and complex chart styling are inventoried rather than visually certified.",
        ]
    return report


# ---------------------------------------------------------------------------
# Full Deck Inspection (for starting_deck.pptx or final presentation.pptx)
# ---------------------------------------------------------------------------

def inspect_deck(pptx_path: Path) -> Dict[str, Any]:
    tokens = extract_template_tokens(pptx_path)
    layout_lookup: Dict[str, Dict[str, Any]] = {}
    master_lookup: Dict[str, Dict[str, Any]] = {}
    for m in tokens["slide_masters"]:
        master_lookup[m["part"]] = m
        for lyt in m.get("layouts", []):
            layout_lookup[lyt["part"]] = lyt

    cx = tokens["slide_size"]["cx_emu"]
    cy = tokens["slide_size"]["cy_emu"]

    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        pres_root = read_xml(zf, "ppt/presentation.xml")
        pres_rels = read_relationships(zf, "ppt/presentation.xml")
        sld_id_lst = pres_root.find("p:sldIdLst", NS) if pres_root is not None else None
        ordered_slide_parts: List[str] = []
        if sld_id_lst is not None:
            for sld_id in sld_id_lst.findall("p:sldId", NS):
                rid = sld_id.get(f"{{{R_NS}}}id")
                if rid and rid in pres_rels:
                    ordered_slide_parts.append(pres_rels[rid]["target"])

        slides_out: List[Dict[str, Any]] = []
        structural_errors: List[str] = []

        for idx, slide_part in enumerate(ordered_slide_parts, 1):
            slide_root = read_xml(zf, slide_part)
            if slide_root is None:
                structural_errors.append(f"slide {idx}: unreadable XML part {slide_part}")
                continue
            srels = read_relationships(zf, slide_part)

            # Verify all internal relationship targets exist
            broken_rels: List[str] = []
            for rid, rel in srels.items():
                if rel["mode"] == "Internal" and rel["target"] not in names:
                    broken_rels.append(f"{rid} -> {rel['target']}")
                    structural_errors.append(f"slide {idx}: broken relationship {rid} -> {rel['target']}")

            layout_targets = [
                rel["target"]
                for rel in srels.values()
                if rel["mode"] == "Internal" and "slideLayout" in rel["target"]
            ]
            if len(layout_targets) != 1:
                structural_errors.append(f"slide {idx}: expected 1 slideLayout relationship, found {len(layout_targets)}")
            layout_part = layout_targets[0] if layout_targets else None
            layout_info = layout_lookup.get(layout_part or "", {})
            master_part = layout_info.get("master_part")
            master_info = master_lookup.get(master_part or "", {})
            theme_info = master_info.get("theme") or {}
            theme_colours = theme_info.get("colours") or {}
            theme_fonts = theme_info.get("fonts") or {}
            clr_map = master_info.get("clr_map") or {}
            slide_bg = (
                parse_background_color(slide_root, theme_colours, clr_map)
                or layout_info.get("background_hex")
                or master_info.get("background_hex")
                or "#FFFFFF"
            )

            # Notes part + reverse relationship check
            notes_targets = [
                rel["target"]
                for rel in srels.values()
                if rel["mode"] == "Internal" and "notesSlides/" in rel["target"]
            ]
            notes_text = ""
            notes_part = notes_targets[0] if notes_targets else None
            if notes_part:
                notes_root = read_xml(zf, notes_part)
                if notes_root is not None:
                    # Reverse relationship check
                    nrels = read_relationships(zf, notes_part)
                    rev_slides = [
                        rel["target"]
                        for rel in nrels.values()
                        if rel["mode"] == "Internal" and "slides/slide" in rel["target"]
                    ]
                    if rev_slides and slide_part not in rev_slides:
                        structural_errors.append(
                            f"slide {idx}: notes part {notes_part} reverse-links to {rev_slides}, not {slide_part}"
                        )
                    # Extract body text from notes (skip slide number placeholder)
                    notes_chunks: List[str] = []
                    for sp in notes_root.findall(".//p:sp", NS):
                        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        if ph is not None and ph.get("type") in ("sldImg", "sldNum", "hdr", "ftr", "dt"):
                            continue
                        paras = []
                        for p_el in sp.findall(".//a:p", NS):
                            t_str = "".join(t.text or "" for t in p_el.findall(".//a:t", NS))
                            if t_str.strip():
                                paras.append(t_str.strip())
                        if paras:
                            notes_chunks.append("\n".join(paras))
                    notes_text = "\n".join(notes_chunks).strip()

            # Inspect shapes inside spTree
            sp_tree = slide_root.find("p:cSld/p:spTree", NS)
            shapes_out: List[Dict[str, Any]] = []
            seen_ids: set[str] = set()
            has_slidenum_field = False
            pictures_out: List[Dict[str, Any]] = []
            tables_count = 0
            charts_count = 0
            unsupported_features: List[str] = []

            if sp_tree is not None:
                # Check all cNvPr ids recursively for duplicates
                for cnv in sp_tree.iter(f"{{{P_NS}}}cNvPr"):
                    sid = cnv.get("id")
                    if sid is None or not sid.isdigit():
                        structural_errors.append(f"slide {idx}: invalid shape id {sid!r}")
                    elif sid in seen_ids:
                        structural_errors.append(f"slide {idx}: duplicate shape id {sid}")
                    else:
                        seen_ids.add(sid)

                layout_phs = layout_info.get("placeholders") or []

                for child in sp_tree:
                    tag = local_name(child.tag)
                    if tag in ("nvGrpSpPr", "grpSpPr"):
                        continue
                    if tag == "sp":
                        cnv = child.find("p:nvSpPr/p:cNvPr", NS)
                        ph = child.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        geom = parse_xfrm(child.find("p:spPr/a:xfrm", NS))
                        geom_source = "explicit" if geom is not None else "unknown"
                        matched_lph = None
                        ph_type = None
                        ph_idx = None
                        if ph is not None:
                            ph_type = ph.get("type") or "obj"
                            ph_idx = ph.get("idx")
                            matched_lph = match_placeholder(ph.get("type"), ph_idx, layout_phs)
                            if geom is None and matched_lph and matched_lph.get("geometry"):
                                geom = dict(matched_lph["geometry"])
                                geom_source = "inherited_layout"

                        # Shape fill background for contrast check
                        shape_bg = resolve_ooxml_color(
                            child.find("p:spPr/a:solidFill", NS), theme_colours, clr_map
                        ) or slide_bg

                        # Extract paragraphs, runs, explicit & resolved font sizes/colors
                        paragraphs: List[str] = []
                        explicit_sizes: List[float] = []
                        resolved_sizes: List[float] = []
                        fonts_used: set[str] = set()
                        contrast_samples: List[Dict[str, Any]] = []

                        inherited_style = (matched_lph or {}).get("resolved_style") or {}
                        tx_body = child.find("p:txBody", NS)
                        if tx_body is not None:
                            for p_el in tx_body.findall("a:p", NS):
                                p_text_parts: List[str] = []
                                p_def_rpr = p_el.find("a:pPr/a:defRPr", NS)
                                for elem in p_el:
                                    etag = local_name(elem.tag)
                                    if etag == "fld" and elem.get("type") == "slidenum":
                                        has_slidenum_field = True
                                    if etag in ("r", "fld"):
                                        t_el = elem.find("a:t", NS)
                                        txt = t_el.text if (t_el is not None and t_el.text) else ""
                                        if txt:
                                            p_text_parts.append(txt)
                                        rpr = elem.find("a:rPr", NS)
                                        sz_val = None
                                        if rpr is not None and rpr.get("sz"):
                                            try:
                                                sz_val = round(int(rpr.get("sz")) / 100.0, 2)
                                                explicit_sizes.append(sz_val)
                                            except ValueError:
                                                pass
                                        elif p_def_rpr is not None and p_def_rpr.get("sz"):
                                            try:
                                                sz_val = round(int(p_def_rpr.get("sz")) / 100.0, 2)
                                            except ValueError:
                                                pass
                                        elif inherited_style.get("font_pt"):
                                            sz_val = inherited_style["font_pt"]
                                        if sz_val is not None and txt.strip():
                                            resolved_sizes.append(sz_val)

                                        # Font family
                                        for ftag in ("latin", "ea", "cs"):
                                            f_el = rpr.find(f"a:{ftag}", NS) if rpr is not None else None
                                            if f_el is not None and f_el.get("typeface"):
                                                resolved_f = resolve_theme_font_token(f_el.get("typeface"), theme_fonts)
                                                if resolved_f:
                                                    fonts_used.add(resolved_f)
                                        if not fonts_used and inherited_style.get("latin_font"):
                                            fonts_used.add(inherited_style["latin_font"])

                                        # Color & contrast
                                        fg = None
                                        if rpr is not None:
                                            fg = resolve_ooxml_color(rpr.find("a:solidFill", NS), theme_colours, clr_map)
                                        if fg is None:
                                            fg = inherited_style.get("color_hex")
                                        if fg and shape_bg and txt.strip():
                                            cr = contrast_ratio(fg, shape_bg)
                                            if cr is not None:
                                                contrast_samples.append({
                                                    "fg": fg,
                                                    "bg": shape_bg,
                                                    "ratio": cr,
                                                    "font_pt": sz_val,
                                                })
                                line = "".join(p_text_parts).strip()
                                if line:
                                    paragraphs.append(line)

                        shapes_out.append({
                            "kind": "shape",
                            "id": cnv.get("id") if cnv is not None else None,
                            "name": cnv.get("name") if cnv is not None else None,
                            "is_placeholder": ph is not None,
                            "placeholder_type": ph_type,
                            "placeholder_idx": ph_idx,
                            "matched_layout_placeholder": matched_lph is not None if ph is not None else None,
                            "geometry": geom,
                            "geometry_source": geom_source,
                            "text": "\n".join(paragraphs),
                            "char_count": sum(len(p) for p in paragraphs),
                            "explicit_font_sizes_pt": sorted(set(explicit_sizes)),
                            "resolved_font_sizes_pt": sorted(set(resolved_sizes)),
                            "fonts_used": sorted(fonts_used),
                            "min_contrast_ratio": min((c["ratio"] for c in contrast_samples), default=None),
                            "contrast_samples": contrast_samples[:5],
                        })

                    elif tag == "pic":
                        cnv = child.find("p:nvPicPr/p:cNvPr", NS)
                        geom = parse_xfrm(child.find("p:spPr/a:xfrm", NS))
                        blip = child.find(".//a:blip", NS)
                        embed_rid = blip.get(f"{{{R_NS}}}embed") if blip is not None else None
                        media_part = srels[embed_rid]["target"] if (embed_rid and embed_rid in srels) else None
                        src_rect = child.find("p:blipFill/a:srcRect", NS)
                        crop = {
                            k: round(int(src_rect.get(k, "0")) / 100000.0, 4)
                            for k in ("l", "t", "r", "b")
                        } if src_rect is not None else {"l": 0.0, "t": 0.0, "r": 0.0, "b": 0.0}

                        native_px = None
                        media_sha = None
                        aspect_distortion = None
                        effective_dpi = None
                        if media_part and media_part in names:
                            mbytes = zf.read(media_part)
                            media_sha = sha256_bytes(mbytes)
                            native_px = image_dimensions_from_bytes(mbytes)
                            if native_px and geom and geom["w_emu"] > 0 and geom["h_emu"] > 0:
                                eff_w = native_px[0] * max(0.01, 1.0 - crop["l"] - crop["r"])
                                eff_h = native_px[1] * max(0.01, 1.0 - crop["t"] - crop["b"])
                                src_ar = eff_w / eff_h
                                disp_ar = geom["w_emu"] / geom["h_emu"]
                                aspect_distortion = round(abs(disp_ar - src_ar) / src_ar, 4)
                                dpi_x = eff_w / (geom["w_emu"] / EMU_PER_INCH)
                                dpi_y = eff_h / (geom["h_emu"] / EMU_PER_INCH)
                                effective_dpi = round(min(dpi_x, dpi_y), 1)

                        pic_rec = {
                            "kind": "picture",
                            "id": cnv.get("id") if cnv is not None else None,
                            "name": cnv.get("name") if cnv is not None else None,
                            "geometry": geom,
                            "media_part": media_part,
                            "media_sha256": media_sha,
                            "native_px": list(native_px) if native_px else None,
                            "crop": crop,
                            "aspect_distortion": aspect_distortion,
                            "effective_dpi": effective_dpi,
                        }
                        pictures_out.append(pic_rec)
                        shapes_out.append(pic_rec)

                    elif tag == "graphicFrame":
                        cnv = child.find("p:nvGraphicFramePr/p:cNvPr", NS)
                        geom = parse_xfrm(child.find("p:xfrm", NS))
                        gdata = child.find("a:graphic/a:graphicData", NS)
                        uri = gdata.get("uri", "") if gdata is not None else ""
                        if "table" in uri:
                            tables_count += 1
                            gkind = "table"
                        elif "chart" in uri:
                            charts_count += 1
                            gkind = "chart"
                        elif "diagram" in uri:
                            gkind = "smartart"
                            unsupported_features.append("SmartArt")
                        elif "ole" in uri:
                            gkind = "ole"
                            unsupported_features.append("OLE")
                        else:
                            gkind = "graphicFrame"
                        shapes_out.append({
                            "kind": gkind,
                            "id": cnv.get("id") if cnv is not None else None,
                            "name": cnv.get("name") if cnv is not None else None,
                            "geometry": geom,
                            "uri": uri,
                        })

                    elif tag == "grpSp":
                        cnv = child.find("p:nvGrpSpPr/p:cNvPr", NS)
                        geom = parse_xfrm(child.find("p:grpSpPr/a:xfrm", NS))
                        unsupported_features.append("group_shape")
                        shapes_out.append({
                            "kind": "group",
                            "id": cnv.get("id") if cnv is not None else None,
                            "name": cnv.get("name") if cnv is not None else None,
                            "geometry": geom,
                        })

            if slide_root.find(".//p:timing", NS) is not None:
                unsupported_features.append("animation")

            slides_out.append({
                "slide": idx,
                "part": slide_part,
                "layout_part": layout_part,
                "layout_sha256": layout_info.get("sha256"),
                "layout_name": layout_info.get("name"),
                "master_part": master_part,
                "master_sha256": master_info.get("sha256"),
                "theme_sha256": theme_info.get("sha256"),
                "background_hex": slide_bg,
                "has_slidenum_field": has_slidenum_field,
                "notes_part": notes_part,
                "notes_text": notes_text,
                "tables_count": tables_count,
                "charts_count": charts_count,
                "pictures": pictures_out,
                "shapes": shapes_out,
                "broken_relationships": broken_rels,
                "unsupported_features": sorted(set(unsupported_features)),
            })

    return {
        "pptx": str(pptx_path),
        "package_sha256": tokens["package_sha256"],
        "slide_size": tokens["slide_size"],
        "slide_count": len(slides_out),
        "slide_masters": tokens["slide_masters"],
        "slides": slides_out,
        "structural_errors": structural_errors,
    }


# ---------------------------------------------------------------------------
# Environment & System Font Availability Probe
# ---------------------------------------------------------------------------

def module_version(name: str) -> Optional[str]:
    try:
        mod = importlib.import_module(name)
    except ImportError:
        return None
    return str(getattr(mod, "__version__", "available"))


def discover_system_fonts() -> Tuple[str, List[str]]:
    """Return (discovery_method, sorted_lowercase_font_names)."""
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            res = subprocess.run(
                [fc_list, ":", "family"],
                capture_output=True, text=True, timeout=15, check=False,
            )
            if res.returncode == 0 and res.stdout:
                families: set[str] = set()
                for line in res.stdout.splitlines():
                    for part in line.split(","):
                        clean = part.strip()
                        if clean:
                            families.add(clean)
                return ("fc-list", sorted(families))
        except (OSError, subprocess.TimeoutExpired):
            pass

    if os.name == "nt":
        fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        if fonts_dir.is_dir():
            names = sorted({p.stem for p in fonts_dir.iterdir() if p.suffix.lower() in {".ttf", ".otf", ".ttc"}})
            return ("windows_fonts_dir", names)

    return ("unavailable", [])


def probe_environment(tokens: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    method, installed_fonts = discover_system_fonts()
    installed_lower = {f.lower() for f in installed_fonts}

    requested_fonts: List[Dict[str, Any]] = []
    missing_fonts: List[str] = []
    if tokens:
        seen_req: set[str] = set()
        for m in tokens.get("slide_masters", []):
            fmap = (m.get("theme") or {}).get("fonts") or {}
            for role, scripts in fmap.items():
                for script, fname in scripts.items():
                    if not fname or fname in seen_req:
                        continue
                    seen_req.add(fname)
                    if method == "unavailable":
                        status = "unknown"
                    else:
                        fl = fname.lower()
                        found = any(fl == inst or fl in inst for inst in installed_lower)
                        status = "installed" if found else "missing_likely_substituted"
                        if not found:
                            missing_fonts.append(fname)
                    requested_fonts.append({
                        "role": role,
                        "script": script,
                        "requested_font": fname,
                        "status": status,
                    })

    return {
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "tools": {
            "soffice": shutil.which("soffice"),
            "libreoffice": shutil.which("libreoffice"),
            "pdftoppm": shutil.which("pdftoppm"),
            "fc-list": shutil.which("fc-list"),
            "python-pptx": module_version("pptx"),
            "pymupdf": module_version("pymupdf") or module_version("fitz"),
            "Pillow": module_version("PIL"),
            "lxml": module_version("lxml"),
        },
        "font_discovery_method": method,
        "installed_font_count": len(installed_fonts),
        "template_theme_fonts": requested_fonts,
        "missing_theme_fonts": sorted(set(missing_fonts)),
    }


# ---------------------------------------------------------------------------
# Result Contract Initializer
# ---------------------------------------------------------------------------

def initial_value(spec: Any) -> Any:
    if not isinstance(spec, dict):
        return None
    if "default" in spec:
        return spec["default"]
    if isinstance(spec.get("properties"), dict):
        return {k: initial_value(v) for k, v in spec["properties"].items()}
    if isinstance(spec.get("fields"), dict):
        return {k: initial_value(v) for k, v in spec["fields"].items()}
    kind = spec.get("type")
    if isinstance(kind, list):
        kind = next((k for k in kind if k != "null"), "null")
    return {
        "integer": 0,
        "number": 0.0,
        "boolean": False,
        "string": "",
        "array": [],
        "object": {},
    }.get(kind, None)


def contract_skeleton(contract: Any) -> Dict[str, Any]:
    if isinstance(contract, dict):
        props = contract.get("properties")
        source = props if isinstance(props, dict) else contract
        return {k: initial_value(v) for k, v in source.items()}
    if isinstance(contract, list):
        out: Dict[str, Any] = {}
        for item in contract:
            if isinstance(item, str):
                out[item] = None
            elif isinstance(item, dict):
                name = item.get("name") or item.get("field")
                if not isinstance(name, str) or not name:
                    raise InspectError("output_contract list entry lacks name/field")
                out[name] = initial_value(item)
            else:
                raise InspectError("output_contract list entries must be strings or objects")
        return out
    raise InspectError("output_contract must be an object or array")


def merge_missing(current: Any, required: Any) -> Any:
    if not isinstance(current, dict) or not isinstance(required, dict):
        return current
    for key, val in required.items():
        if key not in current:
            current[key] = val
        else:
            current[key] = merge_missing(current[key], val)
    return current


def cmd_init_result(args: argparse.Namespace) -> int:
    case = read_json(args.case)
    if not isinstance(case, dict) or not isinstance(case.get("case_id"), (str, int)):
        raise InspectError("case.json must contain a string or integer case_id")
    if "output_contract" not in case:
        raise InspectError("case.json lacks output_contract")
    required = contract_skeleton(case["output_contract"])
    if args.output.exists():
        result = read_json(args.output)
        if not isinstance(result, dict):
            raise InspectError("existing result.json must be a JSON object")
        if result.get("case_id") != case["case_id"]:
            raise InspectError("existing result.json case_id mismatch")
    else:
        result = {"case_id": case["case_id"]}
    merge_missing(result, required)
    result["case_id"] = case["case_id"]
    if "status" in required and not result.get("status"):
        result["status"] = "partial"
    write_json(args.output, result)
    print(f"OK: initialized {args.output} (case_id={case['case_id']}, fields={len(required)})")
    return 0


def cmd_template(args: argparse.Namespace) -> int:
    tokens = extract_template_tokens(args.pptx)
    write_json(args.output, tokens)
    if args.probe_env:
        env_report = probe_environment(tokens)
        write_json(args.probe_env, env_report)

    if args.require_aspect is not None:
        actual = tokens["slide_size"]["aspect"]
        if abs(actual - args.require_aspect) > 0.015:
            print(
                f"FAIL: template aspect {actual} does not match required {args.require_aspect}",
                file=sys.stderr,
            )
            return 1

    sz = tokens["slide_size"]
    n_layouts = sum(len(m.get("layouts", [])) for m in tokens["slide_masters"])
    print(
        f"OK: {args.pptx.name} — {sz['width_in']}x{sz['height_in']} in (aspect {sz['aspect']}), "
        f"{len(tokens['slide_masters'])} master(s), {n_layouts} layout(s) -> {args.output}"
    )
    return 0


def cmd_deck(args: argparse.Namespace) -> int:
    report = inspect_deck(args.pptx)
    write_json(args.output, report)
    errs = report.get("structural_errors") or []
    print(
        f"INSPECTED: {args.pptx.name} — {report['slide_count']} slide(s), "
        f"{len(errs)} structural error(s) -> {args.output}"
    )
    return 1 if errs else 0


# ---------------------------------------------------------------------------
# Input-file inventory (roles, SHA-256, parse hints)
# ---------------------------------------------------------------------------

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".eps", ".emf", ".wmf"}
TABLE_EXTS = {".csv", ".tsv", ".xlsx", ".xls", ".ods"}
DOC_EXTS = {".docx", ".doc", ".pdf", ".txt", ".md", ".tex"}
PPTX_EXT = ".pptx"


def guess_input_role(rel_path: str) -> str:
    name = Path(rel_path).name.lower()
    if name == "case.json":
        return "case_definition"
    if name == "task.md":
        return "task_instruction"
    if rel_path.lower().endswith(PPTX_EXT):
        if "template" in name:
            return "template"
        if any(k in name for k in ("start", "deck", "draft", "source", "原始", "初稿")):
            return "starting_deck"
        return "pptx_deck"
    ext = Path(rel_path).suffix.lower()
    if ext in IMAGE_EXTS:
        return "figure_image"
    if ext in TABLE_EXTS:
        return "tabular_data"
    if name.endswith(".pdf"):
        return "source_pdf"
    if ext in DOC_EXTS:
        return "source_document"
    return "other"


def input_parse_hint(rel_path: str, data: bytes) -> Optional[Dict[str, Any]]:
    ext = Path(rel_path).suffix.lower()
    if ext in IMAGE_EXTS:
        dims = image_dimensions_from_bytes(data)
        return {"kind": "image", "pixel_dims": list(dims) if dims else None}
    if ext == ".pdf" or data.startswith(b"%PDF-"):
        return {"kind": "pdf", "magic_bytes_ok": data.startswith(b"%PDF-")}
    if ext == PPTX_EXT or data.startswith(b"PK\x03\x04"):
        return {"kind": "zip_package", "magic_bytes_ok": data.startswith(b"PK\x03\x04")}
    return None


def cmd_inventory(args: argparse.Namespace) -> int:
    input_dir: Path = args.input_dir
    if not input_dir.is_dir():
        raise InspectError(f"Input directory does not exist: {input_dir}")
    files: List[Dict[str, Any]] = []
    for p in sorted(input_dir.rglob("*")):
        if not p.is_file():
            continue
        if p.name.startswith("~$") or p.name.endswith(".lock") or p.name == ".DS_Store":
            continue
        rel = p.relative_to(input_dir).as_posix()
        st = p.stat()
        rec: Dict[str, Any] = {
            "path": rel,
            "role": guess_input_role(rel),
            "size_bytes": st.st_size,
            "mtime_unix": int(st.st_mtime),
        }
        try:
            raw = p.read_bytes()
            rec["sha256"] = sha256_bytes(raw)
            hint = input_parse_hint(rel, raw)
            if hint:
                rec["parse_hint"] = hint
        except OSError as exc:
            rec["sha256"] = None
            rec["parse_error"] = f"{type(exc).__name__}: {exc}"
        files.append(rec)

    report = {
        "input_dir": str(input_dir),
        "generated_by": "inspect_template.py inventory",
        "file_count": len(files),
        "files": files,
        "role_counts": {r: sum(1 for f in files if f["role"] == r) for r in sorted({f["role"] for f in files})},
    }
    write_json(args.output, report)
    print(f"OK: inventoried {len(files)} file(s) from {input_dir} -> {args.output}")
    return 0


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init-result", help="Initialize result.json from case.json output_contract")
    p_init.add_argument("--case", type=Path, required=True)
    p_init.add_argument("--output", type=Path, required=True)
    p_init.set_defaults(func=cmd_init_result)

    p_tpl = sub.add_parser("template", help="Extract design_tokens.json and probe environment")
    p_tpl.add_argument("--pptx", type=Path, required=True)
    p_tpl.add_argument("--output", type=Path, required=True)
    p_tpl.add_argument("--require-aspect", type=float, default=None)
    p_tpl.add_argument("--probe-env", type=Path, default=None)
    p_tpl.set_defaults(func=cmd_template)

    p_deck = sub.add_parser("deck", help="Inspect a PPTX deck in detail")
    p_deck.add_argument("--pptx", type=Path, required=True)
    p_deck.add_argument("--output", type=Path, required=True)
    p_deck.set_defaults(func=cmd_deck)

    p_inv = sub.add_parser("inventory", help="Inventory all input files with roles, SHA-256 and parse hints")
    p_inv.add_argument("--input-dir", type=Path, required=True)
    p_inv.add_argument("--output", type=Path, required=True)
    p_inv.set_defaults(func=cmd_inventory)

    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except InspectError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
