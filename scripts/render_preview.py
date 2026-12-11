#!/usr/bin/env python3
"""Export the final PPTX to PDF + per-slide PNGs, build a contact sheet, and run pixel visual checks.

Exporters:
  - libreoffice (default when soffice/libreoffice is available)
  - powerpoint  (Windows PowerPoint COM, explicit opt-in)
  - python      (disclosed limited PyMuPDF/python-pptx fallback ONLY when Office/LO is absent)

Never fabricates visual-review passes: automated pixel metrics (edge bleed, whitespace, blank check)
are recorded objectively, while human/agent page checks remain 'unknown' until --review is provided.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib
import json
import math
import os
import platform
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

DECK_CHECKS = (
    "layout",
    "bounds",
    "fonts",
    "colors",
    "figures",
    "footer",
    "notes_sources",
    "export_consistency",
)


class RenderError(Exception):
    pass


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
    )


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def module_version(name: str) -> Optional[str]:
    try:
        mod = importlib.import_module(name)
    except ImportError:
        return None
    return str(getattr(mod, "__version__", "available"))


def discover_tools() -> Dict[str, Any]:
    return {
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "soffice": shutil.which("soffice"),
        "libreoffice": shutil.which("libreoffice"),
        "pdftoppm": shutil.which("pdftoppm"),
        "python-pptx": module_version("pptx"),
        "pymupdf": module_version("pymupdf") or module_version("fitz"),
        "Pillow": module_version("PIL"),
    }


def run_cmd(cmd: List[str], timeout: int = 180) -> Dict[str, Any]:
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, check=False)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise RenderError(f"Command failed or timed out: {cmd!r}: {exc}") from exc
    rec = {
        "command": cmd,
        "returncode": proc.returncode,
        "stdout": proc.stdout[-3000:],
        "stderr": proc.stderr[-3000:],
    }
    if proc.returncode != 0:
        raise RenderError(f"Command exited {proc.returncode}: {proc.stderr.strip() or proc.stdout.strip()}")
    return rec


def export_libreoffice(source: Path, target_pdf: Path, executable: Path) -> Tuple[List[Dict[str, Any]], List[str]]:
    cmds: List[Dict[str, Any]] = []
    with tempfile.TemporaryDirectory(prefix="ppt-lo-profile-") as prof:
        cmd = [
            str(executable),
            "--headless",
            f"-env:UserInstallation={Path(prof).as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(target_pdf.parent),
            str(source),
        ]
        cmds.append(run_cmd(cmd))
    produced = target_pdf.parent / (source.stem + ".pdf")
    if produced != target_pdf:
        if not produced.is_file():
            raise RenderError(f"LibreOffice did not produce {produced.name}")
        produced.replace(target_pdf)
    if not target_pdf.is_file() or not target_pdf.read_bytes().startswith(b"%PDF-"):
        raise RenderError("LibreOffice did not produce a valid PDF")
    return cmds, []


def export_powerpoint(source: Path, target_pdf: Path) -> Tuple[List[Dict[str, Any]], List[str]]:
    if os.name != "nt":
        raise RenderError("PowerPoint COM export is only supported on Windows")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RenderError(f"PowerPoint COM requires pywin32: {exc}") from exc
    app = pres = None
    try:
        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Open(str(source.resolve()), WithWindow=False)
        pres.SaveAs(str(target_pdf.resolve()), 32)  # ppSaveAsPDF
    except Exception as exc:
        raise RenderError(f"PowerPoint COM failed: {type(exc).__name__}: {exc}") from exc
    finally:
        if pres is not None:
            pres.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()
    if not target_pdf.is_file() or not target_pdf.read_bytes().startswith(b"%PDF-"):
        raise RenderError("PowerPoint COM did not produce a valid PDF")
    return [{"command": ["PowerPoint.COM", "SaveAs(ppSaveAsPDF)"], "returncode": 0}], []


def _shape_font_pt(shape: Any) -> float:
    sizes: List[float] = []
    if getattr(shape, "has_text_frame", False):
        for p in shape.text_frame.paragraphs:
            if p.font.size:
                sizes.append(p.font.size.pt)
            for r in p.runs:
                if r.font.size:
                    sizes.append(r.font.size.pt)
    return max(sizes) if sizes else 16.0


def export_python_fallback(source: Path, target_pdf: Path) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Disclosed limited direct renderer using python-pptx + PyMuPDF."""
    try:
        import pymupdf as pdf
    except ImportError:
        try:
            import fitz as pdf
        except ImportError as exc:
            raise RenderError(f"Limited Python exporter needs pymupdf/fitz: {exc}") from exc
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError as exc:
        raise RenderError(f"Limited Python exporter needs python-pptx: {exc}") from exc

    prs = Presentation(str(source))
    doc = pdf.open()
    warnings = [
        "Limited Python fallback renderer used: theme inheritance, CJK fallback metrics, "
        "charts, SmartArt, and exact Office line breaking are NOT Office-fidelity certified."
    ]
    for s_idx, slide in enumerate(prs.slides, 1):
        page = doc.new_page(width=prs.slide_width / 12700, height=prs.slide_height / 12700)
        page.draw_rect(page.rect, fill=(1, 1, 1), color=None)
        for sh in slide.shapes:
            try:
                if None in (sh.left, sh.top, sh.width, sh.height):
                    continue
                rect = pdf.Rect(
                    sh.left / 12700,
                    sh.top / 12700,
                    (sh.left + sh.width) / 12700,
                    (sh.top + sh.height) / 12700,
                )
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    page.insert_image(rect, stream=sh.image.blob, keep_proportion=True)
                elif getattr(sh, "has_text_frame", False) and sh.text.strip():
                    rem = page.insert_textbox(
                        rect, sh.text, fontsize=_shape_font_pt(sh), fontname="helv", color=(0.1, 0.14, 0.19)
                    )
                    if rem < 0:
                        warnings.append(f"slide {s_idx}: limited renderer detected text overflow in {sh.name}")
                elif getattr(sh, "has_table", False):
                    n_r = len(sh.table.rows)
                    n_c = len(sh.table.columns)
                    for r_i, row in enumerate(sh.table.rows):
                        for c_i, cell in enumerate(row.cells):
                            crect = pdf.Rect(
                                rect.x0 + rect.width * c_i / n_c,
                                rect.y0 + rect.height * r_i / n_r,
                                rect.x0 + rect.width * (c_i + 1) / n_c,
                                rect.y0 + rect.height * (r_i + 1) / n_r,
                            )
                            page.draw_rect(crect, color=(0.8, 0.84, 0.88), width=0.5)
                            if cell.text.strip():
                                page.insert_textbox(crect, cell.text, fontsize=11, fontname="helv")
                elif getattr(sh, "has_chart", False):
                    warnings.append(f"slide {s_idx}: chart {sh.name} skipped by limited Python renderer")
            except Exception as exc:
                warnings.append(f"slide {s_idx}: skipped {sh.name}: {type(exc).__name__}: {exc}")
    doc.set_metadata({
        "title": source.stem,
        "subject": "Limited Python direct render of final PPTX",
        "creator": "render_preview.py",
    })
    doc.save(target_pdf, garbage=4, deflate=True)
    doc.close()
    return [{"command": ["python-pptx", "PyMuPDF", "direct_render"], "returncode": 0}], warnings


def rasterize_pdf(pdf_path: Path, preview_dir: Path, dpi: int, pdftoppm: Optional[str]) -> Tuple[List[Dict[str, Any]], int]:
    cmds: List[Dict[str, Any]] = []
    if pdftoppm:
        prefix = preview_dir / "page"
        cmds.append(run_cmd([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)]))
        pages = sorted(preview_dir.glob("page-*.png"), key=lambda p: int(p.stem.split("-")[-1]))
        for idx, p in enumerate(pages, 1):
            p.replace(preview_dir / f"slide-{idx:03d}.png")
        return cmds, len(pages)
    try:
        import pymupdf as pdf
    except ImportError:
        try:
            import fitz as pdf
        except ImportError as exc:
            raise RenderError("PDF-to-PNG requires pdftoppm or PyMuPDF") from exc
    doc = pdf.open(pdf_path)
    for idx, page in enumerate(doc, 1):
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        pix.save(preview_dir / f"slide-{idx:03d}.png")
    count = len(doc)
    doc.close()
    cmds.append({"command": ["PyMuPDF", f"get_pixmap(dpi={dpi})"], "returncode": 0})
    return cmds, count


# ---------------------------------------------------------------------------
# Automated Pixel-Level Visual Diagnostics & Contact Sheet (Pillow)
# ---------------------------------------------------------------------------

def analyze_slide_png(png_path: Path) -> Dict[str, Any]:
    """Measure edge-bleed, whitespace ratio, and blank-slide suspicion using Pillow."""
    try:
        from PIL import Image
    except ImportError:
        return {"available": False, "note": "Pillow unavailable"}

    with Image.open(png_path) as im:
        rgb = im.convert("RGB")
        w, h = rgb.size
        # Downsample for fast, deterministic pixel stats
        thumb_w = 320
        thumb_h = max(1, int(round(h * thumb_w / w)))
        small = rgb.resize((thumb_w, thumb_h))
        pixels = list(small.getdata())

    # Estimate background color from the 4 corner pixels
    corners = [
        pixels[0],
        pixels[thumb_w - 1],
        pixels[(thumb_h - 1) * thumb_w],
        pixels[-1],
    ]
    bg_r = sum(c[0] for c in corners) / 4.0
    bg_g = sum(c[1] for c in corners) / 4.0
    bg_b = sum(c[2] for c in corners) / 4.0

    def is_ink(px: Tuple[int, int, int]) -> bool:
        return (abs(px[0] - bg_r) + abs(px[1] - bg_g) + abs(px[2] - bg_b)) > 36

    margin_x = max(2, int(round(thumb_w * 0.015)))
    margin_y = max(2, int(round(thumb_h * 0.015)))

    total_px = thumb_w * thumb_h
    ink_total = 0
    edge_total = 0
    edge_ink = 0
    for y in range(thumb_h):
        row_off = y * thumb_w
        on_y_edge = y < margin_y or y >= (thumb_h - margin_y)
        for x in range(thumb_w):
            ink = is_ink(pixels[row_off + x])
            if ink:
                ink_total += 1
            if on_y_edge or x < margin_x or x >= (thumb_w - margin_x):
                edge_total += 1
                if ink:
                    edge_ink += 1

    non_bg_ratio = round(ink_total / max(1, total_px), 4)
    whitespace_ratio = round(1.0 - non_bg_ratio, 4)
    edge_bleed_ratio = round(edge_ink / max(1, edge_total), 4)

    flags: List[str] = []
    if non_bg_ratio < 0.005:
        flags.append("nearly_blank_slide")
    if non_bg_ratio > 0.72:
        flags.append("high_density_low_whitespace")
    if edge_bleed_ratio > 0.06:
        flags.append("outer_margin_edge_bleed")

    return {
        "available": True,
        "resolution_px": [w, h],
        "non_background_ratio": non_bg_ratio,
        "whitespace_ratio": whitespace_ratio,
        "edge_bleed_ratio": edge_bleed_ratio,
        "flags": flags,
    }


def build_contact_sheet(png_paths: List[Path], out_path: Path, cols: int = 3) -> Optional[str]:
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        return None
    if not png_paths:
        return None
    tile_w = 420
    with Image.open(png_paths[0]) as first:
        aspect = first.height / max(1, first.width)
    tile_h = int(round(tile_w * aspect))
    pad = 16
    label_h = 22
    rows = math.ceil(len(png_paths) / cols)
    sheet_w = cols * tile_w + (cols + 1) * pad
    sheet_h = rows * (tile_h + label_h) + (rows + 1) * pad
    sheet = Image.new("RGB", (sheet_w, sheet_h), (242, 245, 248))
    draw = ImageDraw.Draw(sheet)

    for idx, p in enumerate(png_paths):
        r, c = divmod(idx, cols)
        x = pad + c * (tile_w + pad)
        y = pad + r * (tile_h + label_h + pad)
        with Image.open(p) as im:
            tile = im.convert("RGB").resize((tile_w, tile_h))
        sheet.paste(tile, (x, y + label_h))
        draw.rectangle([x, y + label_h, x + tile_w, y + label_h + tile_h], outline=(190, 198, 206), width=1)
        draw.text((x + 4, y + 4), f"Slide {idx + 1}", fill=(27, 36, 48))

    sheet.save(out_path)
    return str(out_path)


def write_review_template(path: Path, count: int) -> None:
    """Emit a schema-exact page_review.json skeleton for the Agent to fill after inspecting PNGs."""
    slides = [
        {
            "slide": n,
            "status": "unknown",
            "observations": f"TODO: describe what is visible in previews/slide-{n:03d}.png "
                            "(legibility, overflow, overlap, glyphs, figure/axis readability).",
            "checks": {k: "unknown" for k in DECK_CHECKS},
        }
        for n in range(1, count + 1)
    ]
    write_json(path, {"slides": slides})


def load_review(path: Optional[Path], count: int) -> List[Dict[str, Any]]:
    if path is None:
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise RenderError(f"Cannot read review JSON {path}: {exc}") from exc
    entries = data.get("slides") if isinstance(data, dict) else None
    if not isinstance(entries, list) or [e.get("slide") if isinstance(e, dict) else None for e in entries] != list(range(1, count + 1)):
        raise RenderError("Review JSON must contain ordered slides 1..N")
    for idx, entry in enumerate(entries, 1):
        if entry.get("status") not in {"pass", "fail", "unknown"}:
            raise RenderError(f"Review slide {idx}: invalid status")
        if not isinstance(entry.get("observations"), str) or not entry["observations"].strip():
            raise RenderError(f"Review slide {idx}: missing non-empty observations")
        checks = entry.get("checks")
        if not isinstance(checks, dict) or set(checks) != set(DECK_CHECKS):
            raise RenderError(f"Review slide {idx}: checks must contain exact keys {DECK_CHECKS}")
        if any(v not in {"pass", "fail", "unknown", "not_applicable"} for v in checks.values()):
            raise RenderError(f"Review slide {idx}: invalid check value")
        if entry["status"] == "pass" and any(v not in {"pass", "not_applicable"} for v in checks.values()):
            raise RenderError(f"Review slide {idx}: status='pass' contradicts unresolved check(s)")
    return entries


def export_deck(args: argparse.Namespace) -> Dict[str, Any]:
    tools = discover_tools()
    if not args.pptx.is_file():
        raise RenderError(f"PPTX does not exist: {args.pptx}")

    commands: List[Dict[str, Any]] = []
    warnings: List[str] = []

    with tempfile.TemporaryDirectory(prefix="ppt-render-") as tmp:
        tmp_dir = Path(tmp)
        pdf_tmp = tmp_dir / "presentation.pdf"
        png_tmp = tmp_dir / "previews"
        png_tmp.mkdir()

        exporter = args.exporter
        if exporter == "auto":
            soffice = args.soffice or tools["soffice"] or tools["libreoffice"]
            exporter = "libreoffice" if soffice else "python"

        if exporter == "libreoffice":
            exe = args.soffice or tools["soffice"] or tools["libreoffice"]
            if not exe:
                raise RenderError("LibreOffice/soffice not found")
            c, w = export_libreoffice(args.pptx, pdf_tmp, Path(exe))
        elif exporter == "powerpoint":
            c, w = export_powerpoint(args.pptx, pdf_tmp)
        elif exporter == "python":
            c, w = export_python_fallback(args.pptx, pdf_tmp)
        else:
            raise RenderError(f"Unsupported exporter: {exporter}")

        commands.extend(c)
        warnings.extend(w)

        png_cmds, page_count = rasterize_pdf(pdf_tmp, png_tmp, args.dpi, tools["pdftoppm"])
        commands.extend(png_cmds)
        if page_count != args.expected_slides:
            raise RenderError(f"Exported {page_count} page(s), expected {args.expected_slides}")

        args.output_dir.mkdir(parents=True, exist_ok=True)
        final_pdf = args.output_dir / "presentation.pdf"
        shutil.copyfile(pdf_tmp, final_pdf)

        final_previews = args.output_dir / "previews"
        final_previews.mkdir(parents=True, exist_ok=True)
        for old in final_previews.glob("slide-*.png"):
            old.unlink()
        png_list: List[Path] = []
        for src_png in sorted(png_tmp.glob("slide-*.png")):
            dst_png = final_previews / src_png.name
            shutil.copyfile(src_png, dst_png)
            png_list.append(dst_png)

    contact_sheet = build_contact_sheet(png_list, final_previews / "contact_sheet.png")
    reviews = load_review(args.review, args.expected_slides)

    is_office_renderer = exporter in {"libreoffice", "powerpoint"}
    slides_out: List[Dict[str, Any]] = []
    for idx, png_p in enumerate(png_list, 1):
        pmetrics = analyze_slide_png(png_p)
        for fl in pmetrics.get("flags", []):
            warnings.append(f"slide {idx}: pixel diagnostic flagged '{fl}'")
        if reviews:
            entry = dict(reviews[idx - 1])
            entry["pixel_metrics"] = pmetrics
        else:
            checks = {k: "unknown" for k in DECK_CHECKS}
            # Only full Office/LibreOffice renderers can claim automated export_consistency
            checks["export_consistency"] = "pass" if is_office_renderer else "unknown"
            entry = {
                "slide": idx,
                "status": "unknown",
                "observations": (
                    "Exported via Office renderer and pixel-measured; visual page review not yet recorded."
                    if is_office_renderer
                    else "Limited Python draft only (missing master/theme/CJK fidelity); NOT valid for visual sign-off."
                ),
                "checks": checks,
                "pixel_metrics": pmetrics,
            }
        slides_out.append(entry)

    all_passed = all(s["status"] == "pass" for s in slides_out)
    status = "pass" if all_passed else ("review_required" if is_office_renderer else "limited_draft")
    return {
        "status": status,
        "exporter": exporter,
        "fidelity": "office_renderer" if is_office_renderer else "limited_draft_only",
        "tools": tools,
        "commands": commands,
        "warnings": sorted(set(warnings)),
        "pptx_sha256": sha256_file(args.pptx),
        "pdf_sha256": sha256_file(final_pdf),
        "pdf": "presentation.pdf",
        "previews": [f"previews/slide-{n:03d}.png" for n in range(1, args.expected_slides + 1)],
        "contact_sheet": "previews/contact_sheet.png" if contact_sheet else None,
        "slides": slides_out,
        "limitations": (
            "Pixel diagnostics catch blank slides, low whitespace, and outer-margin bleed, "
            "but do not replace human/agent visual review of scientific legibility."
        ),
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--expected-slides", type=int, required=True)
    parser.add_argument("--exporter", choices=("auto", "libreoffice", "powerpoint", "python"), default="auto")
    parser.add_argument("--soffice", type=Path, default=None)
    parser.add_argument("--review", type=Path, default=None)
    parser.add_argument("--report", type=Path, default=None)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--require-reviewed", action="store_true")
    parser.add_argument("--write-review-template", type=Path, default=None,
                        help="Emit a schema-exact page_review.json skeleton (status 'unknown') before rendering")
    args = parser.parse_args(argv)

    if args.expected_slides < 1 or args.dpi < 72:
        parser.error("--expected-slides must be >= 1 and --dpi >= 72")

    if args.write_review_template is not None:
        write_review_template(args.write_review_template, args.expected_slides)
        print(f"REVIEW TEMPLATE: {args.expected_slides} slide(s) -> {args.write_review_template}")

    report_path = args.report or (args.output_dir / "render_report.json")
    try:
        report = export_deck(args)
        write_json(report_path, report)
        print(f"RENDERED: {args.expected_slides} page(s) via {report['exporter']}; status={report['status']}")
        if args.require_reviewed and report["status"] != "pass":
            print("FAIL: page-level visual review is incomplete", file=sys.stderr)
            return 1
        return 0
    except Exception as exc:
        err_report = {
            "status": "fail",
            "errors": [f"{type(exc).__name__}: {exc}"],
            "tools": discover_tools(),
            "pptx": str(args.pptx),
            "slides": [],
        }
        write_json(report_path, err_report)
        print(f"RENDER ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
