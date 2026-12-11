#!/usr/bin/env python3
"""Comprehensive end-to-end test suite for academic-ppt-template-adapter.

All fixtures (templates, starting decks, figures, corrupt inputs) are generated inside
tempfile.TemporaryDirectory() so no binary files ever enter the submission package.
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL_ROOT / "scripts"


def run_script(script_name: str, args: list[str]) -> subprocess.CompletedProcess[str]:
    cmd = [sys.executable, str(SCRIPTS / script_name)] + args
    return subprocess.run(cmd, capture_output=True, text=True, check=False)


def make_synthetic_figure(path: Path, width: int = 1200, height: int = 750) -> Path:
    im = Image.new("RGB", (width, height), (250, 252, 255))
    draw = ImageDraw.Draw(im)
    draw.rectangle([80, 60, width - 60, height - 90], outline=(27, 36, 48), width=4)
    draw.rectangle([180, 220, 340, height - 90], fill=(31, 78, 121))
    draw.rectangle([480, 360, 640, height - 90], fill=(68, 114, 196))
    draw.rectangle([780, 440, 940, height - 90], fill=(112, 173, 71))
    im.save(path)
    return path


def make_template_pptx(path: Path, width_in: float = 13.333, height_in: float = 7.5) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    # Add one sample slide to verify adapt_deck removes sample slides cleanly
    sample = prs.slides.add_slide(prs.slide_layouts[0])
    if sample.shapes.title:
        sample.shapes.title.text = "Template Sample Cover"
    prs.save(str(path))
    return path


def make_starting_deck(path: Path, fig_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(7.5)

    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Starting Deck Cover"
    s1.notes_slide.notes_text_frame.text = "Original cover note from starting deck."

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Starting Deck Result"
    s2.placeholders[1].text = "Original key finding bullet."
    s2.shapes.add_picture(str(fig_path), Inches(5.2), Inches(2.0), width=Inches(4.0))
    s2.notes_slide.notes_text_frame.text = "Original result note referencing Fig. 1."

    prs.save(str(path))
    return path


def make_case_json(path: Path, case_id: str = "synthetic-test-001") -> Path:
    data = {
        "case_id": case_id,
        "output_contract": {
            "status": {"type": "string"},
            "presentation_pptx": {"type": "string"},
            "presentation_pdf": {"type": "string"},
            "previews": {"type": "array"},
            "slide_count": {"type": "integer"},
            "limitations": {"type": "array"},
        },
    }
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return path


def make_review_json(path: Path, count: int) -> Path:
    slides = []
    for n in range(1, count + 1):
        slides.append({
            "slide": n,
            "status": "pass",
            "observations": f"Synthetic slide {n} verified cleanly within safe bounds.",
            "checks": {
                "layout": "pass",
                "bounds": "pass",
                "fonts": "pass",
                "colors": "pass",
                "figures": "pass" if n == 2 else "not_applicable",
                "footer": "pass",
                "notes_sources": "pass",
                "export_consistency": "pass",
            },
        })
    path.write_text(json.dumps({"slides": slides}, indent=2), encoding="utf-8")
    return path


class TestAcademicTemplateAdapter(unittest.TestCase):
    def test_01_init_result_preserves_types_and_nondestructive_merge(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            case_p = make_case_json(td / "case.json", "case-alpha")
            res_p = td / "result.json"

            r1 = run_script("inspect_template.py", ["init-result", "--case", str(case_p), "--output", str(res_p)])
            self.assertEqual(r1.returncode, 0, r1.stderr)
            data = json.loads(res_p.read_text(encoding="utf-8"))
            self.assertEqual(data["case_id"], "case-alpha")
            self.assertEqual(data["status"], "partial")
            self.assertEqual(data["slide_count"], 0)
            self.assertEqual(data["previews"], [])

            # Non-destructive update
            data["presentation_pptx"] = "presentation.pptx"
            res_p.write_text(json.dumps(data), encoding="utf-8")
            r2 = run_script("inspect_template.py", ["init-result", "--case", str(case_p), "--output", str(res_p)])
            self.assertEqual(r2.returncode, 0, r2.stderr)
            merged = json.loads(res_p.read_text(encoding="utf-8"))
            self.assertEqual(merged["presentation_pptx"], "presentation.pptx")

    def test_02_template_tokens_and_environment_probe(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            tpl = make_template_pptx(td / "template.pptx")
            tok_p = td / "design_tokens.json"
            env_p = td / "environment_report.json"

            r = run_script(
                "inspect_template.py",
                [
                    "template",
                    "--pptx", str(tpl),
                    "--output", str(tok_p),
                    "--require-aspect", "1.7778",
                    "--probe-env", str(env_p),
                ],
            )
            self.assertEqual(r.returncode, 0, r.stderr)
            tokens = json.loads(tok_p.read_text(encoding="utf-8"))
            self.assertAlmostEqual(tokens["slide_size"]["aspect"], 1.7778, places=3)
            self.assertGreaterEqual(len(tokens["slide_masters"]), 1)
            self.assertIn("ppt/slideLayouts/slideLayout1.xml", tokens["layout_index"])
            # Verify resolved_style & safe_content_bounds exist
            first_layout = tokens["slide_masters"][0]["layouts"][0]
            self.assertIn("safe_content_bounds", first_layout)
            self.assertTrue(any("resolved_style" in ph for ph in first_layout["placeholders"]))

            env = json.loads(env_p.read_text(encoding="utf-8"))
            self.assertIn("tools", env)
            self.assertIn("template_theme_fonts", env)

    def test_03_end_to_end_from_scratch_pipeline_passes_six_dim_audit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            case_p = make_case_json(td / "case.json", "case-e2e-01")
            tpl = make_template_pptx(td / "template.pptx")
            fig = make_synthetic_figure(td / "fig1.png")

            # 1. Init & inspect
            self.assertEqual(
                run_script("inspect_template.py", ["init-result", "--case", str(case_p), "--output", str(out / "result.json")]).returncode,
                0,
            )
            self.assertEqual(
                run_script("inspect_template.py", ["template", "--pptx", str(tpl), "--output", str(out / "design_tokens.json"), "--probe-env", str(out / "environment_report.json")]).returncode,
                0,
            )

            # 2. Plan (3 slides: title, result with figure+body, table comparison)
            plan = {
                "case_id": "case-e2e-01",
                "constraints": {
                    "audience": "domain researchers",
                    "goal": "end-to-end synthetic verification",
                    "slide_count": 3,
                    "total_seconds": 180,
                    "aspect_ratio": 1.7778,
                    "min_title_pt": 24,
                    "min_body_pt": 16,
                    "min_caption_pt": 11,
                    "require_slide_number": True,
                    "footer_text": "Synthetic E2E Verification",
                },
                "slides": [
                    {
                        "slide": 1,
                        "kind": "administrative",
                        "role": "title",
                        "layout": "ppt/slideLayouts/slideLayout1.xml",
                        "title": "Real-Template Academic Deck Adaptation",
                        "subtitle": "Synthetic End-to-End Verification Fixture",
                        "claim": None,
                        "evidence_strength": "not_applicable",
                        "source_locators": [],
                        "body": [],
                        "figures": [],
                        "tables": [],
                        "planned_seconds": 30,
                        "speaker_notes": "Introduce the talk structure and explain why template inheritance matters.",
                        "uncertainty": "None (administrative title slide).",
                    },
                    {
                        "slide": 2,
                        "kind": "substantive",
                        "role": "result",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "title": "Method A cuts measurement error by 42% across cohorts",
                        "claim": "Method A lowers mean error from 18.4% to 10.7% (n=180).",
                        "evidence_strength": "direct",
                        "source_locators": ["paper.pdf p.4 Fig.1"],
                        "body": [
                            "Mean error drops from 18.4% to 10.7% under matched conditions",
                            "Variance narrows consistently across all three validation splits",
                        ],
                        "figures": [
                            {
                                "path": str(fig),
                                "caption": "Fig. 1: Cohort error reduction",
                                "source_locator": "paper.pdf p.4 Fig.1",
                            }
                        ],
                        "tables": [],
                        "planned_seconds": 80,
                        "speaker_notes": "Emphasize the baseline bar before comparing Cohort C variance and moving to the summary table.",
                        "uncertainty": "Cohort C has smaller sample size (n=36).",
                    },
                    {
                        "slide": 3,
                        "kind": "substantive",
                        "role": "comparison",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "title": "Native table confirms runtime stays within budget",
                        "claim": "Mean latency is 12.4 ms vs 29.8 ms for the baseline.",
                        "evidence_strength": "supported",
                        "source_locators": ["paper.pdf p.6 Table 1"],
                        "body": [],
                        "figures": [],
                        "tables": [
                            {
                                "headers": ["Model", "Error (%)", "Latency (ms)"],
                                "rows": [
                                    ["Baseline", "18.4", "29.8"],
                                    ["Method A", "10.7", "12.4"],
                                ],
                                "caption": "Table 1: Accuracy and runtime trade-off",
                                "source_locator": "paper.pdf p.6 Table 1",
                            }
                        ],
                        "planned_seconds": 70,
                        "speaker_notes": "Highlight that accuracy gains do not incur extra inference latency, then conclude.",
                        "uncertainty": "Hardware timings measured on single GPU node.",
                    },
                ],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            # 3. Adapt
            ra = run_script(
                "adapt_deck.py",
                [
                    "--plan", str(plan_p),
                    "--template", str(tpl),
                    "--output-dir", str(out),
                    "--change-reason", "E2E test build",
                ],
            )
            self.assertEqual(ra.returncode, 0, ra.stderr)
            self.assertTrue((out / "presentation.pptx").is_file())
            self.assertTrue((out / "evidence_map.json").is_file())
            self.assertTrue((out / "speaker_notes.md").is_file())
            self.assertTrue((out / "versions" / "change_log.jsonl").is_file())

            # 4. Render with page review
            rev_p = make_review_json(td / "page_review.json", 3)
            rr = run_script(
                "render_preview.py",
                [
                    "--pptx", str(out / "presentation.pptx"),
                    "--output-dir", str(out),
                    "--expected-slides", "3",
                    "--exporter", "auto",
                    "--review", str(rev_p),
                    "--require-reviewed",
                    "--report", str(out / "render_report.json"),
                ],
            )
            self.assertEqual(rr.returncode, 0, rr.stderr)
            self.assertTrue((out / "presentation.pdf").is_file())
            self.assertTrue((out / "previews" / "slide-001.png").is_file())
            self.assertTrue((out / "previews" / "slide-003.png").is_file())
            self.assertTrue((out / "previews" / "contact_sheet.png").is_file())

            # 5. Audit
            au = run_script(
                "audit_delivery.py",
                [
                    "--case", str(case_p),
                    "--output", str(out),
                    "--template", str(tpl),
                    "--expected-slides", "3",
                    "--expected-seconds", "180",
                    "--min-font-pt", "12",
                    "--min-caption-pt", "11",
                    "--min-footer-pt", "9",
                    "--require-reviewed",
                    "--report", str(out / "audit_report.json"),
                ],
            )
            self.assertEqual(au.returncode, 0, au.stdout + "\n" + au.stderr)
            audit_data = json.loads((out / "audit_report.json").read_text(encoding="utf-8"))
            self.assertEqual(audit_data["status"], "pass")
            self.assertEqual(audit_data["error_count"], 0)

    def test_04_starting_deck_migration_preserves_media_notes_and_unique_ids(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            tpl = make_template_pptx(td / "template.pptx", 13.333, 7.5)
            fig = make_synthetic_figure(td / "fig.png")
            start = make_starting_deck(td / "starting_deck.pptx", fig)

            plan = {
                "case_id": "case-mig-01",
                "constraints": {
                    "audience": "committee",
                    "goal": "migrate 4:3 starting deck to 16:9 template",
                    "slide_count": 2,
                    "total_seconds": 120,
                },
                "slides": [
                    {
                        "slide": 1,
                        "kind": "administrative",
                        "role": "title",
                        "layout": "ppt/slideLayouts/slideLayout1.xml",
                        "source_slide": 1,
                        "claim": None,
                        "evidence_strength": "not_applicable",
                        "source_locators": [],
                        "planned_seconds": 40,
                        "speaker_notes": "Planned opening transition.",
                        "uncertainty": "None.",
                    },
                    {
                        "slide": 2,
                        "kind": "substantive",
                        "role": "result",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "source_slide": 2,
                        "claim": "Starting deck result preserved on 16:9 template.",
                        "evidence_strength": "direct",
                        "source_locators": ["starting_deck.pptx slide 2"],
                        "planned_seconds": 80,
                        "speaker_notes": "Planned result explanation.",
                        "uncertainty": "Inherited raster figure editability is limited.",
                    },
                ],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            ra = run_script(
                "adapt_deck.py",
                [
                    "--plan", str(plan_p),
                    "--template", str(tpl),
                    "--starting-deck", str(start),
                    "--output-dir", str(out),
                ],
            )
            self.assertEqual(ra.returncode, 0, ra.stderr)

            # Inspect migrated deck for zero structural errors, preserved image, preserved notes
            ri = run_script(
                "inspect_template.py",
                ["deck", "--pptx", str(out / "presentation.pptx"), "--output", str(out / "migrated_inspect.json")],
            )
            self.assertEqual(ri.returncode, 0, ri.stderr)
            insp = json.loads((out / "migrated_inspect.json").read_text(encoding="utf-8"))
            self.assertEqual(insp["structural_errors"], [])
            self.assertEqual(len(insp["slides"][1]["pictures"]), 1)
            self.assertLessEqual(insp["slides"][1]["pictures"][0]["aspect_distortion"], 0.02)
            self.assertIn("Original result note", insp["slides"][1]["notes_text"])

    def test_05_audit_catches_stretched_image_low_font_and_overlap(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            case_p = make_case_json(td / "case.json", "case-defect-01")
            tpl = make_template_pptx(td / "template.pptx")
            fig = make_synthetic_figure(td / "fig.png", 1200, 600)

            run_script("inspect_template.py", ["init-result", "--case", str(case_p), "--output", str(out / "result.json")])
            # Manually craft a defective PPTX on top of template
            prs = Presentation(str(tpl))
            for sid in list(prs.slides._sldIdLst):
                prs.part.drop_rel(sid.rId)
                prs.slides._sldIdLst.remove(sid)
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "Defective Slide"
            # 1. Stretched picture (2:1 image placed in 1:2 box -> huge distortion)
            s.shapes.add_picture(str(fig), Inches(1.0), Inches(2.0), width=Inches(2.0), height=Inches(4.0))
            # 2. Overlapping textboxes + 8pt font
            tb1 = s.shapes.add_textbox(Inches(4.0), Inches(2.0), Inches(4.0), Inches(2.0))
            r1 = tb1.text_frame.paragraphs[0].add_run()
            r1.text = "Tiny 8pt text"
            r1.font.size = Pt(8)
            tb2 = s.shapes.add_textbox(Inches(4.5), Inches(2.2), Inches(4.0), Inches(2.0))
            r2 = tb2.text_frame.paragraphs[0].add_run()
            r2.text = "Overlapping box"
            r2.font.size = Pt(18)
            s.notes_slide.notes_text_frame.text = "Notes exist."
            prs.save(str(out / "presentation.pptx"))

            au = run_script(
                "audit_delivery.py",
                [
                    "--case", str(case_p),
                    "--output", str(out),
                    "--template", str(tpl),
                    "--expected-slides", "1",
                    "--min-font-pt", "12",
                    "--report", str(out / "audit_report.json"),
                ],
            )
            self.assertEqual(au.returncode, 1)
            report = json.loads((out / "audit_report.json").read_text(encoding="utf-8"))
            dims = {e["dimension"] for e in report["errors"]}
            self.assertIn("figures_data", dims)
            self.assertIn("typography_contrast", dims)
            self.assertIn("bounds_layout", dims)

    def test_06_corrupt_template_fails_honestly(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            bad = td / "corrupt.pptx"
            bad.write_text("not a zip package", encoding="utf-8")
            r = run_script("inspect_template.py", ["template", "--pptx", str(bad), "--output", str(td / "tok.json")])
            self.assertEqual(r.returncode, 2)

    def test_07_cjk_text_fit_enforces_floor_and_reports_overflow(self) -> None:
        sys.path.insert(0, str(SCRIPTS))
        import adapt_deck as ad  # noqa: E402

        long_cjk = [("这是一段非常长的中文科研实验结果描述，用来验证防压缩排版引擎在达到字号下限时不会继续缩小字号。", 0)] * 8
        chosen_pt, over, est_l, cap_l = ad.choose_font_size_with_floor(
            long_cjk,
            box_w_emu=int(4.0 * 914400),
            box_h_emu=int(1.8 * 914400),
            target_pt=18.0,
            floor_pt=16.0,
        )
        self.assertEqual(chosen_pt, 16.0)
        self.assertTrue(over)
        self.assertGreater(est_l, cap_l)

    def test_08_inventory_records_roles_and_hashes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            inputs = td / "input"
            inputs.mkdir()
            make_case_json(inputs / "case.json", "case-inv-01")
            (inputs / "task.md").write_text("# task\nAdapt this paper.", encoding="utf-8")
            make_template_pptx(inputs / "template.pptx")
            make_synthetic_figure(inputs / "fig1.png")
            (inputs / "paper.pdf").write_bytes(b"%PDF-1.7\n% synthetic\n")

            r = run_script(
                "inspect_template.py",
                ["inventory", "--input-dir", str(inputs), "--output", str(td / "source_inventory.json")],
            )
            self.assertEqual(r.returncode, 0, r.stderr)
            data = json.loads((td / "source_inventory.json").read_text(encoding="utf-8"))
            self.assertEqual(data["file_count"], 5)
            by_path = {f["path"]: f for f in data["files"]}
            self.assertEqual(by_path["case.json"]["role"], "case_definition")
            self.assertEqual(by_path["task.md"]["role"], "task_instruction")
            self.assertEqual(by_path["template.pptx"]["role"], "template")
            self.assertEqual(by_path["fig1.png"]["role"], "figure_image")
            self.assertEqual(by_path["paper.pdf"]["role"], "source_pdf")
            self.assertEqual(len(by_path["fig1.png"]["sha256"]), 64)
            self.assertEqual(by_path["paper.pdf"]["parse_hint"]["kind"], "pdf")

    def test_09_review_template_writer_is_schema_exact(self) -> None:
        sys.path.insert(0, str(SCRIPTS))
        import render_preview as rp  # noqa: E402

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "page_review.json"
            rp.write_review_template(out, 3)
            data = json.loads(out.read_text(encoding="utf-8"))
            self.assertEqual([e["slide"] for e in data["slides"]], [1, 2, 3])
            for e in data["slides"]:
                self.assertEqual(e["status"], "unknown")
                self.assertEqual(set(e["checks"]), set(rp.DECK_CHECKS))
            # The template must be loadable by the review validator.
            loaded = rp.load_review(out, 3)
            self.assertEqual(len(loaded), 3)

    def test_10_preserves_inherited_font_size_and_uppercase_pptx_inventory(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            inputs = td / "input"
            inputs.mkdir()
            out = td / "output"
            out.mkdir()
            tpl = make_template_pptx(inputs / "Conference_Template.PPTX")

            # Verify case-insensitive .PPTX detection in inventory
            r_inv = run_script(
                "inspect_template.py",
                ["inventory", "--input-dir", str(inputs), "--output", str(out / "source_inventory.json")],
            )
            self.assertEqual(r_inv.returncode, 0, r_inv.stderr)
            inv = json.loads((out / "source_inventory.json").read_text(encoding="utf-8"))
            self.assertEqual(inv["files"][0]["role"], "template")

            # Adapt a short compliant title & body and verify inherited font size mode
            plan = {
                "case_id": "case-inh-01",
                "constraints": {
                    "audience": "researchers",
                    "goal": "verify font size inheritance preservation",
                    "slide_count": 1,
                    "total_seconds": 60,
                    "min_title_pt": 24,
                    "min_body_pt": 16,
                },
                "slides": [
                    {
                        "slide": 1,
                        "kind": "substantive",
                        "role": "result",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "title": "Short compliant claim title",
                        "claim": "Short compliant claim verified.",
                        "evidence_strength": "direct",
                        "source_locators": ["paper.pdf p.1"],
                        "body": ["Concise bullet one", "Concise bullet two"],
                        "figures": [],
                        "tables": [],
                        "planned_seconds": 60,
                        "speaker_notes": "Explain why inherited template sizing is preserved when compliant.",
                        "uncertainty": "Synthetic test fixture.",
                    }
                ],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            r_ad = run_script(
                "adapt_deck.py",
                ["--plan", str(plan_p), "--template", str(tpl), "--output-dir", str(out)],
            )
            self.assertEqual(r_ad.returncode, 0, r_ad.stderr)
            rep = json.loads((out / "adaptation_report.json").read_text(encoding="utf-8"))
            diags = {d["slot"]: d for d in rep["slides"][0]["fit_diagnostics"]}
            self.assertEqual(diags["title"]["font_size_mode"], "inherited")
            self.assertEqual(diags["body"]["font_size_mode"], "inherited")

            # Confirm inspected PPTX has zero explicit font-size overrides on title/body
            r_dk = run_script(
                "inspect_template.py",
                ["deck", "--pptx", str(out / "presentation.pptx"), "--output", str(out / "deck.json")],
            )
            self.assertEqual(r_dk.returncode, 0, r_dk.stderr)
            deck = json.loads((out / "deck.json").read_text(encoding="utf-8"))
            title_sh = next(s for s in deck["slides"][0]["shapes"] if s.get("placeholder_type") == "title")
            self.assertEqual(title_sh["explicit_font_sizes_pt"], [])
            self.assertGreaterEqual(min(title_sh["resolved_font_sizes_pt"]), 24.0)

    def test_11_mixed_content_unified_columns_and_compact_tables(self) -> None:
        """Regression for F01 (no silent drops), F09 (unified fallback columns), F10 (compact table height)."""
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            tpl = make_template_pptx(td / "template.pptx")
            fig = make_synthetic_figure(td / "fig.png")

            tbl_a = {"headers": ["Metric", "Value"], "rows": [["Acc", "92.1%"], ["F1", "0.91"]], "caption": "Table A"}
            tbl_b = {"headers": ["Split", "N"], "rows": [["Train", "120"], ["Test", "60"]], "caption": "Table B"}

            plan = {
                "case_id": "case-f01-f09-f10",
                "constraints": {
                    "audience": "researchers",
                    "goal": "verify mixed content accounting and column/table layout",
                    "slide_count": 3,
                    "total_seconds": 180,
                },
                "slides": [
                    {
                        "slide": 1,
                        "kind": "substantive",
                        "role": "comparison",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",  # single body placeholder!
                        "title": "Two columns plus figure on single-body layout",
                        "claim": "Both columns and figure are placed without dropping.",
                        "evidence_strength": "direct",
                        "source_locators": ["paper.pdf p.2 Fig.1"],
                        "columns": [
                            {"heading": "Left Method", "bullets": ["Fast convergence", "Low memory"]},
                            {"heading": "Right Method", "bullets": ["Higher variance", "Longer runtime"]},
                        ],
                        "figures": [{"path": str(fig), "caption": "Fig. 1", "source_locator": "paper.pdf p.2 Fig.1"}],
                        "tables": [],
                        "planned_seconds": 60,
                        "speaker_notes": "Compare left and right columns then reference Fig. 1 below.",
                        "uncertainty": "Synthetic fixture.",
                    },
                    {
                        "slide": 2,
                        "kind": "substantive",
                        "role": "result",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "title": "Body plus figure plus table all placed",
                        "claim": "Both figure and table survive alongside body bullets.",
                        "evidence_strength": "direct",
                        "source_locators": ["paper.pdf p.3"],
                        "body": ["**Key finding:** error drops 42%"],
                        "figures": [{"path": str(fig), "caption": "Fig. 2", "source_locator": "paper.pdf p.3"}],
                        "tables": [tbl_a],
                        "planned_seconds": 60,
                        "speaker_notes": "Discuss figure and table together.",
                        "uncertainty": "Synthetic fixture.",
                    },
                    {
                        "slide": 3,
                        "kind": "substantive",
                        "role": "comparison",
                        "layout": "ppt/slideLayouts/slideLayout2.xml",
                        "title": "Two native tables placed side by side",
                        "claim": "Both Table A and Table B are preserved with compact height.",
                        "evidence_strength": "direct",
                        "source_locators": ["paper.pdf p.4"],
                        "body": [],
                        "figures": [],
                        "tables": [tbl_a, tbl_b],
                        "planned_seconds": 60,
                        "speaker_notes": "Walk through both tables.",
                        "uncertainty": "Synthetic fixture.",
                    },
                ],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            r = run_script("adapt_deck.py", ["--plan", str(plan_p), "--template", str(tpl), "--output-dir", str(out)])
            self.assertEqual(r.returncode, 0, r.stderr)
            rep = json.loads((out / "adaptation_report.json").read_text(encoding="utf-8"))
            # F01: exact counts placed on every slide
            self.assertEqual(len(rep["slides"][0]["figures"]), 1)
            self.assertEqual(len(rep["slides"][1]["figures"]), 1)
            self.assertEqual(len(rep["slides"][1]["tables"]), 1)
            self.assertEqual(len(rep["slides"][2]["tables"]), 2)
            # F09: both columns unified to exact same font size
            c_diags = [d for d in rep["slides"][0]["fit_diagnostics"] if d["slot"].startswith("column_")]
            self.assertEqual(len(c_diags), 2)
            self.assertEqual(c_diags[0]["chosen_pt"], c_diags[1]["chosen_pt"])
            # F10: compact 3-row table is NOT stretched to full 5.3in slide height
            self.assertLess(rep["slides"][2]["tables"][0]["table_height_in"], 2.5)

    def test_12_connector_and_placeholder_hyperlink_remapping(self) -> None:
        """Regression for F03 (slide-wide connector ID remapping) and F04 (placeholder hyperlink remapping)."""
        import zipfile
        from xml.etree import ElementTree as ET
        from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            tpl = make_template_pptx(td / "template.pptx")

            # Build starting deck with body hyperlink + 2 rectangles connected by a connector
            src_p = td / "starting.pptx"
            prs = Presentation()
            prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "Diagram & Link Slide"
            run = s.placeholders[1].text_frame.paragraphs[0].add_run()
            run.text = "External Source"
            run.hyperlink.address = "https://example.org/paper-source"
            r1 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(4.0), Inches(2.0), Inches(1.0))
            r2 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.0), Inches(4.0), Inches(2.0), Inches(1.0))
            cxn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(3.0), Inches(4.5), Inches(5.0), Inches(4.5))
            cxn.begin_connect(r1, 3)
            cxn.end_connect(r2, 1)
            s.notes_slide.notes_text_frame.text = "Original diagram notes."
            prs.save(str(src_p))

            plan = {
                "case_id": "case-f03-f04",
                "constraints": {"audience": "researchers", "goal": "preserve links and connectors", "slide_count": 1, "total_seconds": 60},
                "slides": [{
                    "slide": 1, "kind": "substantive", "role": "method",
                    "layout": "ppt/slideLayouts/slideLayout2.xml", "source_slide": 1,
                    "claim": "Diagram links and hyperlinks remain valid.", "evidence_strength": "direct",
                    "source_locators": ["starting.pptx slide 1"], "planned_seconds": 60,
                    "speaker_notes": "Verify connector and hyperlink.", "uncertainty": "Synthetic.",
                }],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            r = run_script("adapt_deck.py", ["--plan", str(plan_p), "--template", str(tpl), "--starting-deck", str(src_p), "--output-dir", str(out)])
            self.assertEqual(r.returncode, 0, r.stderr)

            # Inspect output slide XML & rels directly
            with zipfile.ZipFile(out / "presentation.pptx", "r") as zf:
                s_root = ET.fromstring(zf.read("ppt/slides/slide1.xml"))
                rels_root = ET.fromstring(zf.read("ppt/slides/_rels/slide1.xml.rels"))
                rels_map = {el.get("Id"): (el.get("Target"), el.get("TargetMode")) for el in rels_root}
                ns = {
                    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
                    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
                    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                }
                # F04: hlinkClick r:id must resolve to https://example.org/paper-source
                hlinks = s_root.findall(".//a:hlinkClick", ns)
                self.assertEqual(len(hlinks), 1)
                rid = hlinks[0].get(f"{{{ns['r']}}}id")
                self.assertEqual(rels_map[rid], ("https://example.org/paper-source", "External"))

                # F03: connector stCxn/endCxn must point to the cloned rectangles, NOT placeholders
                rect_ids = {
                    sp.find("p:nvSpPr/p:cNvPr", ns).get("id")
                    for sp in s_root.findall(".//p:sp", ns)
                    if sp.find("p:nvSpPr/p:nvPr/p:ph", ns) is None
                }
                st_id = s_root.find(".//a:stCxn", ns).get("id")
                end_id = s_root.find(".//a:endCxn", ns).get("id")
                self.assertIn(st_id, rect_ids)
                self.assertIn(end_id, rect_ids)
                self.assertNotEqual(st_id, end_id)

    def test_13_audit_catches_overflow_layout_tampering_contract_and_python_draft(self) -> None:
        """Regression for F05 (python draft unknown), F06 (strict contract), F07 (overflow gate), F08 (layout hash)."""
        import zipfile

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            case_p = make_case_json(td / "case.json", "case-f05-f08")
            tpl = make_template_pptx(td / "template.pptx")

            run_script("inspect_template.py", ["init-result", "--case", str(case_p), "--output", str(out / "result.json")])
            # Intentionally trigger overflow_at_floor with huge body
            plan = {
                "case_id": "case-f05-f08",
                "constraints": {"audience": "r", "goal": "g", "slide_count": 1, "total_seconds": 60, "min_body_pt": 16},
                "slides": [{
                    "slide": 1, "kind": "substantive", "role": "result",
                    "layout": "ppt/slideLayouts/slideLayout2.xml", "title": "Overflow Test",
                    "claim": "Test overflow detection.", "evidence_strength": "direct",
                    "source_locators": ["p.1"],
                    "body": ["Very long repeated academic sentence to force overflow beyond container height."] * 35,
                    "planned_seconds": 60, "speaker_notes": "Distinct spoken commentary.", "uncertainty": "Synthetic.",
                }],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")
            run_script("adapt_deck.py", ["--plan", str(plan_p), "--template", str(tpl), "--output-dir", str(out)])

            # F05: Python renderer must NOT mark export_consistency=pass when unreviewed
            run_script("render_preview.py", ["--pptx", str(out / "presentation.pptx"), "--output-dir", str(out), "--expected-slides", "1", "--exporter", "python"])
            rr = json.loads((out / "render_report.json").read_text(encoding="utf-8"))
            self.assertEqual(rr["fidelity"], "limited_draft_only")
            self.assertEqual(rr["slides"][0]["checks"]["export_consistency"], "unknown")

            # F06: corrupt result.json types & missing paths
            bad_res = json.loads((out / "result.json").read_text(encoding="utf-8"))
            bad_res["slide_count"] = "not-an-int"
            bad_res["presentation_pdf"] = "nonexistent.pdf"
            (out / "result.json").write_text(json.dumps(bad_res), encoding="utf-8")

            # F08: tamper slideLayout2.xml inside presentation.pptx (keep theme unchanged!)
            tampered = td / "tampered.pptx"
            with zipfile.ZipFile(out / "presentation.pptx", "r") as zin, zipfile.ZipFile(tampered, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "ppt/slideLayouts/slideLayout2.xml":
                        data = data.replace(b'name="Title and Content"', b'name="Tampered Layout"')
                    zout.writestr(item, data)
            tampered.replace(out / "presentation.pptx")

            au = run_script(
                "audit_delivery.py",
                [
                    "--case", str(case_p), "--output", str(out), "--template", str(tpl),
                    "--expected-slides", "1", "--expected-seconds", "60", "--final-contract",
                    "--require-office-render", "--report", str(out / "audit_report.json"),
                ],
            )
            self.assertEqual(au.returncode, 1)
            msgs = " | ".join(e["message"] for e in json.loads((out / "audit_report.json").read_text(encoding="utf-8"))["errors"])
            self.assertIn("overflows even at font floor", msgs)
            self.assertIn("layout XML", msgs)
            self.assertIn("slide_count", msgs)
            self.assertIn("nonexistent.pdf", msgs)
            self.assertIn("Office/LibreOffice render required", msgs)


    def test_14_deck_wide_title_and_body_size_harmonisation(self) -> None:
        """Regression: per-slide fitting used to leave 29/34/38/44pt titles in one deck."""
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            case_p = make_case_json(td / "case.json", "case-unify-01")
            tpl = make_template_pptx(td / "template.pptx")

            def slide_spec(n: int, title: str, bullets: list[str], secs: int) -> dict:
                return {
                    "slide": n, "kind": "substantive",
                    "role": "result" if n else "method",
                    "layout": "ppt/slideLayouts/slideLayout2.xml",
                    "title": title, "claim": title,
                    "evidence_strength": "supported",
                    "source_locators": ["paper.pdf p.1 Fig.1"],
                    "body": bullets, "figures": [], "tables": [],
                    "planned_seconds": secs,
                    "speaker_notes": f"Spoken value for slide {n}: explain the transition and the caveat.",
                    "uncertainty": "Synthetic fixture.",
                }

            plan = {
                "case_id": "case-unify-01",
                "constraints": {
                    "audience": "researchers", "goal": "unification regression",
                    "slide_count": 3, "total_seconds": 180, "aspect_ratio": 1.7778,
                    "min_title_pt": 24, "min_body_pt": 16, "min_caption_pt": 11,
                    "require_slide_number": True, "footer_text": "Unify Regression",
                },
                "slides": [
                    slide_spec(1, "短标题", ["短要点一", "短要点二"], 60),
                    slide_spec(2, "一个明显更长、需要折行两排的结论式标题用于触发统一下调",
                               ["误差下降 42%，三个队列方向一致，无子组反转，这一条会折行",
                                "下降主要集中在训练早期（第 0–2 轮），后期收益有限，这一条也会折行",
                                "收敛后的波动幅度同步收窄，但队列 C 置信区间明显更宽，这一条同样折行"], 60),
                    slide_spec(3, "中等长度标题", ["短要点一", "短要点二", "短要点三"], 60),
                ],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            ra = run_script("adapt_deck.py", [
                "--plan", str(plan_p), "--template", str(tpl),
                "--output-dir", str(out), "--change-reason", "Unification regression",
            ])
            self.assertEqual(ra.returncode, 0, ra.stderr)

            from pptx import Presentation as _P
            prs = _P(str(out / "presentation.pptx"))
            title_sizes, body_sizes = [], []
            for s in prs.slides:
                for sh in s.shapes:
                    if not getattr(sh, "has_text_frame", False) or not sh.text_frame.text.strip():
                        continue
                    sizes = {r.font.size.pt if r.font.size else "inherited"
                             for pa in sh.text_frame.paragraphs for r in pa.runs}
                    if sh.is_placeholder and sh.name.startswith("Title"):
                        title_sizes.extend(sizes)
                    elif sh.is_placeholder and sh.name.startswith("Content"):
                        body_sizes.extend(sizes)
            self.assertEqual(len(set(title_sizes)), 1, f"titles not unified: {title_sizes}")
            self.assertEqual(len(set(body_sizes)), 1, f"body sizes not unified: {body_sizes}")

            numeric_titles = [v for v in set(title_sizes) if isinstance(v, float)]
            numeric_bodies = [v for v in set(body_sizes) if isinstance(v, float)]
            if numeric_titles:
                self.assertGreaterEqual(min(numeric_titles), 24)
            if numeric_bodies:
                self.assertGreaterEqual(min(numeric_bodies), 16)

            report = json.loads((out / "adaptation_report.json").read_text(encoding="utf-8"))
            modes = [fd.get("font_size_mode") for s in report["slides"] for fd in s["fit_diagnostics"]]
            self.assertIn("explicit_deck_unified", modes)

    def test_15_cjk_body_fit_is_pessimistic_enough_to_clear_the_footer(self) -> None:
        """Regression: CJK line pitch + bullet gutter were under-estimated, so a full bullet block
        rendered straight through the footer band while the report still claimed overflow_at_floor=false."""
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            out = td / "output"
            out.mkdir()
            case_p = make_case_json(td / "case.json", "case-cjk-01")
            tpl = make_template_pptx(td / "template.pptx")
            fig = make_synthetic_figure(td / "fig.png")

            bullets = [
                "误差下降 42%，三个队列方向一致，无子组反转",
                "下降主要集中在训练早期（第 0–2 轮），后期收益有限",
                "收敛后的波动幅度同步收窄，但队列 C 置信区间明显更宽",
            ]
            plan = {
                "case_id": "case-cjk-01",
                "constraints": {
                    "audience": "研究人员", "goal": "CJK 溢出回归",
                    "slide_count": 1, "total_seconds": 90, "aspect_ratio": 1.7778,
                    "min_title_pt": 24, "min_body_pt": 16, "min_caption_pt": 11,
                    "require_slide_number": True, "footer_text": "CJK Overflow Regression",
                },
                "slides": [{
                    "slide": 1, "kind": "substantive", "role": "result",
                    "layout": "ppt/slideLayouts/slideLayout2.xml",
                    "title": "校正后相对误差由 18.4% 降至 10.7%",
                    "claim": "相对误差由 18.4% 降至 10.7%。",
                    "evidence_strength": "direct",
                    "source_locators": ["paper.pdf p.4 Fig.1"],
                    "body": bullets,
                    "figures": [{"path": str(fig), "caption": "Fig. 1：误差曲线", "source_locator": "paper.pdf p.4 Fig.1"}],
                    "tables": [],
                    "planned_seconds": 90,
                    "speaker_notes": "逐条解释三条要点，并强调最后一条的置信区间差异。",
                    "uncertainty": "合成夹具。",
                }],
            }
            plan_p = out / "deck_plan.json"
            plan_p.write_text(json.dumps(plan, indent=2, ensure_ascii=False), encoding="utf-8")

            ra = run_script("adapt_deck.py", [
                "--plan", str(plan_p), "--template", str(tpl),
                "--output-dir", str(out), "--change-reason", "CJK overflow regression",
            ])
            self.assertEqual(ra.returncode, 0, ra.stderr)
            report = json.loads((out / "adaptation_report.json").read_text(encoding="utf-8"))
            body_diag = [fd for fd in report["slides"][0]["fit_diagnostics"] if fd["slot"] == "body"][0]
            self.assertFalse(body_diag["overflow_at_floor"])
            self.assertLessEqual(body_diag["est_lines"], body_diag["cap_lines"])
            self.assertGreaterEqual(body_diag["chosen_pt"], 16)

            # The planned text height must stay inside the placeholder, i.e. above the footer band.
            from pptx import Presentation as _P
            prs = _P(str(out / "presentation.pptx"))
            body_shape = [sh for sh in prs.slides[0].shapes
                          if sh.is_placeholder and sh.name.startswith("Content")][0]
            footer_top = min(
                (sh.top for sh in prs.slides[0].shapes if sh.name == "Footer"),
                default=prs.slide_height,
            )
            self.assertLessEqual(body_shape.top + body_shape.height, footer_top)


if __name__ == "__main__":
    unittest.main()
