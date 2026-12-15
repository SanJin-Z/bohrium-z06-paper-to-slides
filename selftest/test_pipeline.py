#!/usr/bin/env python3
"""Automated self-test suite for bohrium/z06-paper-to-slides.

Constructs synthetic PDFs (normal + encrypted), a multi-layout PPTX template with
OOXML theme colors and footers, and contract cases inside TemporaryDirectory() so
zero binary files are created inside the Skill package.
"""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

import fitz
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from common_utils import read_json, write_json  # noqa: E402
from contract_finalizer import audit_result_against_case, merge_auto_discovered_artifacts, scaffold_from_contract  # noqa: E402
from deck_builder import build_deck  # noqa: E402
from paper_miner import cmd_crop, cmd_mine  # noqa: E402
from slide_auditor import audit_deck, render_deck  # noqa: E402
from template_inspector import inspect_template  # noqa: E402


def make_synthetic_plot_png(out_path: Path) -> None:
    img = Image.new("RGB", (640, 380), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle([50, 30, 600, 330], outline=(40, 40, 40), width=2)
    d.rectangle([110, 170, 190, 330], fill=(70, 130, 180))
    d.rectangle([280, 110, 360, 330], fill=(46, 139, 87))
    d.rectangle([450, 70, 530, 330], fill=(220, 90, 60))
    d.text((220, 345), "Synthetic Accuracy Plot (%)", fill=(20, 20, 20))
    img.save(out_path)


def make_synthetic_pdf(pdf_path: Path, plot_png: Path) -> None:
    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((55, 70), "1. Introduction", fontsize=15)
    p1.insert_text(
        (55, 100),
        "Standard models take 142.0 ms/query on 4096 tokens, violating the 50 ms budget.\n"
        "We propose SparseGate-X, achieving 91.4% accuracy with 38.2 ms latency (Fig. 1, Table 1).",
        fontsize=11,
    )
    p1.insert_text((55, 175), "2. Results", fontsize=15)
    p1.insert_image(fitz.Rect(70, 205, 490, 445), filename=str(plot_png))
    p1.insert_text(
        (70, 462),
        "Figure 1: Accuracy comparison showing SparseGate-X reaches 91.4% vs 86.0% baseline.",
        fontsize=10,
    )
    p1.insert_text(
        (70, 515),
        "Table 1: Benchmark latency and F1 scores across 3 random seeds (SD = 0.3%).\n"
        "Baseline: 142.0 ms, 86.0%. SparseGate-X: 38.2 ms, 91.4%.",
        fontsize=10,
    )

    p2 = doc.new_page(width=595, height=842)
    p2.insert_text((55, 70), "3. Limitations and Conclusion", fontsize=15)
    p2.insert_text(
        (55, 105),
        "Tested on English abstracts only; dense legal documents drop 1.8% F1.\n"
        "中文摘要测试：本方法在长文档检索任务中将延迟降低至 38.2 ms。",
        fontsize=11,
    )
    doc.save(pdf_path)


def make_encrypted_pdf(pdf_path: Path) -> None:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((60, 80), "Secret confidential draft")
    perm = int(fitz.PDF_PERM_ACCESSIBILITY)
    doc.save(pdf_path, encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="owner123", user_pw="user123", permissions=perm)


def make_template_pptx(tpl_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    # Add two sample slides that must be cleaned in create mode
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "Template Sample Cover"
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Template Sample Body"
    prs.save(tpl_path)


class PaperToSlidesSelftest(unittest.TestCase):
    def test_01_miner_crop_and_encrypted(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inp = root / "input"
            work = root / "work"
            inp.mkdir()
            plot = root / "plot.png"
            make_synthetic_plot_png(plot)
            pdf = inp / "paper.pdf"
            make_synthetic_pdf(pdf, plot)
            enc_pdf = inp / "locked.pdf"
            make_encrypted_pdf(enc_pdf)

            write_json(
                inp / "case.json",
                {
                    "case_id": "unit-case-01",
                    "duration_minutes": 8,
                    "slide_count": 5,
                    "audience": "ML researchers",
                    "output_contract": {
                        "type": "object",
                        "required": ["case_id", "status", "editable_deck", "evidence_map"],
                        "properties": {
                            "case_id": {"type": "string"},
                            "status": {"type": "string"},
                            "editable_deck": {"type": "string"},
                            "evidence_map": {"type": "string"},
                        },
                    },
                },
            )
            (inp / "task.md").write_text("Convert paper.pdf into a 5-slide 8-minute talk.", encoding="utf-8")

            import argparse

            rc = cmd_mine(argparse.Namespace(input=str(inp), work=str(work), dpi=150, max_pages=20))
            self.assertEqual(rc, 0)
            p_index = read_json(work / "paper_index.json")
            papers = {p["file"]: p for p in p_index["papers"]}
            self.assertEqual(papers["paper.pdf"]["status"], "ok")
            self.assertEqual(papers["locked.pdf"]["status"], "encrypted")
            self.assertGreaterEqual(len(papers["paper.pdf"]["captions"]), 2)
            self.assertGreaterEqual(len(papers["paper.pdf"]["extracted_figures"]), 1)
            self.assertIn("91.4", papers["paper.pdf"]["numbers_index"])
            self.assertTrue((work / "paper_digest.md").is_file())
            self.assertTrue(list((work / "page_grids").glob("*.png")))

            # Test explicit normalized crop
            manual_crop = work / "manual_crop.png"
            rc_crop = cmd_crop(
                argparse.Namespace(
                    pdf=str(pdf),
                    page=1,
                    bbox="0.1,0.23,0.85,0.54",
                    normalized=True,
                    trim=True,
                    dpi=180,
                    out=str(manual_crop),
                )
            )
            self.assertEqual(rc_crop, 0)
            self.assertTrue(manual_crop.is_file())

    def test_02_inspector_builder_edit_and_auditor(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inp = root / "input"
            work = root / "work"
            out = root / "output"
            inp.mkdir()
            work.mkdir()
            plot = inp / "fig1.png"
            make_synthetic_plot_png(plot)
            pdf = inp / "paper.pdf"
            make_synthetic_pdf(pdf, plot)
            tpl = inp / "template.pptx"
            make_template_pptx(tpl)

            import argparse

            cmd_mine(argparse.Namespace(input=str(inp), work=str(work), dpi=150, max_pages=20))
            tpl_rep = inspect_template(tpl)
            self.assertEqual(tpl_rep["existing_slides_count"], 2)
            self.assertIn("cover", tpl_rep["role_recommendations"])
            self.assertIn("content", tpl_rep["role_recommendations"])

            plan = {
                "case_id": "unit-case-02",
                "mode": "create",
                "duration_minutes": 8,
                "slide_count": 5,
                "body_font_size": 15,
                "footer": "Unit Test Seminar",
                "slides": [
                    {
                        "layout": 0,
                        "role": "cover",
                        "title": "SparseGate-X Cuts Reranking Latency to 38.2 ms",
                        "subtitle": "Unit Test Authors | 8-Minute Seminar",
                        "time_seconds": 35,
                        "notes": {
                            "spoken_opening": "Welcome to this concise walk-through of SparseGate-X.",
                            "transition": "First let us examine the latency bottleneck.",
                        },
                    },
                    {
                        "layout": 1,
                        "role": "problem",
                        "title": "Baseline cross-attention takes 142.0 ms on 4096 tokens",
                        "metrics": [
                            {"value": "142.0 ms", "label": "Baseline Latency", "unit_or_context": "4096 tokens"},
                            {"value": "50 ms", "label": "Budget", "unit_or_context": "Target SLA"},
                        ],
                        "bullets": [
                            "**Latency gap**: Baseline exceeds the 50 ms budget by nearly 3x.",
                            "**中文兼容**: 本方法在长文档检索任务中将延迟降低至 38.2 ms。",
                        ],
                        "evidence": [{"file": "paper.pdf", "locator": "p. 1, Sec. 1", "figure_or_table": "Sec. 1", "evidence_type": "experimental_data", "attribution": "this_paper"}],
                        "time_seconds": 95,
                        "notes": {
                            "spoken_opening": "Why does standard cross-attention stall on full articles?",
                            "key_emphasis": "Quadratic scaling dominates once token length hits 4096.",
                            "transition": "Next, look at how SparseGate-X improves accuracy and speed.",
                        },
                    },
                    {
                        "layout": 1,
                        "role": "results",
                        "title": "SparseGate-X reaches 91.4% accuracy at 38.2 ms latency",
                        "bullets": [
                            "**Accuracy lift**: Gains +5.4 points over 86.0% baseline (Fig. 1).",
                            "**3.7x faster**: Drops inference time from 142.0 ms to 38.2 ms.",
                        ],
                        "figures": [
                            {
                                "path": "fig1.png",
                                "source_ref": "Fig. 1 (p. 1)",
                                "caption": "Fig. 1: Accuracy comparison (86.0% baseline vs 91.4% SparseGate-X).",
                                "evidence_type": "experimental_data",
                                "attribution": "this_paper",
                            }
                        ],
                        "evidence": [{"file": "paper.pdf", "locator": "p. 1, Fig. 1", "figure_or_table": "Fig. 1", "evidence_type": "experimental_data", "attribution": "this_paper"}],
                        "time_seconds": 120,
                        "notes": {
                            "spoken_opening": "Figure 1 plots accuracy across the competing configurations.",
                            "key_emphasis": "Notice the orange bar reaches 91.4% while trimming runtime below 40 ms.",
                            "qa_backup": "Three seeds yielded SD = 0.3% per Table 1.",
                        },
                    },
                    {
                        "layout": 1,
                        "role": "method",
                        "title": "Table 1 confirms consistent speed-accuracy gains across 3 seeds",
                        "table": {
                            "headers": ["Method", "Latency (ms)", "Accuracy (%)"],
                            "rows": [["Baseline", "142.0", "86.0%"], ["SparseGate-X", "38.2", "91.4%"]],
                            "highlight_rows": [1],
                            "caption": "Table 1: Mean over 3 random seeds (SD = 0.3%).",
                            "source_ref": "Table 1",
                        },
                        "callout": "Key takeaway: 91.4% accuracy with 38.2 ms latency fits real-time serving.",
                        "evidence": [{"file": "paper.pdf", "locator": "p. 1, Table 1", "figure_or_table": "Table 1", "evidence_type": "experimental_data", "attribution": "this_paper"}],
                        "time_seconds": 110,
                        "notes": {
                            "spoken_opening": "Summarizing the numbers from Table 1 side by side.",
                            "limitations_and_conditions": "Reported variance is SD = 0.3% across three seeds.",
                            "transition": "Before finishing, let us check where the approach fails.",
                        },
                    },
                    {
                        "layout": 3,
                        "role": "limitations",
                        "title": "Scope boundaries and concluding summary",
                        "columns": [
                            {"heading": "Limitations", "bullets": ["**Language scope**: Tested on English abstracts only.", "**Dense legal drop**: Accuracy drops 1.8% on dense legal texts."]},
                            {"heading": "Conclusion", "bullets": ["**Meets SLA**: 38.2 ms stays under 50 ms.", "**Next step**: Adaptive per-document gating ratio."]},
                        ],
                        "evidence": [{"file": "paper.pdf", "locator": "p. 2, Sec. 3", "figure_or_table": "Sec. 3", "evidence_type": "experimental_data", "attribution": "this_paper"}],
                        "time_seconds": 90,
                        "notes": {
                            "spoken_opening": "To wrap up, here are the explicit boundary conditions from Section 3.",
                            "transition": "Thank you for listening; questions are welcome.",
                        },
                    },
                ],
            }

            manifest = build_deck(plan, tpl, out, source_root=inp)
            self.assertEqual(manifest["slide_count"], 5)
            deck_path = Path(manifest["deck_path"])
            self.assertTrue(deck_path.is_file())
            self.assertTrue((out / "evidence_map.json").is_file())
            self.assertTrue((out / "change_log.json").is_file())
            self.assertTrue((out / "speaker_notes.md").is_file())

            # Run render (handles missing libreoffice gracefully as partial on macOS, or full if installed)
            rr = render_deck(deck_path, out)
            self.assertIn(rr["status"], {"completed", "completed_with_warnings", "partial"})

            # Audit clean deck -> 0 errors!
            audit_rep = audit_deck(
                plan,
                deck_path,
                out / "audit_report.json",
                source_root=inp,
                paper_index_path=work / "paper_index.json",
                render_report_path=out / "render_report.json",
            )
            self.assertEqual(audit_rep["errors"], [], f"Unexpected audit errors: {audit_rep['errors']}")

            # Test mode="edit" on the produced deck
            edit_plan = {
                "case_id": "unit-case-02",
                "mode": "edit",
                "duration_minutes": 8,
                "slide_count": 5,
                "slides": [
                    {
                        "index": 1,
                        "role": "problem",
                        "title": "Updated Title: Baseline Violates 50 ms SLA (142.0 ms)",
                        "bullets": ["**Updated bullet**: Baseline latency is 142.0 ms at 4096 tokens."],
                        "evidence": [{"file": "paper.pdf", "locator": "p. 1, Sec. 1", "figure_or_table": "Sec. 1", "evidence_type": "experimental_data", "attribution": "this_paper"}],
                        "time_seconds": 90,
                        "notes": {"spoken_opening": "Revised opening explanation for slide 2."},
                        "changes": ["Tightened slide 2 headline and bullet"],
                    }
                ],
            }
            edit_out = root / "edit_output"
            edit_man = build_deck(edit_plan, deck_path, edit_out, source_root=inp)
            self.assertEqual(edit_man["slide_count"], 5)
            prs_edited = Presentation(edit_man["deck_path"])
            self.assertIn("Updated Title", prs_edited.slides[1].shapes.title.text)

    def test_03_auditor_catches_injected_defects(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inp = root / "input"
            work = root / "work"
            out = root / "bad_output"
            inp.mkdir()
            work.mkdir()
            plot = inp / "fig1.png"
            make_synthetic_plot_png(plot)
            pdf = inp / "paper.pdf"
            make_synthetic_pdf(pdf, plot)
            tpl = inp / "template.pptx"
            make_template_pptx(tpl)

            import argparse

            cmd_mine(argparse.Namespace(input=str(inp), work=str(work), dpi=150, max_pages=20))

            bad_bullets = ["Repeated point alpha bravo charlie delta echo foxtrot." for _ in range(10)]
            bad_plan = {
                "case_id": "bad-case",
                "duration_minutes": 2,
                "slide_count": 3,  # Mismatch with 2 actual slides
                "slides": [
                    {
                        "layout": 1,
                        "role": "results",
                        "title": "Fake Fig. 99 shows 777.7% improvement",
                        "bullets": bad_bullets,
                        "body_box": {"x": 0.5, "y": 1.5, "w": 5.0, "h": 1.5},  # Overflow + overlaps figure below
                        "figures": [
                            {
                                "path": "fig1.png",
                                "box": {"x": 2.0, "y": 1.6, "w": 6.0, "h": 4.0},
                                "source_ref": "",  # Missing source_ref
                            }
                        ],
                        "evidence": [],  # Missing evidence
                        "time_seconds": 200,  # Exceeds 2 min (120s)
                        "notes": "Fake Fig. 99 shows 777.7% improvement\n" + "\n".join(bad_bullets),  # Copy-paste notes
                    },
                    {
                        "layout": 1,
                        "role": "conclusion",
                        "title": "Out of bounds slide",
                        "body_box": {"x": 10.0, "y": 1.5, "w": 5.0, "h": 3.0},  # Exceeds 13.333 in width
                        "bullets": ["Conclusion text"],
                        "evidence": [{"file": "paper.pdf", "locator": "p. 2"}],
                        "time_seconds": 30,
                        "notes": {"spoken_opening": "Brief wrap up."},
                    },
                ],
            }
            man = build_deck(bad_plan, tpl, out, source_root=inp)
            rep = audit_deck(
                bad_plan,
                man["deck_path"],
                out / "audit_bad.json",
                source_root=inp,
                paper_index_path=work / "paper_index.json",
            )
            joined = "\n".join(rep["errors"] + rep["warnings"])
            self.assertIn("Slide count", joined)
            self.assertIn("exceeds budget", joined)
            self.assertIn("exceeds slide bounds", joined)
            self.assertIn("overlapping shapes", joined)
            self.assertIn("text overflow risk", joined)
            self.assertIn("missing page-level evidence", joined)
            self.assertIn("figure missing source_ref", joined)
            self.assertIn("fig 99", joined.lower())
            self.assertIn("777.7%", joined)
            self.assertIn("duplicate visible slide text", joined)

    def test_04_contract_finalizer(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out = root / "output"
            out.mkdir()
            (out / "deck.pptx").write_text("placeholder-pptx-bytes", encoding="utf-8")
            write_json(out / "evidence_map.json", {"slides": []})
            write_json(out / "audit_report.json", {"errors": [], "warnings": []})
            write_json(out / "render_report.json", {"status": "partial", "errors": ["libreoffice missing"]})

            case_data = {
                "case_id": "contract-case-01",
                "output_contract": {
                    "type": "object",
                    "required": ["case_id", "status", "editable_deck", "evidence_map", "visual_inspection"],
                    "properties": {
                        "case_id": {"type": "string"},
                        "status": {"type": "string", "enum": ["completed", "completed_with_warnings", "partial", "failed"]},
                        "editable_deck": {"type": "string"},
                        "evidence_map": {"type": "string"},
                        "visual_inspection": {"type": "object"},
                    },
                },
            }
            scaffold = scaffold_from_contract(case_data["output_contract"])
            self.assertEqual(scaffold["editable_deck"], "<REQUIRED:string>")

            # Incomplete draft with unresolved placeholder must fail audit
            bad_res = merge_auto_discovered_artifacts({"case_id": "contract-case-01", "visual_inspection": "<REQUIRED:object>"}, out)
            bad_audit = audit_result_against_case(case_data, bad_res, out)
            self.assertEqual(bad_audit["status"], "failed")

            # Clean draft must pass
            good_res = merge_auto_discovered_artifacts(
                {
                    "case_id": "contract-case-01",
                    "visual_inspection": {"status": "not_performed", "reason": "libreoffice unavailable locally"},
                },
                out,
            )
            good_audit = audit_result_against_case(case_data, good_res, out)
            self.assertEqual(good_audit["errors"], [])

    def test_05_package_compliance_and_limits(self) -> None:
        forbidden_exts = {".pdf", ".pptx", ".docx", ".doc", ".png", ".jpg", ".jpeg", ".gif", ".zip", ".pyc", ".pyo"}
        files = []
        total_bytes = 0
        for p in SKILL_ROOT.rglob("*"):
            self.assertFalse(p.is_symlink(), f"Symlink forbidden: {p}")
            if p.is_dir():
                self.assertNotEqual(p.name, "__pycache__", "__pycache__ must not exist in skill directory")
                continue
            self.assertNotIn(p.suffix.lower(), forbidden_exts, f"Binary/cache file forbidden in skill dir: {p}")
            self.assertNotEqual(p.name, ".DS_Store", ".DS_Store must not exist")
            size = p.stat().st_size
            self.assertLessEqual(size, 500 * 1024, f"File exceeds 500KB: {p}")
            total_bytes += size
            # Must decode strictly as UTF-8
            txt = p.read_text(encoding="utf-8")
            self.assertNotIn("BOHRIUM_" + "API", txt)
            self.assertNotIn("sk-" + "proj", txt)
            files.append(p)

        self.assertLessEqual(len(files), 50, f"Too many files ({len(files)} > 50)")
        self.assertLessEqual(total_bytes, 2 * 1024 * 1024, "Total size exceeds 2MB")
        skill_md = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(skill_md.startswith("---\n"))
        self.assertIn("name: paper-to-academic-slides", skill_md)
        sub_md = (SKILL_ROOT / "SUBMISSION.md").read_text(encoding="utf-8")
        for heading in ("好任务", "好作品", "好效果"):
            self.assertIn(heading, sub_md)
        self.assertTrue((SKILL_ROOT / "GITHUB_URL.txt").is_file())


if __name__ == "__main__":
    unittest.main(verbosity=2)
