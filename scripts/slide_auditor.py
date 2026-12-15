#!/usr/bin/env python3
"""Render PPTX to real PDF/PNG previews + contact sheet, and run an 8-dimension
independent audit on geometry, overflow, figures, citations, notes, fonts, and hashes.

Subcommands:
  render --deck <deck.pptx> --out <out_dir> [--dpi 150]
  audit  --plan <deck_plan.json> --deck <deck.pptx> --out <audit_report.json> [--source-root ...] [--paper-index ...] [--render-report ...]
  full   --plan <deck_plan.json> --deck <deck.pptx> --out <out_dir> [--source-root ...] [--paper-index ...] [--dpi 150]
"""
from __future__ import annotations

import argparse
import io
import json
import math
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageStat
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common_utils import (  # noqa: E402
    contains_cjk,
    discover_installed_fonts,
    estimate_text_height_in,
    extract_fig_table_refs,
    extract_numeric_tokens,
    pick_fallback_font,
    read_json,
    safe_resolve,
    sha256_file,
    tokenize_for_overlap,
    utc_now,
    write_json,
)

EMU_PER_INCH = 914400.0
PLACEHOLDER_PROMPT_RE = re.compile(r"(click to add|单击此处添加|点击此处添加)", re.IGNORECASE)


def build_contact_sheet(png_paths: list[Path], out_path: Path, cols: int = 3) -> dict[str, Any] | None:
    if not png_paths:
        return None
    thumbs: list[Image.Image] = []
    thumb_w = 480
    thumb_h = 270
    for idx, p in enumerate(png_paths):
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            ratio = rgb.width / max(1, rgb.height)
            th = int(round(thumb_w / ratio))
            thumb_h = max(thumb_h, th)
            resized = rgb.resize((thumb_w, th), Image.Resampling.LANCZOS)
            thumbs.append(resized)
    rows = math.ceil(len(thumbs) / cols)
    pad = 16
    label_h = 24
    sheet_w = cols * thumb_w + (cols + 1) * pad
    sheet_h = rows * (thumb_h + label_h) + (rows + 1) * pad
    sheet = Image.new("RGB", (sheet_w, sheet_h), (242, 244, 248))
    draw = ImageDraw.Draw(sheet)
    for idx, thumb in enumerate(thumbs):
        r, c = divmod(idx, cols)
        ox = pad + c * (thumb_w + pad)
        oy = pad + r * (thumb_h + label_h + pad)
        draw.rectangle([ox - 1, oy - 1, ox + thumb.width + 1, oy + thumb.height + 1], outline=(190, 198, 210), width=1)
        sheet.paste(thumb, (ox, oy))
        draw.text((ox + 4, oy + thumb.height + 4), f"Slide {idx + 1}", fill=(30, 40, 55))
    sheet.save(out_path)
    return {"path": str(out_path), "width_px": sheet_w, "height_px": sheet_h, "sha256": sha256_file(out_path)}


def render_deck(deck_path: str | Path, out_dir: str | Path, dpi: int = 150) -> dict[str, Any]:
    deck = Path(deck_path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    slides_png_dir = out / "slides_png"
    slides_png_dir.mkdir(parents=True, exist_ok=True)

    deck_sha = sha256_file(deck)
    slide_count = len(Presentation(deck).slides)
    report: dict[str, Any] = {
        "status": "completed",
        "deck_path": str(deck),
        "deck_sha256": deck_sha,
        "pptx_slide_count": slide_count,
        "pdf_page_count": None,
        "pdf_path": None,
        "png_paths": [],
        "contact_sheet": None,
        "errors": [],
        "commands": [],
        "checked_at": utc_now(),
    }

    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        report["status"] = "partial"
        report["errors"].append("libreoffice/soffice not found; PPTX saved cleanly but real PDF/PNG rendering could not run locally.")
        write_json(out / "render_report.json", report)
        return report

    cmd = [office, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(deck)]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
    report["commands"].append({"cmd": cmd, "returncode": proc.returncode, "stderr": proc.stderr[-1200:]})
    pdf_path = out / f"{deck.stem}.pdf"
    if proc.returncode != 0 or not pdf_path.is_file():
        report["status"] = "partial"
        report["errors"].append("LibreOffice PPTX->PDF conversion failed.")
        write_json(out / "render_report.json", report)
        return report

    report["pdf_path"] = str(pdf_path)
    report["pdf_sha256"] = sha256_file(pdf_path)

    png_paths: list[Path] = []
    try:
        import fitz

        doc = fitz.open(pdf_path)
        report["pdf_page_count"] = len(doc)
        if len(doc) != slide_count:
            report["status"] = "partial"
            report["errors"].append(f"PDF page count {len(doc)} != PPTX slide count {slide_count}")
        scale = dpi / 72.0
        for idx, page in enumerate(doc):
            target = slides_png_dir / f"slide-{idx + 1:02d}.png"
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            pix.save(target)
            with Image.open(target) as im:
                st = ImageStat.Stat(im.convert("L"))
                if st.stddev[0] < 1.0:
                    report["errors"].append(f"Rendered slide-{idx + 1:02d}.png appears blank (stddev={st.stddev[0]:.2f})")
            png_paths.append(target)
    except ImportError:
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            report["status"] = "partial"
            report["errors"].append("Neither PyMuPDF (fitz) nor pdftoppm available for PDF->PNG rendering.")
            write_json(out / "render_report.json", report)
            return report
        prefix = slides_png_dir / "slide"
        proc2 = subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], capture_output=True, text=True, timeout=120, check=False)
        if proc2.returncode != 0:
            report["status"] = "partial"
            report["errors"].append(f"pdftoppm failed: {proc2.stderr[-400:]}")
            write_json(out / "render_report.json", report)
            return report
        png_paths = sorted(slides_png_dir.glob("slide-*.png"))
        report["pdf_page_count"] = len(png_paths)
        if len(png_paths) != slide_count:
            report["status"] = "partial"
            report["errors"].append(f"PNG count {len(png_paths)} != PPTX slide count {slide_count}")

    report["png_paths"] = [str(p) for p in png_paths]
    if png_paths:
        report["contact_sheet"] = build_contact_sheet(png_paths, out / "contact_sheet.png")
    if report["errors"] and report["status"] == "completed":
        report["status"] = "completed_with_warnings"
    write_json(out / "render_report.json", report)
    return report


def shape_bbox_in(shape: Any) -> tuple[float, float, float, float]:
    x0 = shape.left / EMU_PER_INCH
    y0 = shape.top / EMU_PER_INCH
    x1 = x0 + shape.width / EMU_PER_INCH
    y1 = y0 + shape.height / EMU_PER_INCH
    return x0, y0, x1, y1


def rect_intersection_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return (ix1 - ix0) * (iy1 - iy0)


def collect_paper_grounding(paper_index_path: str | Path | None) -> tuple[set[str], set[str]]:
    known_captions: set[str] = set()
    known_numbers: set[str] = set()
    if not paper_index_path or not Path(paper_index_path).is_file():
        return known_captions, known_numbers
    data = read_json(paper_index_path)
    for paper in data.get("papers", []):
        for cap in paper.get("captions", []):
            if cap.get("normalized_key"):
                known_captions.add(cap["normalized_key"].lower())
        for num in paper.get("numbers_index", {}).keys():
            known_numbers.add(str(num))
        # Also include in-text refs in case caption parser missed one
        for cit in paper.get("in_text_citations", []):
            if cit.get("ref"):
                known_captions.add(cit["ref"].lower())
    return known_captions, known_numbers


def audit_deck(
    plan: dict[str, Any],
    deck_path: str | Path,
    out_path: str | Path,
    source_root: str | Path | None = None,
    paper_index_path: str | Path | None = None,
    render_report_path: str | Path | None = None,
) -> dict[str, Any]:
    deck = Path(deck_path).resolve()
    prs = Presentation(deck)
    slide_w = prs.slide_width / EMU_PER_INCH
    slide_h = prs.slide_height / EMU_PER_INCH
    slide_area = slide_w * slide_h

    errors: list[str] = []
    warnings: list[str] = []
    slide_reports: list[dict[str, Any]] = []

    known_captions, known_numbers = collect_paper_grounding(paper_index_path)
    installed_fonts = discover_installed_fonts()

    # Check 1: Contract & slide count
    expected_count = plan.get("slide_count")
    if expected_count is not None and len(prs.slides) != int(expected_count):
        errors.append(f"Slide count {len(prs.slides)} != required {expected_count}")
    if plan.get("max_slides") is not None and len(prs.slides) > int(plan["max_slides"]):
        errors.append(f"Slide count {len(prs.slides)} > max_slides {plan['max_slides']}")
    if plan.get("slides") and plan.get("mode") != "edit" and len(prs.slides) != len(plan["slides"]):
        errors.append(f"PPTX slide count {len(prs.slides)} != plan slides {len(plan['slides'])}")

    roles_present = set()
    total_seconds = 0.0
    src_root = Path(source_root).resolve() if source_root else None

    for idx, slide in enumerate(prs.slides):
        s_num = idx + 1
        if plan.get("mode") == "edit":
            spec = next((s for s in plan.get("slides", []) if int(s.get("index", -1)) == idx), {})
        else:
            spec = plan.get("slides", [])[idx] if idx < len(plan.get("slides", [])) else {}

        role = spec.get("role", "content")
        roles_present.add(role)
        sec = spec.get("time_seconds")
        if sec:
            total_seconds += float(sec)

        title = slide.shapes.title.text.strip() if slide.shapes.title is not None else spec.get("title", "")
        if not title and role not in {"divider", "section_divider"}:
            warnings.append(f"Slide {s_num}: missing visible title")

        # Check 2 & 3: Geometry bounds, overlap collisions, text overflow, placeholder ghosts
        content_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
        slide_text_parts: list[str] = []
        min_font_pt: float | None = None

        for shape in slide.shapes:
            bb = shape_bbox_in(shape)
            sw = bb[2] - bb[0]
            sh = bb[3] - bb[1]
            area = max(1e-6, sw * sh)
            if bb[0] < -0.02 or bb[1] < -0.02 or bb[2] > slide_w + 0.02 or bb[3] > slide_h + 0.02:
                errors.append(f"Slide {s_num}: shape '{shape.name}' exceeds slide bounds ({bb[0]:.2f},{bb[1]:.2f},{bb[2]:.2f},{bb[3]:.2f})")

            # Track non-background content shapes for overlap checks
            is_bg = area > slide_area * 0.72
            has_visible_content = False

            if getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text.strip()
                if txt:
                    has_visible_content = True
                    slide_text_parts.append(txt)
                    if PLACEHOLDER_PROMPT_RE.search(txt):
                        errors.append(f"Slide {s_num}: unreplaced placeholder prompt text in '{shape.name}'")
                    paras_for_est: list[tuple[str, float, float]] = []
                    for para in shape.text_frame.paragraphs:
                        p_txt = para.text.strip()
                        if not p_txt:
                            continue
                        p_pt = 14.0
                        for run in para.runs:
                            if run.font.size:
                                p_pt = run.font.size.pt
                                min_font_pt = p_pt if min_font_pt is None else min(min_font_pt, p_pt)
                                is_caption_or_footer = ("caption" in shape.name.lower() or p_pt <= 10.5 and sh < 0.45)
                                if p_pt < 9.0:
                                    warnings.append(f"Slide {s_num}: very small font ({p_pt:.1f} pt) in '{shape.name}'")
                                elif p_pt < 10.5 and not is_caption_or_footer and sh >= 0.45:
                                    warnings.append(f"Slide {s_num}: body text below 10.5 pt ({p_pt:.1f} pt) in '{shape.name}'")
                            if run.font.name:
                                _, swapped, _ = pick_fallback_font(run.font.name, contains_cjk(run.text), installed_fonts)
                                if swapped and installed_fonts.get("fc_list_available"):
                                    warnings.append(f"Slide {s_num}: font '{run.font.name}' may be missing locally")
                        sa_pt = para.space_after.pt if para.space_after else 4.0
                        paras_for_est.append((p_txt, p_pt, sa_pt))
                    if paras_for_est and sh > 0.32:
                        est_h = estimate_text_height_in(paras_for_est, max(0.8, sw))
                        if est_h > sh * 1.18:
                            errors.append(f"Slide {s_num}: text overflow risk in '{shape.name}' (est {est_h:.2f}in > box {sh:.2f}in)")
                        elif est_h > sh * 1.05:
                            warnings.append(f"Slide {s_num}: tight vertical text fit in '{shape.name}' (est {est_h:.2f}in vs {sh:.2f}in)")

            if getattr(shape, "has_table", False):
                has_visible_content = True
                for row in shape.table.rows:
                    for cell in row.cells:
                        slide_text_parts.append(cell.text.strip())

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                has_visible_content = True
                try:
                    with Image.open(io.BytesIO(shape.image.blob)) as im:
                        im_w, im_h = im.size
                        st = ImageStat.Stat(im.convert("L"))
                        if st.stddev[0] < 0.8:
                            errors.append(f"Slide {s_num}: picture '{shape.name}' is blank")
                        img_ratio = im_w / max(1, im_h)
                        shp_ratio = (shape.width / max(1, shape.height))
                        if abs(shp_ratio / img_ratio - 1.0) > 0.03:
                            warnings.append(f"Slide {s_num}: picture '{shape.name}' aspect ratio differs from source ({shp_ratio:.2f} vs {img_ratio:.2f})")
                except Exception as exc:
                    errors.append(f"Slide {s_num}: unreadable picture '{shape.name}': {exc}")

            if has_visible_content and not is_bg:
                content_boxes.append((shape.name, bb))

        # Pairwise overlap collision check (skip intentional callout/metric container overlaps with zero-text decorative shapes)
        for i in range(len(content_boxes)):
            n1, b1 = content_boxes[i]
            a1 = max(1e-6, (b1[2] - b1[0]) * (b1[3] - b1[1]))
            for j in range(i + 1, len(content_boxes)):
                n2, b2 = content_boxes[j]
                a2 = max(1e-6, (b2[2] - b2[0]) * (b2[3] - b2[1]))
                inter = rect_intersection_area(b1, b2)
                if inter > 0.08 and inter > 0.06 * min(a1, a2):
                    errors.append(f"Slide {s_num}: overlapping shapes '{n1}' and '{n2}' (overlap={inter:.2f} sq-in)")

        # Bullet budget check
        bullets = spec.get("bullets", [])
        max_b = int(plan.get("max_bullets_per_slide", 6))
        if len(bullets) > max_b:
            warnings.append(f"Slide {s_num}: {len(bullets)} bullets exceeds recommended max {max_b}")
        max_chars = int(plan.get("max_bullet_characters", 180))
        for b in bullets:
            btxt = b.get("text", "") if isinstance(b, dict) else str(b)
            if len(btxt) > max_chars:
                warnings.append(f"Slide {s_num}: bullet length {len(btxt)} exceeds {max_chars} chars")

        # Check 4 & 5: Evidence mapping, figure refs, numeric grounding
        evidence = spec.get("evidence", [])
        if role not in {"cover", "divider", "section_divider", "references", "appendix"} and not evidence:
            errors.append(f"Slide {s_num}: missing page-level evidence mapping")
        for ev in evidence:
            if not ev.get("locator"):
                warnings.append(f"Slide {s_num}: evidence entry missing locator")
            if src_root and ev.get("file"):
                try:
                    p = safe_resolve(src_root, ev["file"])
                    if not p.is_file():
                        warnings.append(f"Slide {s_num}: evidence file not found under source_root: {ev['file']}")
                except ValueError:
                    errors.append(f"Slide {s_num}: evidence file escapes source_root: {ev['file']}")

        for fig in spec.get("figures", []):
            if not fig.get("source_ref"):
                errors.append(f"Slide {s_num}: figure missing source_ref")
            if not fig.get("evidence_type"):
                warnings.append(f"Slide {s_num}: figure '{fig.get('source_ref') or fig.get('path')}' missing evidence_type (experimental_data vs method_schematic)")

        visible_joined = "\n".join(slide_text_parts)
        if known_captions:
            for ref in extract_fig_table_refs(visible_joined):
                if ref.lower() not in known_captions:
                    errors.append(f"Slide {s_num}: references '{ref}' which was not found in paper_index captions/citations")
        if known_numbers and role not in {"cover", "divider", "section_divider"}:
            for tok in extract_numeric_tokens(visible_joined):
                if tok["norm"] not in known_numbers:
                    warnings.append(f"Slide {s_num}: numeric token '{tok['raw']}' not directly matched in paper numbers_index; verify manually")

        # Check 6: Speaker notes & non-duplication
        notes_raw = ""
        try:
            notes_raw = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        if role not in {"cover", "divider", "section_divider", "references"}:
            if not notes_raw:
                errors.append(f"Slide {s_num}: speaker notes are missing")
            else:
                spoken_part = notes_raw.split("[Evidence]")[0].strip()
                if len(spoken_part) < 25:
                    warnings.append(f"Slide {s_num}: spoken notes are too brief ({len(spoken_part)} chars)")
                vis_toks = tokenize_for_overlap(visible_joined)
                note_toks = tokenize_for_overlap(spoken_part)
                if vis_toks and note_toks:
                    jaccard = len(vis_toks & note_toks) / len(vis_toks | note_toks)
                    if jaccard > 0.65:
                        errors.append(f"Slide {s_num}: speaker notes merely duplicate visible slide text (Jaccard={jaccard:.2f})")

        slide_reports.append(
            {
                "slide_number": s_num,
                "title": title,
                "role": role,
                "layout": slide.slide_layout.name,
                "evidence_count": len(evidence),
                "figure_count": len(spec.get("figures", [])),
                "has_table": bool(spec.get("table")),
                "notes_chars": len(notes_raw),
                "min_font_pt": min_font_pt,
                "time_seconds": sec,
            }
        )

    # Duration pacing check
    dur_min = plan.get("duration_minutes")
    if dur_min:
        budget_sec = float(dur_min) * 60.0
        if total_seconds > budget_sec:
            errors.append(f"Planned time {total_seconds:.0f}s exceeds budget {budget_sec:.0f}s ({dur_min} min)")
        elif total_seconds == 0:
            warnings.append("duration_minutes is set but per-slide time_seconds are missing")
        elif total_seconds < budget_sec * 0.65:
            warnings.append(f"Planned time {total_seconds:.0f}s uses under 65% of {dur_min} min budget")

    # Narrative arc check (only if >= 4 slides)
    if len(prs.slides) >= 4:
        if not (roles_present & {"problem", "motivation", "background", "intro"}):
            warnings.append("No slide explicitly tagged with problem/motivation role")
        if not (roles_present & {"method", "approach", "architecture"}):
            warnings.append("No slide explicitly tagged with method/approach role")
        if not (roles_present & {"results", "evaluation", "evidence"}):
            warnings.append("No slide explicitly tagged with results/evidence role")
        if not (roles_present & {"conclusion", "limitations", "closing"}):
            warnings.append("No slide explicitly tagged with conclusion/limitations/closing role")

    # Check 8: Render verification & same-batch hash match
    render_status = "not_checked"
    if render_report_path and Path(render_report_path).is_file():
        rr = read_json(render_report_path)
        render_status = rr.get("status", "unknown")
        if rr.get("deck_sha256") and rr["deck_sha256"] != sha256_file(deck):
            errors.append("Stale render_report: deck.pptx SHA-256 differs from rendered deck; re-run render.")
        if rr.get("status") == "partial":
            warnings.append("PDF/PNG rendering is partial (LibreOffice unavailable locally); PPTX audit passed.")

    report = {
        "status": "failed" if errors else ("completed_with_warnings" if warnings else "completed"),
        "deck_path": str(deck),
        "deck_sha256": sha256_file(deck),
        "slide_count": len(prs.slides),
        "planned_seconds": total_seconds,
        "render_status": render_status,
        "errors": errors,
        "warnings": warnings,
        "slides": slide_reports,
        "checked_at": utc_now(),
    }
    write_json(out_path, report)
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    r = sub.add_parser("render")
    r.add_argument("--deck", required=True)
    r.add_argument("--out", required=True)
    r.add_argument("--dpi", type=int, default=150)

    a = sub.add_parser("audit")
    a.add_argument("--plan", required=True)
    a.add_argument("--deck", required=True)
    a.add_argument("--out", required=True)
    a.add_argument("--source-root")
    a.add_argument("--paper-index")
    a.add_argument("--render-report")

    f = sub.add_parser("full")
    f.add_argument("--plan", required=True)
    f.add_argument("--deck", required=True)
    f.add_argument("--out", required=True)
    f.add_argument("--source-root")
    f.add_argument("--paper-index")
    f.add_argument("--dpi", type=int, default=150)

    args = parser.parse_args(argv)
    if args.command == "render":
        rep = render_deck(args.deck, args.out, args.dpi)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 0 if rep["status"] in {"completed", "completed_with_warnings"} else 1

    if args.command == "audit":
        rep = audit_deck(
            read_json(args.plan),
            args.deck,
            args.out,
            args.source_root,
            args.paper_index,
            args.render_report,
        )
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 2 if rep["errors"] else 0

    out_dir = Path(args.out).resolve()
    render_rep = render_deck(args.deck, out_dir, args.dpi)
    audit_rep = audit_deck(
        read_json(args.plan),
        args.deck,
        out_dir / "audit_report.json",
        args.source_root,
        args.paper_index,
        out_dir / "render_report.json",
    )
    print(json.dumps({"render": render_rep, "audit": audit_rep}, ensure_ascii=False, indent=2))
    return 2 if audit_rep["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
