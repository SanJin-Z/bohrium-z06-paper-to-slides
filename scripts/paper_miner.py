#!/usr/bin/env python3
"""Inspect input materials, mine research PDFs (text, sections, figures, tables,
numbers), auto-extract visual figure/table PNGs, and provide normalized page cropping.

Subcommands:
  mine --input /input --work /app/work [--dpi 200] [--max-pages 60]
  crop --pdf <path> --page <1-based> --bbox <x0,y0,x1,y1> [--normalized] --out <png> [--dpi 250] [--trim]
"""
from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common_utils import (  # noqa: E402
    extract_fig_table_refs,
    extract_numeric_tokens,
    read_json,
    sha256_file,
    utc_now,
    write_json,
)

CAPTION_START_RE = re.compile(
    r"^\s*(?:(Fig(?:ure)?\.?|Table|Tab\.?|Supplementary\s+(?:Fig(?:ure)?|Table)|"
    r"图|表|附图|附表)\s*(S?\d+[A-Za-z]?))\s*(?:[:.\-—]|$)",
    re.IGNORECASE,
)

SECTION_HEADING_RE = re.compile(
    r"^(?:\d+(?:\.\d+){0,2}\s+[A-Z][A-Za-z0-9 ,:\-()/]{1,65}|"
    r"(?:[一二三四五六七八九十]+[、.]|\d+\.)\s*[\u4e00-\u9fff].{1,45}|"
    r"(?:Abstract|Introduction|Background|Related Work|Method(?:s|ology)?|Approach|"
    r"Experiments?|Experimental Setup|Results?|Evaluation|Discussion|Limitations?|"
    r"Conclusion(?:s)?|References|Appendix|Acknowledgments?)|"
    r"(?:摘要|引言|绪论|相关工作|研究背景|方法|研究方法|实验设计|实验结果|结果与分析|讨论|局限性|结论|致谢|参考文献))\s*$",
    re.IGNORECASE,
)

SKIP_DIR_NAMES = {".git", "__pycache__", ".venv", "venv", "node_modules", ".DS_Store"}


def check_tool_availability() -> dict[str, Any]:
    tools: dict[str, Any] = {}
    for mod in ("fitz", "pptx", "PIL", "pypdf"):
        try:
            __import__(mod)
            tools[f"python_{mod}"] = True
        except Exception:
            tools[f"python_{mod}"] = False
    for exe in ("libreoffice", "soffice", "pdftotext", "pdftoppm", "tesseract", "fc-list"):
        tools[exe] = shutil.which(exe)
    return tools


def classify_input_files(input_dir: Path) -> dict[str, Any]:
    inventory: dict[str, list[dict[str, Any]]] = {
        "case_json": [],
        "task_md": [],
        "pdfs": [],
        "pptx": [],
        "images": [],
        "tables": [],
        "text_docs": [],
        "other": [],
    }
    for path in sorted(input_dir.rglob("*")):
        if not path.is_file():
            continue
        if any(part in SKIP_DIR_NAMES or part.startswith(".") for part in path.relative_to(input_dir).parts):
            continue
        rel = str(path.relative_to(input_dir))
        rec = {"file": rel, "abs_path": str(path), "bytes": path.stat().st_size, "sha256": sha256_file(path)}
        low = path.name.lower()
        suf = path.suffix.lower()
        if low == "case.json":
            inventory["case_json"].append(rec)
        elif low == "task.md":
            inventory["task_md"].append(rec)
        elif suf == ".pdf":
            inventory["pdfs"].append(rec)
        elif suf == ".pptx":
            inventory["pptx"].append(rec)
        elif suf in {".png", ".jpg", ".jpeg", ".webp", ".svg", ".tif", ".tiff"}:
            inventory["images"].append(rec)
        elif suf in {".csv", ".tsv", ".xlsx", ".json"}:
            inventory["tables"].append(rec)
        elif suf in {".md", ".txt", ".tex", ".rst"}:
            inventory["text_docs"].append(rec)
        else:
            inventory["other"].append(rec)
    return inventory


def extract_constraints_from_case_and_task(input_dir: Path, inventory: dict[str, Any]) -> dict[str, Any]:
    constraints: dict[str, Any] = {
        "case_id": None,
        "audience": None,
        "duration_minutes": None,
        "slide_count": None,
        "max_slides": None,
        "min_slides": None,
        "language": None,
        "goal": None,
        "template_hint": None,
        "starting_deck_hint": None,
        "output_contract_keys": [],
    }
    case_path = input_dir / "case.json"
    if case_path.is_file():
        case_data = read_json(case_path)
        constraints["case_id"] = case_data.get("case_id", case_data.get("id"))
        for key in ("audience", "duration_minutes", "slide_count", "max_slides", "min_slides", "language", "goal"):
            if case_data.get(key) is not None:
                constraints[key] = case_data[key]
        inputs = case_data.get("inputs") if isinstance(case_data.get("inputs"), dict) else case_data
        for tkey in ("template", "template_path", "pptx_template"):
            if isinstance(inputs, dict) and inputs.get(tkey):
                constraints["template_hint"] = inputs[tkey]
        for dkey in ("starting_deck", "deck", "source_pptx", "input_deck"):
            if isinstance(inputs, dict) and inputs.get(dkey):
                constraints["starting_deck_hint"] = inputs[dkey]
        contract = case_data.get("output_contract", {})
        if isinstance(contract, dict):
            props = contract.get("properties") if isinstance(contract.get("properties"), dict) else contract
            constraints["output_contract_keys"] = list(props.keys())

    task_path = input_dir / "task.md"
    if task_path.is_file():
        task_text = task_path.read_text(encoding="utf-8", errors="replace")
        if constraints["duration_minutes"] is None:
            m = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|分钟)", task_text, re.IGNORECASE)
            if m:
                constraints["duration_minutes"] = float(m.group(1))
        if constraints["slide_count"] is None:
            m = re.search(r"(\d+)\s*(?:slides?|页幻灯片|页\s*PPT)", task_text, re.IGNORECASE)
            if m:
                constraints["slide_count"] = int(m.group(1))
        if constraints["language"] is None:
            if re.search(r"中文|Chinese", task_text, re.IGNORECASE):
                constraints["language"] = "zh-or-bilingual"
            elif re.search(r"English|英文", task_text, re.IGNORECASE):
                constraints["language"] = "en"
    return constraints


def run_ocr_on_pixmap(pix_png_bytes: bytes) -> str:
    tesseract = shutil.which("tesseract")
    if not tesseract:
        return ""
    try:
        proc = subprocess.run(
            [tesseract, "stdin", "stdout", "-l", "chi_sim+eng", "--psm", "6"],
            input=pix_png_bytes,
            capture_output=True,
            timeout=25,
            check=False,
        )
        if proc.returncode == 0 and proc.stdout:
            return proc.stdout.decode("utf-8", errors="replace").strip()
        proc2 = subprocess.run(
            [tesseract, "stdin", "stdout", "-l", "eng", "--psm", "6"],
            input=pix_png_bytes,
            capture_output=True,
            timeout=25,
            check=False,
        )
        if proc2.returncode == 0 and proc2.stdout:
            return proc2.stdout.decode("utf-8", errors="replace").strip()
    except Exception:
        return ""
    return ""


def normalize_caption_key(kind_word: str, num_str: str) -> str:
    kw = kind_word.lower()
    if "图" in kind_word:
        return f"{'附图' if '附' in kind_word else '图'} {num_str.lower()}"
    if "表" in kind_word:
        return f"{'附表' if '附' in kind_word else '表'} {num_str.lower()}"
    if "tab" in kw:
        return f"table {num_str.lower()}"
    if "supp" in kw:
        return f"supp fig {num_str.lower()}"
    return f"fig {num_str.lower()}"


def union_rects(rects: list[tuple[float, float, float, float]]) -> tuple[float, float, float, float] | None:
    if not rects:
        return None
    x0 = min(r[0] for r in rects)
    y0 = min(r[1] for r in rects)
    x1 = max(r[2] for r in rects)
    y1 = max(r[3] for r in rects)
    return (x0, y0, x1, y1)


def estimate_figure_crop_bbox(
    page: Any,
    cap_bbox: tuple[float, float, float, float],
    text_blocks: list[tuple[float, float, float, float, str]],
    kind: str,
) -> tuple[float, float, float, float] | None:
    """Estimate figure/table bounding box near a caption using PDF images, drawings, and block layout."""
    pw, ph = float(page.rect.width), float(page.rect.height)
    cx0, cy0, cx1, cy1 = cap_bbox

    # Collect visual primitives (raster images and vector drawings) on this page
    visual_rects: list[tuple[float, float, float, float]] = []
    try:
        for img in page.get_image_info(xrefs=False):
            bb = img.get("bbox")
            if bb and (bb[2] - bb[0]) > 18 and (bb[3] - bb[1]) > 18:
                visual_rects.append((float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3])))
    except Exception:
        pass
    try:
        for drw in page.get_drawings():
            r = drw.get("rect")
            if r is not None:
                w, h = r.x1 - r.x0, r.y1 - r.y0
                # Filter out tiny ticks or full-page frames
                if 10 < w < pw * 0.96 and 10 < h < ph * 0.85:
                    visual_rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
    except Exception:
        pass

    # Determine whether caption is roughly single-column or full-width
    cap_width = cx1 - cx0
    col_filtered = visual_rects
    if cap_width < pw * 0.48:
        # Restrict to horizontal band overlapping caption with margin
        band_x0 = max(0.0, cx0 - 30.0)
        band_x1 = min(pw, cx1 + 30.0)
        in_col = [r for r in visual_rects if not (r[2] < band_x0 or r[0] > band_x1)]
        if in_col:
            col_filtered = in_col

    if kind == "table":
        # Tables usually have caption above the table body; look below cy1 first, then above cy0
        below = [r for r in col_filtered if r[1] >= cy0 - 6 and r[1] <= cy1 + ph * 0.48]
        u_below = union_rects(below)
        if u_below and (u_below[3] - u_below[1]) > 30:
            return (max(0.0, u_below[0] - 8), max(0.0, min(cy0, u_below[1]) - 6), min(pw, u_below[2] + 8), min(ph, u_below[3] + 10))
        # Fallback using text blocks directly below table caption
        t_below = [b[:4] for b in text_blocks if b[1] > cy1 - 2 and b[1] < cy1 + ph * 0.35 and not (b[2] < cx0 - 35 or b[0] > cx1 + 35)]
        if t_below:
            u_tb = union_rects(t_below[:12])
            if u_tb:
                return (max(0.0, min(cx0, u_tb[0]) - 8), max(0.0, cy0 - 6), min(pw, max(cx1, u_tb[2]) + 8), min(ph, u_tb[3] + 8))
        return None

    # Figures usually sit above their caption
    above = [r for r in col_filtered if r[3] <= cy1 + 10 and r[3] >= max(0.0, cy0 - ph * 0.65)]
    u_above = union_rects(above)
    if u_above and (u_above[2] - u_above[0]) > 40 and (u_above[3] - u_above[1]) > 35:
        x0 = max(0.0, min(u_above[0], cx0) - 14)
        y0 = max(0.0, u_above[1] - 14)
        x1 = min(pw, max(u_above[2], cx1) + 14)
        y1 = min(ph, cy0 - 2)
        # Include short figure label / axis / dimension text blocks just above or beside the visual primitives
        for bx0, by0, bx1, by1, btxt in text_blocks:
            if len(btxt.strip()) <= 45 and not (bx1 < x0 - 25 or bx0 > x1 + 25):
                if y0 - 26 <= by0 <= y1 and by1 <= cy0:
                    x0 = min(x0, max(0.0, bx0 - 8))
                    y0 = min(y0, max(0.0, by0 - 8))
                    x1 = max(x1, min(pw, bx1 + 8))
        if y1 - y0 > 35:
            return (x0, y0, x1, y1)

    # Secondary check: figure immediately below caption
    below = [r for r in col_filtered if r[1] >= cy0 - 8 and r[1] <= cy1 + ph * 0.55]
    u_below = union_rects(below)
    if u_below and (u_below[2] - u_below[0]) > 40 and (u_below[3] - u_below[1]) > 35:
        return (
            max(0.0, min(u_below[0], cx0) - 10),
            max(0.0, cy1 + 2),
            min(pw, max(u_below[2], cx1) + 10),
            min(ph, u_below[3] + 10),
        )
    return None


def render_page_with_grid(page: Any, out_png: Path, dpi: int = 110) -> dict[str, Any]:
    """Render a compact page preview with normalized 0.0-1.0 x/y coordinate rulers."""
    import fitz
    from PIL import Image, ImageDraw

    pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0), alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    draw = ImageDraw.Draw(img)
    w, h = img.size
    for step in range(1, 10):
        frac = step / 10.0
        gx = int(w * frac)
        gy = int(h * frac)
        draw.line([(gx, 0), (gx, h)], fill=(210, 225, 245), width=1)
        draw.line([(0, gy), (w, gy)], fill=(210, 225, 245), width=1)
        draw.text((gx + 2, 2), f"{frac:.1f}", fill=(25, 80, 170))
        draw.text((2, gy + 2), f"{frac:.1f}", fill=(25, 80, 170))
    out_png.parent.mkdir(parents=True, exist_ok=True)
    img.save(out_png)
    return {"path": str(out_png), "width_px": w, "height_px": h}


def mine_pdf(
    pdf_path: Path,
    rel_file: str,
    work_dir: Path,
    dpi: int = 200,
    max_pages: int = 60,
) -> dict[str, Any]:
    """Extract structured pages, sections, captions, numbers, and auto-cropped figures."""
    paper_rec: dict[str, Any] = {
        "file": rel_file,
        "sha256": sha256_file(pdf_path),
        "status": "ok",
        "page_count": 0,
        "pages": [],
        "sections": [],
        "captions": [],
        "in_text_citations": [],
        "numbers_index": {},
        "extracted_figures": [],
        "page_grids": [],
        "uncertainties": [],
    }

    try:
        import fitz
    except ImportError:
        fitz = None

    if fitz is not None:
        doc = fitz.open(pdf_path)
        if doc.is_encrypted or doc.needs_pass:
            paper_rec["status"] = "encrypted"
            paper_rec["uncertainties"].append(f"{rel_file}: PDF is password-protected/encrypted; text and figures could not be extracted.")
            return paper_rec
        paper_rec["page_count"] = len(doc)
        limit = min(len(doc), max_pages)
        if len(doc) > max_pages:
            paper_rec["uncertainties"].append(f"{rel_file}: truncated mining at {max_pages}/{len(doc)} pages.")

        fig_dir = work_dir / "extracted_figures"
        grid_dir = work_dir / "page_grids"
        fig_dir.mkdir(parents=True, exist_ok=True)
        grid_dir.mkdir(parents=True, exist_ok=True)
        stem_safe = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(rel_file).stem)

        for p_idx in range(limit):
            page = doc[p_idx]
            page_num = p_idx + 1
            blocks_raw = page.get_text("blocks")
            text_blocks: list[tuple[float, float, float, float, str]] = []
            for b in blocks_raw:
                if len(b) >= 5 and isinstance(b[4], str) and b[4].strip():
                    text_blocks.append((float(b[0]), float(b[1]), float(b[2]), float(b[3]), b[4].strip()))
            text_blocks.sort(key=lambda item: (round(item[1] / 12.0), item[0]))
            page_text = "\n".join(b[4] for b in text_blocks)
            ocr_used = False
            if len(page_text.strip()) < 40 and page.get_images():
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
                ocr_txt = run_ocr_on_pixmap(pix.tobytes("png"))
                if ocr_txt:
                    page_text = ocr_txt
                    ocr_used = True
                else:
                    paper_rec["uncertainties"].append(
                        f"{rel_file} p.{page_num}: low extractable text with embedded image (scanned page; OCR unavailable or empty)."
                    )

            paper_rec["pages"].append(
                {
                    "page": page_num,
                    "width_pt": round(float(page.rect.width), 2),
                    "height_pt": round(float(page.rect.height), 2),
                    "char_count": len(page_text),
                    "ocr_used": ocr_used,
                    "text": page_text,
                }
            )

            current_section = paper_rec["sections"][-1]["heading"] if paper_rec["sections"] else f"Page {page_num}"
            page_has_caption = False
            for bx0, by0, bx1, by1, btext in text_blocks:
                lines = [ln.strip() for ln in btext.splitlines() if ln.strip()]
                if not lines:
                    continue
                first_line = lines[0]
                heading_candidate = (
                    f"{lines[0]} {lines[1]}"
                    if len(lines) == 2 and re.match(r"^\d+(?:\.\d+){0,2}$", lines[0])
                    else first_line
                )
                if len(lines) <= 2 and len(heading_candidate) <= 75 and SECTION_HEADING_RE.match(heading_candidate):
                    current_section = heading_candidate
                    paper_rec["sections"].append({"page": page_num, "heading": heading_candidate})

                cap_match = CAPTION_START_RE.match(" ".join(lines[:2]))
                if cap_match:
                    page_has_caption = True
                    kind_word, num_str = cap_match.group(1), cap_match.group(2)
                    norm_key = normalize_caption_key(kind_word, num_str)
                    kind = "table" if ("table" in norm_key or "表" in norm_key) else "figure"
                    cap_full = " ".join(lines)
                    cap_rec: dict[str, Any] = {
                        "page": page_num,
                        "label": f"{kind_word} {num_str}".strip(),
                        "normalized_key": norm_key,
                        "kind": kind,
                        "caption": cap_full,
                        "caption_bbox_pt": [round(bx0, 1), round(by0, 1), round(bx1, 1), round(by1, 1)],
                    }
                    paper_rec["captions"].append(cap_rec)

                    crop_box = estimate_figure_crop_bbox(page, (bx0, by0, bx1, by1), text_blocks, kind)
                    if crop_box is not None:
                        clip = fitz.Rect(*crop_box)
                        pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0), clip=clip, alpha=False)
                        key_safe = re.sub(r"[^A-Za-z0-9_-]+", "_", norm_key)
                        out_name = f"{stem_safe}_p{page_num:02d}_{key_safe}.png"
                        out_png = fig_dir / out_name
                        pix.save(out_png)
                        paper_rec["extracted_figures"].append(
                            {
                                "file": rel_file,
                                "page": page_num,
                                "label": cap_rec["label"],
                                "normalized_key": norm_key,
                                "kind": kind,
                                "caption": cap_full,
                                "path": str(out_png),
                                "rel_path_from_work": f"extracted_figures/{out_name}",
                                "width_px": pix.width,
                                "height_px": pix.height,
                                "aspect_ratio": round(pix.width / max(1, pix.height), 4),
                                "bbox_pt": [round(v, 1) for v in crop_box],
                                "bbox_norm": [
                                    round(crop_box[0] / page.rect.width, 4),
                                    round(crop_box[1] / page.rect.height, 4),
                                    round(crop_box[2] / page.rect.width, 4),
                                    round(crop_box[3] / page.rect.height, 4),
                                ],
                                "sha256": sha256_file(out_png),
                            }
                        )

                for ref in extract_fig_table_refs(btext):
                    paper_rec["in_text_citations"].append(
                        {"ref": ref, "page": page_num, "section": current_section, "snippet": btext[:180]}
                    )

                for tok in extract_numeric_tokens(btext):
                    norm = tok["norm"]
                    bucket = paper_rec["numbers_index"].setdefault(norm, [])
                    if len(bucket) < 8:
                        bucket.append(
                            {"raw": tok["raw"], "page": page_num, "section": current_section, "snippet": btext[:160]}
                        )

            if page_has_caption or page_num <= 4:
                grid_png = grid_dir / f"{stem_safe}_page-{page_num:02d}.png"
                grid_meta = render_page_with_grid(page, grid_png, dpi=105)
                grid_meta["page"] = page_num
                grid_meta["file"] = rel_file
                paper_rec["page_grids"].append(grid_meta)
        return paper_rec

    # Fallback when fitz is not installed: try pypdf or pdftotext
    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        proc = subprocess.run([pdftotext, str(pdf_path), "-"], capture_output=True, text=True, timeout=60, check=False)
        if proc.returncode == 0 and proc.stdout.strip():
            pages = proc.stdout.split("\f")
            paper_rec["page_count"] = len(pages)
            for idx, page_txt in enumerate(pages[:max_pages], start=1):
                paper_rec["pages"].append({"page": idx, "text": page_txt.strip(), "char_count": len(page_txt.strip())})
                for tok in extract_numeric_tokens(page_txt):
                    paper_rec["numbers_index"].setdefault(tok["norm"], []).append({"raw": tok["raw"], "page": idx})
            paper_rec["uncertainties"].append(f"{rel_file}: PyMuPDF unavailable; extracted text via pdftotext only (no auto-figure crops).")
            return paper_rec

    paper_rec["status"] = "partial"
    paper_rec["uncertainties"].append(f"{rel_file}: no PDF reader available (install pymupdf or poppler pdftotext).")
    return paper_rec


def write_paper_digest(work_dir: Path, profile: dict[str, Any], papers: list[dict[str, Any]]) -> Path:
    lines = ["# Paper Mining Digest", ""]
    c = profile.get("constraints", {})
    lines.append("## Case Constraints")
    for k in ("case_id", "audience", "duration_minutes", "slide_count", "language", "goal", "template_hint", "starting_deck_hint"):
        if c.get(k) is not None:
            lines.append(f"- **{k}**: {c[k]}")
    if c.get("output_contract_keys"):
        lines.append(f"- **output_contract_keys**: {', '.join(c['output_contract_keys'])}")
    lines.append("")

    for paper in papers:
        lines.append(f"## Source: {paper['file']} (status={paper['status']}, pages={paper['page_count']})")
        if paper["uncertainties"]:
            lines.append("### Uncertainties")
            for u in paper["uncertainties"]:
                lines.append(f"- {u}")
        if paper["sections"]:
            lines.append("### Detected Sections")
            for s in paper["sections"][:30]:
                lines.append(f"- p.{s['page']}: {s['heading']}")
        if paper["captions"]:
            lines.append("### Detected Figure/Table Captions")
            for cap in paper["captions"]:
                lines.append(f"- p.{cap['page']} [{cap['kind']}] **{cap['label']}**: {cap['caption'][:220]}")
        if paper["extracted_figures"]:
            lines.append("### Auto-Extracted Crops")
            for fig in paper["extracted_figures"]:
                lines.append(
                    f"- `{fig['rel_path_from_work']}` ({fig['width_px']}x{fig['height_px']}px, p.{fig['page']}, {fig['label']})"
                )
        lines.append("")

    out_path = work_dir / "paper_digest.md"
    out_path.write_text("\n".join(lines), encoding="utf-8")
    return out_path


def cmd_mine(args: argparse.Namespace) -> int:
    input_dir = Path(args.input).resolve()
    work_dir = Path(args.work).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    if not input_dir.is_dir():
        raise FileNotFoundError(f"Input directory not found: {input_dir}")

    tools = check_tool_availability()
    inventory = classify_input_files(input_dir)
    constraints = extract_constraints_from_case_and_task(input_dir, inventory)

    profile = {
        "input_root": str(input_dir),
        "tools": tools,
        "inventory": inventory,
        "constraints": constraints,
        "profiled_at": utc_now(),
    }
    write_json(work_dir / "input_profile.json", profile)

    papers: list[dict[str, Any]] = []
    all_figures: list[dict[str, Any]] = []
    merged_numbers: dict[str, list[dict[str, Any]]] = {}

    for pdf_rec in inventory["pdfs"]:
        pdf_path = Path(pdf_rec["abs_path"])
        mined = mine_pdf(pdf_path, pdf_rec["file"], work_dir, dpi=args.dpi, max_pages=args.max_pages)
        papers.append(mined)
        all_figures.extend(mined.get("extracted_figures", []))
        for k, occs in mined.get("numbers_index", {}).items():
            merged_numbers.setdefault(k, []).extend(occs)

    write_json(work_dir / "paper_index.json", {"papers": papers, "generated_at": utc_now()})
    write_json(work_dir / "figures_manifest.json", {"figures": all_figures, "preexisting_images": inventory["images"], "generated_at": utc_now()})
    write_json(work_dir / "numbers_index.json", {"numbers": merged_numbers, "generated_at": utc_now()})
    digest_path = write_paper_digest(work_dir, profile, papers)

    summary = {
        "status": "completed",
        "case_id": constraints.get("case_id"),
        "pdfs_mined": len(papers),
        "captions_found": sum(len(p["captions"]) for p in papers),
        "auto_crops_extracted": len(all_figures),
        "unique_numbers_indexed": len(merged_numbers),
        "uncertainties": [u for p in papers for u in p.get("uncertainties", [])],
        "digest_path": str(digest_path),
    }
    print(json_dumps(summary))
    return 0


def cmd_crop(args: argparse.Namespace) -> int:
    import fitz
    from PIL import Image, ImageChops

    pdf_path = Path(args.pdf).resolve()
    out_path = Path(args.out).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    coords = [float(v.strip()) for v in args.bbox.split(",")]
    if len(coords) != 4:
        raise ValueError("--bbox must have 4 comma-separated floats: x0,y0,x1,y1")
    doc = fitz.open(pdf_path)
    if doc.is_encrypted or doc.needs_pass:
        raise PermissionError(f"Encrypted PDF cannot be cropped: {pdf_path}")
    if args.page < 1 or args.page > len(doc):
        raise IndexError(f"Page {args.page} out of range (1..{len(doc)})")
    page = doc[args.page - 1]
    pw, ph = float(page.rect.width), float(page.rect.height)
    x0, y0, x1, y1 = coords
    if args.normalized:
        x0, x1 = x0 * pw, x1 * pw
        y0, y1 = y0 * ph, y1 * ph
    clip = fitz.Rect(max(0.0, x0), max(0.0, y0), min(pw, x1), min(ph, y1))
    if clip.width <= 4 or clip.height <= 4:
        raise ValueError(f"Degenerate crop rectangle: {clip}")
    pix = page.get_pixmap(matrix=fitz.Matrix(args.dpi / 72.0, args.dpi / 72.0), clip=clip, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    if args.trim:
        bg = Image.new("RGB", img.size, (255, 255, 255))
        diff = ImageChops.difference(img, bg)
        bbox_trim = diff.getbbox()
        if bbox_trim:
            pad = 8
            tx0 = max(0, bbox_trim[0] - pad)
            ty0 = max(0, bbox_trim[1] - pad)
            tx1 = min(img.width, bbox_trim[2] + pad)
            ty1 = min(img.height, bbox_trim[3] + pad)
            img = img.crop((tx0, ty0, tx1, ty1))
    img.save(out_path)
    meta = {
        "path": str(out_path),
        "source_pdf": str(pdf_path),
        "page": args.page,
        "bbox_pt": [round(clip.x0, 2), round(clip.y0, 2), round(clip.x1, 2), round(clip.y1, 2)],
        "width_px": img.width,
        "height_px": img.height,
        "aspect_ratio": round(img.width / max(1, img.height), 4),
        "sha256": sha256_file(out_path),
    }
    print(json_dumps(meta))
    return 0


def json_dumps(obj: Any) -> str:
    import json
    return json.dumps(obj, ensure_ascii=False, indent=2)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    mine_p = sub.add_parser("mine")
    mine_p.add_argument("--input", required=True)
    mine_p.add_argument("--work", required=True)
    mine_p.add_argument("--dpi", type=int, default=200)
    mine_p.add_argument("--max-pages", type=int, default=60)

    crop_p = sub.add_parser("crop")
    crop_p.add_argument("--pdf", required=True)
    crop_p.add_argument("--page", type=int, required=True)
    crop_p.add_argument("--bbox", required=True, help="x0,y0,x1,y1")
    crop_p.add_argument("--normalized", action="store_true")
    crop_p.add_argument("--trim", action="store_true")
    crop_p.add_argument("--dpi", type=int, default=250)
    crop_p.add_argument("--out", required=True)

    args = parser.parse_args(argv)
    if args.command == "mine":
        return cmd_mine(args)
    return cmd_crop(args)


if __name__ == "__main__":
    sys.exit(main())
