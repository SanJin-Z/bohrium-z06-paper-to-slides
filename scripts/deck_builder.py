#!/usr/bin/env python3
"""Build or surgically edit an academic PPTX deck from a structured deck_plan.json.

Preserves template masters, layouts, themes, backgrounds, and logos; removes unused
empty placeholders to avoid ghost prompt boxes; places text, columns, aspect-ratio-safe
figures with anchored captions, native tables, metric cards, and non-redundant speaker notes.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common_utils import (  # noqa: E402
    contains_cjk,
    discover_installed_fonts,
    estimate_text_height_in,
    estimate_text_lines,
    hex_to_rgb_tuple,
    parse_ooxml_theme_from_pptx,
    pick_fallback_font,
    read_json,
    relative_luminance,
    safe_resolve,
    sha256_file,
    utc_now,
    write_json,
)
from template_inspector import classify_layout_roles, compute_safe_zone  # noqa: E402

EMU_PER_INCH = 914400.0
CONTENT_PH_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.PICTURE}


def remove_shape_element(shape: Any) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def clear_all_slides(prs: Presentation) -> int:
    slide_ids = list(prs.slides._sldIdLst)
    removed = len(slide_ids)
    for slide_id in slide_ids:
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        prs.slides._sldIdLst.remove(slide_id)
    return removed


def resolve_layout(prs: Presentation, requested: Any, role: str | None = None) -> Any:
    if isinstance(requested, int) and 0 <= requested < len(prs.slide_layouts):
        return prs.slide_layouts[requested]
    if isinstance(requested, str):
        if requested.isdigit() and int(requested) < len(prs.slide_layouts):
            return prs.slide_layouts[int(requested)]
        for lay in prs.slide_layouts:
            if lay.name.strip().lower() == requested.strip().lower():
                return lay
    # Role-based resolution
    layouts_meta = []
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    for idx, lay in enumerate(prs.slide_layouts):
        phs = [
            {
                "type_name": str(s.placeholder_format.type).split(".")[-1].split(" ")[0],
                "x": s.left / EMU_PER_INCH,
                "y": s.top / EMU_PER_INCH,
                "w": s.width / EMU_PER_INCH,
                "h": s.height / EMU_PER_INCH,
            }
            for s in lay.placeholders
        ]
        layouts_meta.append({"index": idx, "name": lay.name, "placeholders": phs, "safe_zone": compute_safe_zone(w_in, h_in, phs)})
    recs = classify_layout_roles(layouts_meta)
    lookup_key = role if role in recs else ("section_divider" if role == "divider" else ("cover" if role == "cover" else "content"))
    if lookup_key in recs:
        return prs.slide_layouts[recs[lookup_key]["layout_index"]]
    return prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)]


def resolve_font_for_text(
    text: str,
    requested_font: str | None,
    installed_info: dict[str, Any],
    substitutions: list[dict[str, str]],
) -> str | None:
    has_cjk = contains_cjk(text)
    chosen, swapped, reason = pick_fallback_font(requested_font, has_cjk=has_cjk, installed_info=installed_info)
    if swapped and chosen:
        rec = {"from": requested_font or "default", "to": chosen, "reason": reason}
        if rec not in substitutions:
            substitutions.append(rec)
    return chosen


def apply_runs_with_bold_leadin(
    paragraph: Any,
    text: str,
    font_size_pt: float,
    font_name: str | None,
    text_color: RGBColor | None = None,
    bold_prefix: str | None = None,
) -> None:
    paragraph.text = ""
    if bold_prefix:
        r0 = paragraph.add_run()
        r0.text = str(bold_prefix)
        r0.font.bold = True
        r0.font.size = Pt(font_size_pt)
        if font_name:
            r0.font.name = font_name
        if text_color:
            r0.font.color.rgb = text_color
        r1 = paragraph.add_run()
        r1.text = (" " if not str(text).startswith((" ", ":", "：")) else "") + str(text)
        r1.font.size = Pt(font_size_pt)
        if font_name:
            r1.font.name = font_name
        if text_color:
            r1.font.color.rgb = text_color
        return

    # Support **bold** segments cleanly
    parts = re.split(r"(\*\*[^*]+\*\*)", str(text))
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**") and len(part) > 4
        clean = part[2:-2] if is_bold else part
        run = paragraph.add_run()
        run.text = clean
        run.font.bold = is_bold
        run.font.size = Pt(font_size_pt)
        if font_name:
            run.font.name = font_name
        if text_color:
            run.font.color.rgb = text_color


def normalize_bullet_item(item: Any) -> tuple[str, int, str | None]:
    if isinstance(item, dict):
        return str(item.get("text", "")), int(item.get("level", 0)), item.get("bold_prefix")
    return str(item), 0, None


def fit_body_font_size(
    items: list[tuple[str, int, str | None]],
    box_w_in: float,
    box_h_in: float,
    target_pt: float,
    min_pt: float = 12.0,
    space_after_pt: float = 7.0,
) -> tuple[float, bool]:
    """Adjust font size down within [min_pt, target_pt] if estimated lines overflow box height."""
    pt = float(target_pt)
    adjusted = False
    while pt > min_pt:
        paras = [((f"{bp}: {txt}" if bp else txt), pt, space_after_pt) for txt, _, bp in items]
        est_h = estimate_text_height_in(paras, max(1.0, box_w_in))
        if est_h <= box_h_in * 0.96:
            return pt, adjusted
        pt -= 1.0
        adjusted = True
    return max(min_pt, pt), adjusted


def populate_bullet_frame(
    shape: Any,
    bullets: list[Any],
    box_w_in: float,
    box_h_in: float,
    target_pt: float,
    font_name: str | None,
    space_after_pt: float = 7.0,
    text_color: RGBColor | None = None,
    min_pt: float = 12.0,
) -> dict[str, Any]:
    norm_items = [normalize_bullet_item(b) for b in bullets if str(b).strip()]
    if not norm_items:
        return {"count": 0, "font_pt": target_pt, "auto_fitted": False}
    chosen_pt, auto_fitted = fit_body_font_size(norm_items, box_w_in, box_h_in, target_pt, min_pt=min_pt, space_after_pt=space_after_pt)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for idx, (text, level, bold_prefix) in enumerate(norm_items):
        para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        para.level = max(0, min(2, level))
        para.space_after = Pt(space_after_pt)
        para.line_spacing = 1.18
        apply_runs_with_bold_leadin(
            para,
            text=text,
            font_size_pt=chosen_pt,
            font_name=font_name,
            text_color=text_color,
            bold_prefix=bold_prefix,
        )
    return {"count": len(norm_items), "font_pt": chosen_pt, "auto_fitted": auto_fitted}


def set_shape_box(shape: Any, box: dict[str, float]) -> None:
    shape.left = Inches(float(box["x"]))
    shape.top = Inches(float(box["y"]))
    shape.width = Inches(float(box["w"]))
    shape.height = Inches(float(box["h"]))


def safe_zone_for_slide(slide: Any, prs: Presentation) -> dict[str, float]:
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    phs = [
        {
            "type_name": str(s.placeholder_format.type).split(".")[-1].split(" ")[0],
            "x": s.left / EMU_PER_INCH,
            "y": s.top / EMU_PER_INCH,
            "w": s.width / EMU_PER_INCH,
            "h": s.height / EMU_PER_INCH,
        }
        for s in slide.placeholders
    ]
    return compute_safe_zone(w_in, h_in, phs)


def add_picture_contain_and_caption(
    slide: Any,
    image_path: Path,
    box: dict[str, float],
    caption: str | None,
    font_name: str | None,
    max_bottom_in: float,
    crop_allowed: bool = False,
) -> dict[str, Any]:
    """Place image preserving aspect ratio, then anchor editable caption to rendered bottom."""
    with Image.open(image_path) as im:
        px_w, px_h = im.size
    img_ratio = px_w / max(1, px_h)

    x, y, w, h = float(box["x"]), float(box["y"]), float(box["w"]), float(box["h"])
    caption_h_reserve = 0.36 if caption else 0.0
    avail_h = max(0.6, min(h, max_bottom_in - y) - caption_h_reserve)

    if crop_allowed:
        act_x, act_y, act_w, act_h = x, y, w, avail_h
    else:
        box_ratio = w / max(0.1, avail_h)
        if img_ratio > box_ratio:
            act_w = w
            act_h = w / img_ratio
        else:
            act_h = avail_h
            act_w = avail_h * img_ratio
        act_x = x + (w - act_w) / 2.0
        act_y = y + max(0.0, (avail_h - act_h) / 2.0)

    pic = slide.shapes.add_picture(str(image_path), Inches(act_x), Inches(act_y), Inches(act_w), Inches(act_h))
    if caption:
        cap_y = min(max_bottom_in - 0.30, act_y + act_h + 0.04)
        cap_h = max(0.24, min(0.36, max_bottom_in - cap_y))
        cap_box = slide.shapes.add_textbox(Inches(x), Inches(cap_y), Inches(w), Inches(cap_h))
        tf = cap_box.text_frame
        tf.word_wrap = True
        tf.margin_top = Pt(1)
        tf.margin_bottom = Pt(1)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = caption
        r.font.size = Pt(9.5)
        r.font.italic = True
        if font_name:
            r.font.name = font_name
        r.font.color.rgb = RGBColor(75, 85, 99)

    return {
        "rendered_box": {"x": round(act_x, 3), "y": round(act_y, 3), "w": round(act_w, 3), "h": round(act_h, 3)},
        "px_size": [px_w, px_h],
        "shape_name": pic.name,
    }


def add_native_table(
    slide: Any,
    table_spec: dict[str, Any],
    box: dict[str, float],
    theme_colors: dict[str, str],
    font_name: str | None,
) -> None:
    headers = [str(h) for h in table_spec.get("headers", [])]
    rows = [[str(c) for c in row] for row in table_spec.get("rows", [])]
    if not headers and not rows:
        return
    n_cols = len(headers) if headers else len(rows[0])
    n_rows = len(rows) + (1 if headers else 0)
    caption = table_spec.get("caption") or table_spec.get("source_ref")
    cap_reserve = 0.34 if caption else 0.0
    tbl_h = max(0.9, float(box["h"]) - cap_reserve)

    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(box["x"]), Inches(box["y"]), Inches(box["w"]), Inches(tbl_h))
    table = tbl_shape.table

    col_widths = table_spec.get("col_widths")
    if isinstance(col_widths, list) and len(col_widths) == n_cols:
        total = sum(float(v) for v in col_widths) or 1.0
        for ci, cw in enumerate(col_widths):
            table.columns[ci].width = Inches(float(box["w"]) * float(cw) / total)

    accent_rgb = hex_to_rgb_tuple(theme_colors.get("accent1") or theme_colors.get("dk2"), (31, 78, 121))
    header_text_rgb = RGBColor(255, 255, 255) if relative_luminance(accent_rgb) < 0.55 else RGBColor(20, 25, 35)
    highlight_rows = set(int(i) for i in table_spec.get("highlight_rows", []))
    cell_font_pt = float(table_spec.get("font_size", 11.5 if n_rows <= 7 else 10.5))

    row_offset = 0
    if headers:
        for ci, htxt in enumerate(headers):
            cell = table.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*accent_rgb)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = htxt
            r.font.bold = True
            r.font.size = Pt(cell_font_pt)
            r.font.color.rgb = header_text_rgb
            if font_name:
                r.font.name = font_name
        row_offset = 1

    for ri, row in enumerate(rows):
        is_hi = ri in highlight_rows
        bg = RGBColor(232, 240, 252) if is_hi else (RGBColor(246, 248, 251) if ri % 2 == 1 else RGBColor(255, 255, 255))
        for ci in range(n_cols):
            val = row[ci] if ci < len(row) else ""
            cell = table.cell(ri + row_offset, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.bold = is_hi
            r.font.size = Pt(cell_font_pt)
            r.font.color.rgb = RGBColor(30, 35, 45)
            if font_name:
                r.font.name = font_name

    if caption:
        cap_y = float(box["y"]) + tbl_h + 0.04
        cap_shape = slide.shapes.add_textbox(Inches(box["x"]), Inches(cap_y), Inches(box["w"]), Inches(0.30))
        p = cap_shape.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = caption
        r.font.size = Pt(9.5)
        r.font.italic = True
        r.font.color.rgb = RGBColor(75, 85, 99)
        if font_name:
            r.font.name = font_name


def add_callout_banner(
    slide: Any,
    text: str,
    box: dict[str, float],
    theme_colors: dict[str, str],
    font_name: str | None,
) -> None:
    accent = hex_to_rgb_tuple(theme_colors.get("accent1") or theme_colors.get("dk2"), (31, 78, 121))
    # Soft tint derived from theme accent
    tint = RGBColor(min(255, int(accent[0] * 0.14 + 220)), min(255, int(accent[1] * 0.14 + 220)), min(255, int(accent[2] * 0.14 + 220)))
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(box["x"]), Inches(box["y"]), Inches(box["w"]), Inches(box["h"]))
    shape.fill.solid()
    shape.fill.fore_color.rgb = tint
    shape.line.color.rgb = RGBColor(*accent)
    shape.line.width = Pt(1.25)
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.16)
    tf.margin_right = Inches(0.16)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    apply_runs_with_bold_leadin(p, text, font_size_pt=12.5, font_name=font_name, text_color=RGBColor(25, 35, 50))


def add_metric_cards(
    slide: Any,
    metrics: list[dict[str, Any]],
    box: dict[str, float],
    theme_colors: dict[str, str],
    font_name: str | None,
) -> None:
    if not metrics:
        return
    n = len(metrics)
    gap = 0.18
    card_w = (float(box["w"]) - gap * (n - 1)) / n
    accent = hex_to_rgb_tuple(theme_colors.get("accent1") or theme_colors.get("dk2"), (31, 78, 121))
    for idx, m in enumerate(metrics):
        cx = float(box["x"]) + idx * (card_w + gap)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(box["y"]), Inches(card_w), Inches(box["h"]))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(245, 248, 252)
        card.line.color.rgb = RGBColor(*accent)
        card.line.width = Pt(1.0)
        tf = card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = str(m.get("value", ""))
        r1.font.bold = True
        r1.font.size = Pt(20)
        r1.font.color.rgb = RGBColor(*accent)
        if font_name:
            r1.font.name = font_name
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        lbl = str(m.get("label", ""))
        if m.get("unit_or_context"):
            lbl += f" ({m['unit_or_context']})"
        r2.text = lbl
        r2.font.size = Pt(10.5)
        r2.font.color.rgb = RGBColor(55, 65, 81)
        if font_name:
            r2.font.name = font_name


def format_speaker_notes(slide_spec: dict[str, Any]) -> tuple[str, str]:
    """Return (full_notes_for_pptx, spoken_only_text_for_overlap_check)."""
    notes = slide_spec.get("notes", "")
    spoken_parts: list[str] = []
    if isinstance(notes, dict):
        ordered = [
            ("spoken_opening", "Opening"),
            ("claim_elaboration", "Claim & Context"),
            ("key_emphasis", "Key Emphasis"),
            ("limitations_and_conditions", "Conditions / Limitations"),
            ("transition", "Transition"),
            ("qa_backup", "Q&A Backup"),
            ("time_cue", "Timing Cue"),
            ("text", "Notes"),
        ]
        for key, label in ordered:
            if notes.get(key):
                spoken_parts.append(f"{label}: {notes[key]}")
    elif isinstance(notes, str) and notes.strip():
        spoken_parts.append(notes.strip())

    spoken_text = "\n".join(spoken_parts).strip()
    evidence_lines: list[str] = []
    for ev in slide_spec.get("evidence", []):
        pieces = [
            str(ev.get("file", "")).strip(),
            str(ev.get("locator", "")).strip(),
            str(ev.get("figure_or_table", "")).strip(),
            str(ev.get("evidence_type", "")).strip(),
            str(ev.get("attribution", "")).strip(),
        ]
        line = " | ".join(p for p in pieces if p)
        if line:
            evidence_lines.append(f"- {line}")

    full_sections = []
    if spoken_text:
        full_sections.append(spoken_text)
    if evidence_lines:
        full_sections.append("[Evidence]\n" + "\n".join(evidence_lines))
    if slide_spec.get("uncertainties"):
        full_sections.append("[Uncertainties]\n" + "\n".join(f"- {u}" for u in slide_spec["uncertainties"]))
    return "\n\n".join(full_sections).strip(), spoken_text


def write_notes_to_slide(slide: Any, full_notes: str) -> dict[str, Any]:
    if not full_notes:
        return {"status": "missing"}
    try:
        frame = slide.notes_slide.notes_text_frame
        frame.text = full_notes
        return {"status": "written", "chars": len(full_notes)}
    except Exception as exc:
        return {"status": "failed", "error": str(exc)}


def populate_footer_placeholders(slide: Any, footer_text: str | None, slide_number: int) -> None:
    for shape in slide.placeholders:
        ptype = shape.placeholder_format.type
        if ptype == PP_PLACEHOLDER.FOOTER and footer_text:
            shape.text = footer_text
        elif ptype == PP_PLACEHOLDER.SLIDE_NUMBER:
            shape.text = str(slide_number)


def cleanup_unused_placeholders(slide: Any, populated_ph_idxs: set[int]) -> int:
    removed = 0
    for shape in list(slide.placeholders):
        ptype = shape.placeholder_format.type
        if ptype in {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER}:
            continue
        if shape.placeholder_format.idx in populated_ph_idxs:
            continue
        # Remove unpopulated content/body/subtitle/picture placeholders to prevent ghost prompts
        if ptype in CONTENT_PH_TYPES or not getattr(shape, "text", "").strip():
            remove_shape_element(shape)
            removed += 1
    return removed


def compute_content_layout_boxes(
    safe: dict[str, float],
    has_bullets: bool,
    n_figures: int,
    has_table: bool,
    has_callout: bool,
    has_metrics: bool,
) -> dict[str, Any]:
    """Compute non-overlapping boxes inside safe zone."""
    x, y, w, h = safe["x"], safe["y"], safe["w"], safe["h"]
    callout_h = 0.56 if has_callout else 0.0
    metrics_h = 0.95 if has_metrics else 0.0
    reserve_bottom = callout_h + metrics_h + (0.12 if has_callout else 0.0) + (0.12 if has_metrics else 0.0)
    main_h = max(1.6, h - reserve_bottom)

    boxes: dict[str, Any] = {}
    if has_metrics:
        boxes["metrics"] = {"x": x, "y": y, "w": w, "h": metrics_h}
        y_main = y + metrics_h + 0.12
        main_h = max(1.4, h - reserve_bottom)
    else:
        y_main = y

    if has_callout:
        boxes["callout"] = {"x": x, "y": y_main + main_h + 0.12, "w": w, "h": callout_h}

    if n_figures > 0 and has_bullets:
        left_w = round(w * 0.43, 3)
        gap = 0.24
        right_x = round(x + left_w + gap, 3)
        right_w = round(w - left_w - gap, 3)
        boxes["body"] = {"x": x, "y": y_main, "w": left_w, "h": main_h}
        if n_figures == 1:
            boxes["figures"] = [{"x": right_x, "y": y_main, "w": right_w, "h": main_h}]
        else:
            fig_h = (main_h - 0.14 * (n_figures - 1)) / n_figures
            boxes["figures"] = [
                {"x": right_x, "y": round(y_main + i * (fig_h + 0.14), 3), "w": right_w, "h": round(fig_h, 3)}
                for i in range(n_figures)
            ]
    elif n_figures > 0:
        if n_figures == 1:
            boxes["figures"] = [{"x": x, "y": y_main, "w": w, "h": main_h}]
        else:
            gap = 0.22
            fig_w = (w - gap * (n_figures - 1)) / n_figures
            boxes["figures"] = [
                {"x": round(x + i * (fig_w + gap), 3), "y": y_main, "w": round(fig_w, 3), "h": main_h}
                for i in range(n_figures)
            ]
    elif has_table and has_bullets:
        top_h = round(main_h * 0.36, 3)
        boxes["body"] = {"x": x, "y": y_main, "w": w, "h": top_h}
        boxes["table"] = {"x": x, "y": round(y_main + top_h + 0.14, 3), "w": w, "h": round(main_h - top_h - 0.14, 3)}
    elif has_table:
        boxes["table"] = {"x": x, "y": y_main, "w": w, "h": main_h}
    else:
        boxes["body"] = {"x": x, "y": y_main, "w": w, "h": main_h}
    return boxes


def resolve_source_asset(source_root: Path | None, raw_path: str) -> Path:
    candidate = Path(raw_path)
    if candidate.is_file():
        return candidate.resolve()
    if source_root is not None:
        try:
            resolved = safe_resolve(source_root, raw_path)
            if resolved.is_file():
                return resolved
        except ValueError:
            pass
    raise FileNotFoundError(f"Asset file not found: {raw_path} (source_root={source_root})")


def populate_slide(
    slide: Any,
    prs: Presentation,
    slide_spec: dict[str, Any],
    plan: dict[str, Any],
    source_root: Path | None,
    theme_colors: dict[str, str],
    theme_fonts: dict[str, Any],
    installed_fonts: dict[str, Any],
    substitutions: list[dict[str, str]],
    slide_idx: int,
    is_edit_mode: bool,
) -> dict[str, Any]:
    populated_ph_idxs: set[int] = set()
    auto_fit_events: list[str] = []
    safe = safe_zone_for_slide(slide, prs)

    # Determine effective fonts
    req_title_font = slide_spec.get("title_font") or plan.get("title_font") or theme_fonts.get("major_latin")
    req_body_font = slide_spec.get("font_family") or plan.get("font_family") or theme_fonts.get("minor_latin")

    title_text = str(slide_spec.get("title", "")).strip()
    title_font = resolve_font_for_text(title_text, req_title_font, installed_fonts, substitutions)
    body_sample = " ".join(
        [str(slide_spec.get("subtitle", "")), str(slide_spec.get("callout", ""))]
        + [normalize_bullet_item(b)[0] for b in slide_spec.get("bullets", [])]
        + [str(slide_spec.get("table", ""))]
    )
    body_font = resolve_font_for_text(body_sample, req_body_font, installed_fonts, substitutions)

    # 1. Title
    if title_text:
        if slide.shapes.title is not None:
            t_shape = slide.shapes.title
            populated_ph_idxs.add(t_shape.placeholder_format.idx)
            t_w_in = max(2.0, t_shape.width / EMU_PER_INCH)
            t_h_in = max(0.45, t_shape.height / EMU_PER_INCH)
            req_title_pt = float(slide_spec.get("title_size", plan.get("title_font_size", 26 if slide_spec.get("role") != "cover" else 34)))
            # Shrink title slightly if multi-line overflow risk
            t_pt = req_title_pt
            while t_pt > 18.0 and estimate_text_lines(title_text, t_w_in, t_pt) * (t_pt * 1.15 / 72.0) > t_h_in * 0.95:
                t_pt -= 1.5
            if t_pt < req_title_pt:
                auto_fit_events.append(f"title_pt {req_title_pt}->{t_pt}")
            tf = t_shape.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = title_text
            r.font.bold = True
            r.font.size = Pt(t_pt)
            if title_font:
                r.font.name = title_font
        else:
            tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(prs.slide_width / EMU_PER_INCH - 1.1), Inches(0.75))
            p = tb.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = title_text
            r.font.bold = True
            r.font.size = Pt(float(slide_spec.get("title_size", plan.get("title_font_size", 26))))
            if title_font:
                r.font.name = title_font

    # 2. Cover / divider subtitle
    role = slide_spec.get("role", "content")
    subtitle = slide_spec.get("subtitle")
    if subtitle and role in {"cover", "divider", "section_divider"}:
        sub_ph = next(
            (s for s in slide.placeholders if s.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE and s != slide.shapes.title),
            None,
        )
        if sub_ph is None:
            sub_ph = next(
                (s for s in slide.placeholders if s.placeholder_format.type in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT} and s != slide.shapes.title),
                None,
            )
        if sub_ph is not None:
            populated_ph_idxs.add(sub_ph.placeholder_format.idx)
            tf = sub_ph.text_frame
            tf.clear()
            tf.word_wrap = True
            for li, line in enumerate(str(subtitle).splitlines()):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                r = p.add_run()
                r.text = line
                r.font.size = Pt(float(slide_spec.get("subtitle_size", 16)))
                if body_font:
                    r.font.name = body_font
        else:
            tb = slide.shapes.add_textbox(Inches(safe["x"]), Inches(safe["y"] + 0.2), Inches(safe["w"]), Inches(1.4))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = str(subtitle)
            r.font.size = Pt(float(slide_spec.get("subtitle_size", 16)))
            if body_font:
                r.font.name = body_font

    # 3. Columns layout (two-column comparison / pros-cons / limitations)
    columns = slide_spec.get("columns", [])
    bullets = slide_spec.get("bullets", [])
    figures = slide_spec.get("figures", [])
    table_spec = slide_spec.get("table")
    callout = slide_spec.get("callout")
    metrics = slide_spec.get("metrics", [])

    body_target_pt = float(slide_spec.get("font_size", plan.get("body_font_size", 16)))
    body_phs = [s for s in slide.placeholders if s.placeholder_format.type in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT} and s != slide.shapes.title]

    if columns:
        n_cols = len(columns)
        gap = 0.28
        col_w = (safe["w"] - gap * (n_cols - 1)) / n_cols
        col_h = safe["h"] - (0.68 if callout else 0.0)
        for ci, col in enumerate(columns):
            cx = safe["x"] + ci * (col_w + gap)
            cbox = col.get("box") or {"x": cx, "y": safe["y"], "w": col_w, "h": col_h}
            if ci < len(body_phs) and not is_edit_mode and not col.get("box"):
                ph = body_phs[ci]
                populated_ph_idxs.add(ph.placeholder_format.idx)
                set_shape_box(ph, cbox)
                target_shape = ph
            else:
                target_shape = slide.shapes.add_textbox(Inches(cbox["x"]), Inches(cbox["y"]), Inches(cbox["w"]), Inches(cbox["h"]))
            col_items = []
            if col.get("heading"):
                col_items.append({"text": "", "bold_prefix": str(col["heading"])})
            col_items.extend(col.get("bullets", []))
            res = populate_bullet_frame(target_shape, col_items, cbox["w"], cbox["h"], body_target_pt, body_font)
            if res["auto_fitted"]:
                auto_fit_events.append(f"col{ci}_pt->{res['font_pt']}")
            if col.get("figure"):
                fig = col["figure"]
                fig_path = resolve_source_asset(source_root, fig["path"])
                fig_box = fig.get("box") or {"x": cbox["x"], "y": cbox["y"] + (1.8 if col_items else 0.0), "w": cbox["w"], "h": max(1.2, cbox["h"] - (1.8 if col_items else 0.0))}
                cap_txt = fig.get("caption") or fig.get("source_ref")
                add_picture_contain_and_caption(slide, fig_path, fig_box, cap_txt, body_font, safe["y"] + safe["h"], bool(fig.get("crop_allowed", False)))
        if callout:
            add_callout_banner(slide, str(callout), {"x": safe["x"], "y": safe["y"] + col_h + 0.12, "w": safe["w"], "h": 0.54}, theme_colors, body_font)
    elif role not in {"cover", "divider", "section_divider"} or bullets or figures or table_spec:
        boxes = compute_content_layout_boxes(safe, bool(bullets), len(figures), bool(table_spec), bool(callout), bool(metrics))
        if metrics and "metrics" in boxes:
            add_metric_cards(slide, metrics, boxes["metrics"], theme_colors, body_font)
        if bullets:
            b_box = slide_spec.get("body_box") or boxes["body"]
            if body_phs and not is_edit_mode:
                ph = body_phs[0]
                populated_ph_idxs.add(ph.placeholder_format.idx)
                set_shape_box(ph, b_box)
                target_shape = ph
            elif body_phs and is_edit_mode:
                ph = body_phs[0]
                populated_ph_idxs.add(ph.placeholder_format.idx)
                target_shape = ph
                b_box = {"x": ph.left / EMU_PER_INCH, "y": ph.top / EMU_PER_INCH, "w": ph.width / EMU_PER_INCH, "h": ph.height / EMU_PER_INCH}
            else:
                target_shape = slide.shapes.add_textbox(Inches(b_box["x"]), Inches(b_box["y"]), Inches(b_box["w"]), Inches(b_box["h"]))
            res = populate_bullet_frame(target_shape, bullets, float(b_box["w"]), float(b_box["h"]), body_target_pt, body_font)
            if res["auto_fitted"]:
                auto_fit_events.append(f"body_pt->{res['font_pt']}")
        if table_spec:
            t_box = table_spec.get("box") or boxes["table"]
            add_native_table(slide, table_spec, t_box, theme_colors, body_font)
        if figures:
            max_bottom = safe["y"] + safe["h"] - (0.68 if callout else 0.0)
            for fi, fig in enumerate(figures):
                fig_path = resolve_source_asset(source_root, fig["path"])
                f_box = fig.get("box") or boxes["figures"][fi]
                cap = fig.get("caption") or ""
                sref = fig.get("source_ref") or ""
                tag = ""
                if fig.get("evidence_type") == "method_schematic":
                    tag = "[Schematic] "
                elif fig.get("attribution") == "prior_work":
                    tag = "[Prior Work] "
                cap_display = f"{tag}{cap}".strip()
                if sref and sref.lower() not in cap_display.lower():
                    cap_display = f"{cap_display} ({sref})" if cap_display else sref
                add_picture_contain_and_caption(
                    slide,
                    fig_path,
                    f_box,
                    cap_display or None,
                    body_font,
                    max_bottom_in=max_bottom,
                    crop_allowed=bool(fig.get("crop_allowed", False)),
                )
        if callout and "callout" in boxes:
            add_callout_banner(slide, str(callout), boxes["callout"], theme_colors, body_font)

    # 4. Footers & placeholder cleanup
    populate_footer_placeholders(slide, slide_spec.get("footer") or plan.get("footer"), slide_idx + 1)
    removed_phs = 0 if is_edit_mode else cleanup_unused_placeholders(slide, populated_ph_idxs)

    # 5. Speaker notes
    full_notes, spoken_only = format_speaker_notes(slide_spec)
    notes_res = write_notes_to_slide(slide, full_notes)

    return {
        "slide_index": slide_idx,
        "slide_number": slide_idx + 1,
        "title": title_text,
        "role": role,
        "layout": slide.slide_layout.name,
        "removed_unused_placeholders": removed_phs,
        "auto_fit_events": auto_fit_events,
        "notes_status": notes_res.get("status"),
        "spoken_notes_chars": len(spoken_only),
        "changes": slide_spec.get("changes", ["populated slide from plan"]),
    }


def build_deck(
    plan: dict[str, Any],
    template_path: str | Path | None,
    out_dir: str | Path,
    source_root: str | Path | None = None,
    deck_name: str = "deck.pptx",
) -> dict[str, Any]:
    out_path = Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)
    src_root = Path(source_root).resolve() if source_root else None

    uncertainties = list(plan.get("uncertainties", []))
    if template_path and Path(template_path).is_file():
        tpl_path = Path(template_path).resolve()
        prs = Presentation(tpl_path)
        theme = parse_ooxml_theme_from_pptx(tpl_path)
        tpl_sha = sha256_file(tpl_path)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        theme = {"colors": {}, "fonts": {}}
        tpl_path = None
        tpl_sha = None
        uncertainties.append("No template .pptx provided; created fallback 16:9 presentation.")

    installed_fonts = discover_installed_fonts()
    substitutions: list[dict[str, str]] = []
    mode = plan.get("mode", "create")
    change_records: list[dict[str, Any]] = []

    if mode != "edit":
        removed_sample_slides = clear_all_slides(prs)
        for idx, slide_spec in enumerate(plan.get("slides", [])):
            layout = resolve_layout(prs, slide_spec.get("layout"), slide_spec.get("role"))
            slide = prs.slides.add_slide(layout)
            rec = populate_slide(
                slide,
                prs,
                slide_spec,
                plan,
                src_root,
                theme.get("colors", {}),
                theme.get("fonts", {}),
                installed_fonts,
                substitutions,
                idx,
                is_edit_mode=False,
            )
            change_records.append(rec)
    else:
        removed_sample_slides = 0
        for p_idx, slide_spec in enumerate(plan.get("slides", [])):
            target_idx = int(slide_spec.get("index", p_idx))
            if target_idx < 0 or target_idx >= len(prs.slides):
                raise IndexError(f"Edit mode slide index out of range: {target_idx}")
            rec = populate_slide(
                prs.slides[target_idx],
                prs,
                slide_spec,
                plan,
                src_root,
                theme.get("colors", {}),
                theme.get("fonts", {}),
                installed_fonts,
                substitutions,
                target_idx,
                is_edit_mode=True,
            )
            change_records.append(rec)

    deck_file = out_path / deck_name
    prs.save(deck_file)

    # Export evidence_map.json
    ev_slides = []
    notes_md_lines = [f"# Speaker Notes ({plan.get('case_id', 'academic-talk')})", ""]
    cum_sec = 0.0
    for idx, s in enumerate(plan.get("slides", [])):
        s_idx = s.get("index", idx) if mode == "edit" else idx
        sec = float(s.get("time_seconds") or 0)
        start_mm, start_ss = divmod(int(cum_sec), 60)
        cum_sec += sec
        end_mm, end_ss = divmod(int(cum_sec), 60)
        ev_slides.append(
            {
                "slide_index": s_idx,
                "slide_number": s_idx + 1,
                "title": s.get("title", ""),
                "claim": s.get("claim", s.get("title", "")),
                "role": s.get("role", "content"),
                "time_seconds": s.get("time_seconds"),
                "evidence": s.get("evidence", []),
                "figures": [
                    {
                        "path": f.get("path"),
                        "source_ref": f.get("source_ref"),
                        "caption": f.get("caption"),
                        "evidence_type": f.get("evidence_type"),
                        "attribution": f.get("attribution"),
                    }
                    for f in s.get("figures", [])
                ],
                "has_table": bool(s.get("table")),
                "uncertainties": s.get("uncertainties", []),
            }
        )
        full_notes, _ = format_speaker_notes(s)
        notes_md_lines.append(f"## Slide {s_idx + 1}: {s.get('title', '')} [{start_mm:02d}:{start_ss:02d} - {end_mm:02d}:{end_ss:02d}]")
        notes_md_lines.append(full_notes or "_No notes._")
        notes_md_lines.append("")

    evidence_map = {
        "case_id": plan.get("case_id"),
        "audience": plan.get("audience"),
        "goal": plan.get("goal"),
        "duration_minutes": plan.get("duration_minutes"),
        "template": {"path": str(tpl_path) if tpl_path else None, "sha256": tpl_sha},
        "slides": ev_slides,
        "uncertainties": uncertainties,
        "generated_at": utc_now(),
    }
    ev_path = write_json(out_path / "evidence_map.json", evidence_map)
    cl_path = write_json(
        out_path / "change_log.json",
        {
            "case_id": plan.get("case_id"),
            "mode": mode,
            "removed_template_sample_slides": removed_sample_slides,
            "font_substitutions": substitutions,
            "slide_records": change_records,
            "user_change_log": plan.get("change_log", []),
            "generated_at": utc_now(),
        },
    )
    notes_md_path = out_path / "speaker_notes.md"
    notes_md_path.write_text("\n".join(notes_md_lines), encoding="utf-8")

    manifest = {
        "status": "completed_with_warnings" if uncertainties else "completed",
        "case_id": plan.get("case_id"),
        "slide_count": len(prs.slides),
        "deck_path": str(deck_file),
        "deck_sha256": sha256_file(deck_file),
        "evidence_map_path": str(ev_path),
        "change_log_path": str(cl_path),
        "speaker_notes_path": str(notes_md_path),
        "font_substitutions": substitutions,
        "uncertainties": uncertainties,
        "built_at": utc_now(),
    }
    write_json(out_path / "build_manifest.json", manifest)
    return manifest


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    b = sub.add_parser("build")
    b.add_argument("--plan", required=True)
    b.add_argument("--template")
    b.add_argument("--source-root")
    b.add_argument("--out", required=True)
    b.add_argument("--deck-name", default="deck.pptx")
    args = parser.parse_args(argv)

    plan = read_json(args.plan)
    manifest = build_deck(plan, args.template, args.out, args.source_root, args.deck_name)
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
