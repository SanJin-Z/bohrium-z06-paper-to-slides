#!/usr/bin/env python3
"""Inspect a PPTX template or starting deck: dimensions, theme palette/fonts,
masters/layouts, placeholders, safe content zones, role mapping, and font safety.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common_utils import (  # noqa: E402
    discover_installed_fonts,
    parse_ooxml_theme_from_pptx,
    pick_fallback_font,
    sha256_file,
    utc_now,
    write_json,
)

EMU_PER_INCH = 914400.0

ROLE_KEYWORDS = {
    "cover": ("title slide", "cover", "封面", "标题幻灯片"),
    "section_divider": ("section", "divider", "章节", "过渡"),
    "two_column": ("two content", "comparison", "two_column", "两栏", "对比"),
    "content": ("title and content", "content", "标题和内容", "正文"),
    "figure_showcase": ("picture", "caption", "blank", "图片", "空白"),
    "title_only": ("title only", "仅标题"),
}


def extract_placeholder_font(shape: Any) -> dict[str, Any]:
    info: dict[str, Any] = {"font_name": None, "font_size_pt": None}
    if not getattr(shape, "has_text_frame", False):
        return info
    for para in shape.text_frame.paragraphs:
        if para.font.name and not info["font_name"]:
            info["font_name"] = para.font.name
        if para.font.size and not info["font_size_pt"]:
            info["font_size_pt"] = round(para.font.size.pt, 1)
        for run in para.runs:
            if run.font.name and not info["font_name"]:
                info["font_name"] = run.font.name
            if run.font.size and not info["font_size_pt"]:
                info["font_size_pt"] = round(run.font.size.pt, 1)
    return info


def slide_title_text(slide: Any) -> str:
    if slide.shapes.title is not None:
        return slide.shapes.title.text.strip()
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.text.strip():
            return shape.text.strip().splitlines()[0]
    return ""


def compute_safe_zone(width_in: float, height_in: float, placeholders: list[dict[str, Any]]) -> dict[str, float]:
    """Derive non-overlapping safe content coordinates from actual layout placeholders."""
    title_bottom = 0.45
    footer_top = height_in - 0.35
    for ph in placeholders:
        ptype = ph.get("type_name", "")
        top = ph["y"]
        bottom = ph["y"] + ph["h"]
        if "TITLE" in ptype and "SUBTITLE" not in ptype and bottom < height_in * 0.45:
            title_bottom = max(title_bottom, bottom + 0.12)
        if any(tag in ptype for tag in ("FOOTER", "DATE", "SLIDE_NUMBER")) and top > height_in * 0.72:
            footer_top = min(footer_top, top - 0.08)
    left = 0.55
    right = width_in - 0.55
    top = min(title_bottom, height_in * 0.35)
    bottom = max(top + 1.5, footer_top)
    return {
        "x": round(left, 3),
        "y": round(top, 3),
        "w": round(right - left, 3),
        "h": round(bottom - top, 3),
    }


def classify_layout_roles(layouts: list[dict[str, Any]]) -> dict[str, Any]:
    """Recommend best layout indices for standard academic slide roles."""
    recommendations: dict[str, Any] = {}

    def score_layout(layout: dict[str, Any], role: str) -> tuple[int, str]:
        name_low = layout["name"].lower()
        phs = layout["placeholders"]
        body_phs = [p for p in phs if any(t in p["type_name"] for t in ("BODY", "OBJECT", "PICTURE"))]
        has_title = any("TITLE" in p["type_name"] and "SUBTITLE" not in p["type_name"] for p in phs)
        has_sub = any("SUBTITLE" in p["type_name"] for p in phs)
        has_pic = any("PICTURE" in p["type_name"] for p in phs)

        pts = 0
        for kw in ROLE_KEYWORDS.get(role, ()):
            if kw in name_low:
                pts += 40
        if role == "cover":
            if has_title and has_sub:
                pts += 30
            if len(body_phs) == 0:
                pts += 10
        elif role == "section_divider":
            if has_title and len(body_phs) <= 1:
                pts += 15
        elif role == "two_column":
            if len(body_phs) >= 2:
                pts += 35
        elif role == "content":
            if has_title and len(body_phs) == 1:
                pts += 30
            elif has_title and len(body_phs) >= 1:
                pts += 15
        elif role == "figure_showcase":
            if has_pic:
                pts += 25
            elif has_title and len(body_phs) <= 1:
                pts += 12
        elif role == "title_only":
            if has_title and len(body_phs) == 0:
                pts += 30
        return pts, layout["name"]

    for role in ("cover", "section_divider", "content", "two_column", "figure_showcase", "title_only"):
        ranked = sorted(layouts, key=lambda lay: score_layout(lay, role)[0], reverse=True)
        if ranked:
            best = ranked[0]
            recommendations[role] = {"layout_index": best["index"], "layout_name": best["name"]}
    return recommendations


def inspect_template(template_path: str | Path) -> dict[str, Any]:
    path = Path(template_path).resolve()
    prs = Presentation(path)
    width_in = round(prs.slide_width / EMU_PER_INCH, 3)
    height_in = round(prs.slide_height / EMU_PER_INCH, 3)
    ratio = width_in / max(0.1, height_in)
    aspect_label = "16:9" if abs(ratio - 16 / 9) < 0.08 else ("4:3" if abs(ratio - 4 / 3) < 0.08 else f"{ratio:.2f}:1")

    ooxml_theme = parse_ooxml_theme_from_pptx(path)
    fonts_used: set[str] = set()
    for fkey in ("major_latin", "major_ea", "minor_latin", "minor_ea"):
        if ooxml_theme.get("fonts", {}).get(fkey):
            fonts_used.add(ooxml_theme["fonts"][fkey])

    layouts: list[dict[str, Any]] = []
    for idx, layout in enumerate(prs.slide_layouts):
        master_idx = next((i for i, m in enumerate(prs.slide_masters) if layout.slide_master == m), 0)
        phs: list[dict[str, Any]] = []
        for shape in layout.placeholders:
            finfo = extract_placeholder_font(shape)
            if finfo["font_name"]:
                fonts_used.add(finfo["font_name"])
            ph_rec = {
                "idx": shape.placeholder_format.idx,
                "type_name": str(shape.placeholder_format.type).split(".")[-1].split(" ")[0],
                "name": shape.name,
                "x": round(shape.left / EMU_PER_INCH, 3),
                "y": round(shape.top / EMU_PER_INCH, 3),
                "w": round(shape.width / EMU_PER_INCH, 3),
                "h": round(shape.height / EMU_PER_INCH, 3),
                "font_name": finfo["font_name"],
                "font_size_pt": finfo["font_size_pt"],
            }
            phs.append(ph_rec)
        layouts.append(
            {
                "index": idx,
                "name": layout.name,
                "master_index": master_idx,
                "placeholders": phs,
                "safe_zone": compute_safe_zone(width_in, height_in, phs),
            }
        )

    existing_slides: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                for para in shape.text_frame.paragraphs:
                    if para.font.name:
                        fonts_used.add(para.font.name)
                    for run in para.runs:
                        if run.font.name:
                            fonts_used.add(run.font.name)
        has_notes = False
        try:
            has_notes = bool(slide.notes_slide.notes_text_frame.text.strip())
        except Exception:
            pass
        existing_slides.append(
            {
                "index": idx,
                "title": slide_title_text(slide),
                "layout_name": slide.slide_layout.name,
                "shape_count": len(slide.shapes),
                "has_notes": has_notes,
            }
        )

    installed = discover_installed_fonts()
    font_audit: list[dict[str, Any]] = []
    for fname in sorted(fonts_used):
        chosen, substituted, reason = pick_fallback_font(fname, has_cjk=False, installed_info=installed)
        font_audit.append({"font": fname, "installed": not substituted, "fallback": chosen, "note": reason})
    cjk_fallback, _, cjk_reason = pick_fallback_font(ooxml_theme.get("fonts", {}).get("minor_ea"), has_cjk=True, installed_info=installed)

    return {
        "file": str(path),
        "sha256": sha256_file(path),
        "slide_width_inches": width_in,
        "slide_height_inches": height_in,
        "aspect_ratio": aspect_label,
        "master_count": len(prs.slide_masters),
        "layout_count": len(layouts),
        "theme": ooxml_theme,
        "role_recommendations": classify_layout_roles(layouts),
        "layouts": layouts,
        "existing_slides_count": len(existing_slides),
        "existing_slides": existing_slides,
        "font_compatibility": {
            "fc_list_available": installed.get("fc_list_available"),
            "template_fonts": font_audit,
            "recommended_cjk_font": cjk_fallback,
            "cjk_note": cjk_reason,
            "cjk_installed": installed.get("cjk_available", []),
            "latin_installed": installed.get("latin_available", []),
        },
        "inspected_at": utc_now(),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    insp = sub.add_parser("inspect")
    insp.add_argument("--template", required=True)
    insp.add_argument("--out", required=True)
    args = parser.parse_args(argv)

    report = inspect_template(args.template)
    write_json(args.out, report)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
