#!/usr/bin/env python3
"""Shared utilities for the paper-to-academic-slides Skill.

Pure Python 3.9+ stdlib helpers for safe path resolution, hashing, CJK/Latin
font discovery, CJK-aware text wrapping estimation, numeric token extraction,
speaker-note duplication tokenization, and OOXML theme parsing.
"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

CJK_CHAR_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff\u3000-\u303f\uff00-\uffef]")

COMMON_CJK_FONTS = [
    "Noto Sans CJK SC",
    "Noto Sans SC",
    "Noto Serif CJK SC",
    "Source Han Sans SC",
    "Source Han Sans CN",
    "WenQuanYi Micro Hei",
    "WenQuanYi Zen Hei",
    "PingFang SC",
    "Hiragino Sans GB",
    "Microsoft YaHei",
    "SimHei",
    "SimSun",
    "Songti SC",
    "Heiti SC",
    "Droid Sans Fallback",
    "Arial Unicode MS",
]

COMMON_LATIN_FONTS = [
    "Calibri",
    "Arial",
    "Helvetica",
    "Liberation Sans",
    "DejaVu Sans",
    "Carlito",
    "Noto Sans",
    "Times New Roman",
    "Liberation Serif",
    "DejaVu Serif",
]

NUMERIC_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?:[±+\-−~≈<>≤≥]?\s*\d+(?:,\d{3})*(?:\.\d+)?(?:[eE][+\-]?\d+)?)"
    r"(?:\s*(?:%|×|x|X|fold|pp|bp|ms|s|min|h|Hz|kHz|MHz|GHz|nm|μm|um|mm|cm|m|km|"
    r"mg|g|kg|mL|L|μL|uL|mol|mM|μM|uM|nM|K|°C|℃|eV|meV|keV|MeV|GeV|V|mV|A|mA|"
    r"W|mW|kW|Pa|kPa|MPa|GPa|M|B|K|fps|tokens|params))?"
)

FIG_TABLE_REF_RE = re.compile(
    r"(?i)\b(Fig(?:ure)?\.?\s*S?\d+[A-Za-z]?|Table\s*S?\d+|Tab\.?\s*S?\d+|"
    r"Supp(?:lementary)?\.?\s*(?:Fig(?:ure)?|Table)\.?\s*\d+)\b"
    r"|(图\s*S?\d+[A-Za-z]?|表\s*S?\d+|附图\s*\d+|附表\s*\d+)"
)


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def read_json(path: str | Path) -> Any:
    with Path(path).open("r", encoding="utf-8") as handle:
        return json.load(handle)


def write_json(path: str | Path, payload: Any) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    return target


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def safe_resolve(base_dir: str | Path, raw_path: str | Path) -> Path:
    """Resolve raw_path safely inside base_dir, raising ValueError on escape."""
    base = Path(base_dir).resolve()
    candidate = Path(raw_path)
    resolved = candidate.resolve() if candidate.is_absolute() else (base / candidate).resolve()
    try:
        resolved.relative_to(base)
    except ValueError as exc:
        raise ValueError(f"Path escapes allowed root {base}: {raw_path}") from exc
    return resolved


def contains_cjk(text: str) -> bool:
    return bool(text and CJK_CHAR_RE.search(text))


def discover_installed_fonts() -> dict[str, Any]:
    """Query fc-list for installed fonts; degrade cleanly if unavailable."""
    fc_list = shutil.which("fc-list")
    families: list[str] = []
    if fc_list:
        try:
            proc = subprocess.run(
                [fc_list, ":", "family"],
                capture_output=True,
                text=True,
                timeout=10,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout:
                seen = set()
                for raw_line in proc.stdout.splitlines():
                    for part in raw_line.split(","):
                        name = part.strip()
                        if name and name not in seen:
                            seen.add(name)
                            families.append(name)
        except Exception:
            families = []
    lower_map = {name.lower(): name for name in families}
    cjk_available = [f for f in COMMON_CJK_FONTS if f.lower() in lower_map]
    latin_available = [f for f in COMMON_LATIN_FONTS if f.lower() in lower_map]
    return {
        "fc_list_available": bool(fc_list),
        "installed_count": len(families),
        "families": sorted(families),
        "lower_map": lower_map,
        "cjk_available": cjk_available,
        "latin_available": latin_available,
    }


def pick_fallback_font(
    requested_font: str | None,
    has_cjk: bool,
    installed_info: dict[str, Any] | None = None,
) -> tuple[str | None, bool, str]:
    """Keep requested font if installed (and CJK-capable if needed); else pick safe fallback."""
    info = installed_info or discover_installed_fonts()
    lower_map: dict[str, str] = info.get("lower_map", {})
    cjk_available: list[str] = info.get("cjk_available", [])
    latin_available: list[str] = info.get("latin_available", [])

    if not info.get("fc_list_available") or not lower_map:
        if has_cjk and requested_font and not any(k in requested_font.lower() for k in ("cjk", "noto", "han", "pingfang", "yahei", "sim", "song", "hei", "wenquanyi", "unicode")):
            return "Noto Sans CJK SC", True, "fc-list unavailable; selected safe CJK fallback for CJK text"
        return requested_font, False, "fc-list unavailable; kept requested font"

    req_clean = (requested_font or "").strip()
    req_installed = lower_map.get(req_clean.lower()) if req_clean else None
    cjk_capable_names = {f.lower() for f in COMMON_CJK_FONTS}

    if has_cjk:
        if req_installed and (
            req_installed.lower() in cjk_capable_names
            or any(tag in req_installed.lower() for tag in ("cjk", "sc", "cn", "tc", "han", "pingfang", "yahei", "sim", "song", "hei", "wenquanyi", "unicode"))
        ):
            return req_installed, False, "requested CJK-capable font is installed"
        if cjk_available:
            chosen = cjk_available[0]
            reason = f"substituted '{req_clean or 'default'}' -> '{chosen}' for CJK coverage"
            return chosen, chosen.lower() != req_clean.lower(), reason
        return req_installed or req_clean or None, False, "no CJK font found by fc-list; kept original"

    if req_installed:
        return req_installed, False, "requested font is installed"
    if latin_available:
        chosen = latin_available[0]
        if req_clean:
            return chosen, True, f"requested font '{req_clean}' not installed; substituted '{chosen}'"
        return chosen, False, f"selected installed font '{chosen}'"
    return req_clean or None, False, "kept requested font"


def estimate_char_width_em(ch: str) -> float:
    if CJK_CHAR_RE.match(ch):
        return 1.04
    if ch in "WM@%#":
        return 0.78
    if ch.isupper() or ch.isdigit():
        return 0.60
    if ch in "ilI1.,:;|!'` ":
        return 0.34
    return 0.54


def estimate_text_lines(text: str, width_in: float, font_pt: float) -> int:
    """Estimate wrapped line count in a box of width_in (inches) at font_pt."""
    if not text:
        return 0
    usable_pts = max(24.0, (width_in - 0.16) * 72.0)
    total_lines = 0
    for para in str(text).splitlines() or [""]:
        if not para.strip():
            total_lines += 1
            continue
        cur_pts = 0.0
        lines = 1
        tokens = re.findall(r"[\u4e00-\u9fff\u3400-\u4dbf]|[^\s\u4e00-\u9fff\u3400-\u4dbf]+|\s+", para)
        for tok in tokens:
            tok_pts = sum(estimate_char_width_em(c) * font_pt for c in tok)
            if cur_pts > 0 and cur_pts + tok_pts > usable_pts:
                lines += 1
                cur_pts = 0.0 if tok.isspace() else tok_pts
                while cur_pts > usable_pts:
                    lines += 1
                    cur_pts -= usable_pts
            else:
                cur_pts += tok_pts
        total_lines += lines
    return total_lines


def estimate_text_height_in(
    paragraphs: list[tuple[str, float, float]],
    width_in: float,
    line_spacing: float = 1.22,
) -> float:
    """Estimate total rendered text height in inches for [(text, font_pt, space_after_pt), ...]."""
    total_pts = 10.0  # top+bottom internal margin
    for text, font_pt, space_after_pt in paragraphs:
        n_lines = max(1, estimate_text_lines(text, width_in, font_pt))
        total_pts += n_lines * font_pt * line_spacing + space_after_pt
    return total_pts / 72.0


def normalize_numeric_str(raw: str) -> str:
    cleaned = raw.strip().replace(",", "").replace("−", "-")
    match = re.search(r"[+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?", cleaned)
    if not match:
        return cleaned
    num_str = match.group(0)
    try:
        val = float(num_str)
        if val.is_integer() and "e" not in num_str.lower():
            return str(int(val))
        return f"{val:g}"
    except ValueError:
        return num_str


def extract_numeric_tokens(text: str) -> list[dict[str, str]]:
    """Extract numeric tokens (with optional units) for grounding cross-checks."""
    if not text:
        return []
    results = []
    for match in NUMERIC_TOKEN_RE.finditer(text):
        raw = match.group(0).strip()
        norm = normalize_numeric_str(raw)
        # Skip plain small integers like 1, 2, 3 unless accompanied by % or unit or decimal
        has_unit_or_decimal = any(c in raw for c in (".", "%", "×", "e", "E")) or bool(
            re.search(r"[A-Za-z°℃μ]", raw)
        )
        if not has_unit_or_decimal:
            try:
                if abs(float(norm)) < 10:
                    continue
            except ValueError:
                pass
        results.append({"raw": raw, "norm": norm})
    return results


def extract_fig_table_refs(text: str) -> list[str]:
    """Extract normalized figure/table references such as 'fig 2', 'table 1', '图 3'."""
    if not text:
        return []
    refs: list[str] = []
    for m in FIG_TABLE_REF_RE.finditer(text):
        raw = (m.group(1) or m.group(2) or "").strip()
        if not raw:
            continue
        low = raw.lower()
        if "图" in raw:
            num = re.search(r"s?\d+", low)
            kind = "附图" if "附" in raw else "图"
            if num:
                refs.append(f"{kind} {num.group(0)}")
        elif "表" in raw:
            num = re.search(r"s?\d+", low)
            kind = "附表" if "附" in raw else "表"
            if num:
                refs.append(f"{kind} {num.group(0)}")
        elif low.startswith("tab"):
            num = re.search(r"s?\d+", low)
            if num:
                refs.append(f"table {num.group(0)}")
        elif "fig" in low:
            num = re.search(r"s?\d+", low)
            prefix = "supp fig" if "supp" in low else "fig"
            if num:
                refs.append(f"{prefix} {num.group(0)}")
    # Deduplicate preserving order
    seen = set()
    out = []
    for r in refs:
        if r not in seen:
            seen.add(r)
            out.append(r)
    return out


def tokenize_for_overlap(text: str) -> set[str]:
    """Mixed Latin word + CJK bigram tokenizer for slide-vs-note duplication checks."""
    if not text:
        return set()
    low = text.lower()
    tokens = set(re.findall(r"[a-z0-9]{2,}", low))
    cjk_runs = re.findall(r"[\u4e00-\u9fff\u3400-\u4dbf]+", low)
    for run in cjk_runs:
        if len(run) == 1:
            tokens.add(run)
        else:
            for idx in range(len(run) - 1):
                tokens.add(run[idx : idx + 2])
    return tokens


def parse_ooxml_theme_from_pptx(pptx_path: str | Path) -> dict[str, Any]:
    """Read theme colors and font scheme from ppt/theme/theme1.xml inside a .pptx."""
    theme: dict[str, Any] = {
        "colors": {},
        "fonts": {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None},
    }
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_names = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
            if not theme_names:
                return theme
            root = ET.fromstring(zf.read(theme_names[0]))
            clr_scheme = root.find(".//a:clrScheme", ns)
            if clr_scheme is not None:
                theme["color_scheme_name"] = clr_scheme.attrib.get("name")
                for slot in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink"):
                    node = clr_scheme.find(f"a:{slot}", ns)
                    if node is None:
                        continue
                    srgb = node.find("a:srgbClr", ns)
                    sys_clr = node.find("a:sysClr", ns)
                    if srgb is not None and srgb.attrib.get("val"):
                        theme["colors"][slot] = "#" + srgb.attrib["val"].upper()
                    elif sys_clr is not None and sys_clr.attrib.get("lastClr"):
                        theme["colors"][slot] = "#" + sys_clr.attrib["lastClr"].upper()
            font_scheme = root.find(".//a:fontScheme", ns)
            if font_scheme is not None:
                theme["font_scheme_name"] = font_scheme.attrib.get("name")
                for kind, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                    fnode = font_scheme.find(f"a:{kind}", ns)
                    if fnode is None:
                        continue
                    latin = fnode.find("a:latin", ns)
                    ea = fnode.find("a:ea", ns)
                    if latin is not None and latin.attrib.get("typeface"):
                        theme["fonts"][f"{prefix}_latin"] = latin.attrib["typeface"]
                    if ea is not None and ea.attrib.get("typeface"):
                        theme["fonts"][f"{prefix}_ea"] = ea.attrib["typeface"] or None
    except Exception as exc:
        theme["parse_error"] = str(exc)
    return theme


def hex_to_rgb_tuple(hex_color: str | None, fallback: tuple[int, int, int] = (31, 58, 95)) -> tuple[int, int, int]:
    if not hex_color or not isinstance(hex_color, str):
        return fallback
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        return fallback
    try:
        return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)
    except ValueError:
        return fallback


def relative_luminance(rgb: tuple[int, int, int]) -> float:
    def chan(c: int) -> float:
        s = c / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = rgb
    return 0.2126 * chan(r) + 0.7152 * chan(g) + 0.0722 * chan(b)
