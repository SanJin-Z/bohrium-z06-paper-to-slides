#!/usr/bin/env python3
"""Scaffold and finalize /app/output/result.json strictly against /input/case.json's
output_contract, merging verified build/audit/render outputs without placeholders.

Subcommands:
  scaffold --case /input/case.json --out /app/work/result_scaffold.json
  finalize --case /input/case.json --draft /app/work/result_draft.json --out /app/output
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common_utils import read_json, sha256_file, utc_now, write_json  # noqa: E402

SCHEMA_META_KEYS = {
    "description",
    "title",
    "$schema",
    "$id",
    "examples",
    "example",
    "additionalProperties",
    "definitions",
    "$defs",
    "version",
}
MISSING = object()
ARTIFACT_KEY_NAMES = {
    "path",
    "file_path",
    "artifact",
    "artifact_path",
    "deck",
    "pptx",
    "editable_deck",
    "editable_source",
    "pdf",
    "png",
    "contact_sheet",
    "evidence_map",
    "change_log",
    "speaker_notes",
    "audit_report",
    "render_report",
}


def extract_field_name(item: Any) -> str | None:
    if isinstance(item, str):
        return item
    if isinstance(item, dict):
        for k in ("name", "key", "field", "path", "id"):
            if isinstance(item.get(k), str):
                return item[k]
    return None


def expected_type(schema: Any) -> str | None:
    if not isinstance(schema, dict):
        return None
    for k in ("type", "value_type", "data_type"):
        if isinstance(schema.get(k), str):
            return schema[k]
    return None


def walk_contract(contract: Any, prefix: str = ""):
    if isinstance(contract, list):
        if contract and isinstance(contract[0], (dict, list)):
            yield from walk_contract(contract[0], prefix + "[]")
        return
    if not isinstance(contract, dict):
        return
    if isinstance(contract.get("properties"), dict):
        req_set = set(contract.get("required", []))
        for name, schema in contract["properties"].items():
            path = f"{prefix}.{name}" if prefix else name
            req = name in req_set or not req_set
            yield path, schema, req
            yield from walk_contract(schema, path)
        return
    if isinstance(contract.get("fields"), (dict, list)):
        fields = contract["fields"]
        pairs = list(fields.items()) if isinstance(fields, dict) else [(extract_field_name(i), i) for i in fields]
        for name, schema in pairs:
            if not name:
                continue
            path = f"{prefix}.{name}" if prefix else name
            req = schema.get("required", True) if isinstance(schema, dict) else True
            yield path, schema, req
            yield from walk_contract(schema, path)
        return
    if isinstance(contract.get("items"), (dict, list)):
        yield from walk_contract(contract["items"], prefix + "[]")
        return
    if any(k in contract for k in ("type", "required", "enum", "const")):
        return
    for name, schema in contract.items():
        if name in SCHEMA_META_KEYS:
            continue
        path = f"{prefix}.{name}" if prefix else name
        req = schema.get("required", True) if isinstance(schema, dict) else True
        yield path, schema, req
        yield from walk_contract(schema, path)


def scaffold_from_contract(contract: Any) -> Any:
    if isinstance(contract, dict) and isinstance(contract.get("properties"), dict):
        return {k: scaffold_from_contract(v) for k, v in contract["properties"].items()}
    if isinstance(contract, dict) and isinstance(contract.get("fields"), (dict, list)):
        fields = contract["fields"]
        if isinstance(fields, dict):
            return {k: scaffold_from_contract(v) for k, v in fields.items()}
        return {extract_field_name(i): scaffold_from_contract(i) for i in fields if extract_field_name(i)}
    if isinstance(contract, dict) and "items" in contract:
        return [scaffold_from_contract(contract["items"])]
    if isinstance(contract, list):
        return [scaffold_from_contract(contract[0])] if contract else []
    if isinstance(contract, dict) and not any(k in contract for k in ("type", "enum", "const", "required", "value_type", "data_type")):
        return {k: scaffold_from_contract(v) for k, v in contract.items() if k not in SCHEMA_META_KEYS}
    exp = expected_type(contract) or "value"
    return f"<REQUIRED:{exp}>"


def get_by_path(obj: Any, path: str) -> Any:
    parts = path.split(".") if path else []

    def visit(cur: Any, rem: list[str]) -> Any:
        if not rem:
            return cur
        part = rem[0]
        is_arr = part.endswith("[]")
        key = part[:-2] if is_arr else part
        if key:
            if not isinstance(cur, dict) or key not in cur:
                return MISSING
            cur = cur[key]
        if is_arr:
            if not isinstance(cur, list):
                return MISSING
            vals = [visit(item, rem[1:]) for item in cur]
            return [v for v in vals if v is not MISSING]
        return visit(cur, rem[1:])

    return visit(obj, parts)


def find_unresolved_placeholders(value: Any, path: str = "result") -> list[str]:
    bad: list[str] = []
    if isinstance(value, dict):
        for k, v in value.items():
            bad.extend(find_unresolved_placeholders(v, f"{path}.{k}"))
    elif isinstance(value, list):
        for idx, item in enumerate(value):
            bad.extend(find_unresolved_placeholders(item, f"{path}[{idx}]"))
    elif isinstance(value, str):
        s = value.strip()
        if s.startswith("<REQUIRED:") or s.upper() in {"TODO", "TBD", "PENDING", "PLACEHOLDER", "<PLACEHOLDER>"}:
            bad.append(path)
    return bad


def type_ok(value: Any, exp: str) -> bool:
    mapping = {
        "object": dict,
        "array": list,
        "string": str,
        "boolean": bool,
        "number": (int, float),
        "integer": int,
        "null": type(None),
        "file": str,
        "path": str,
        "url": str,
    }
    py_t = mapping.get(exp)
    if not py_t:
        return True
    if exp in {"number", "integer"} and isinstance(value, bool):
        return False
    return isinstance(value, py_t)


def collect_artifact_refs(obj: Any, key_path: str = "") -> list[tuple[str, str]]:
    refs: list[tuple[str, str]] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            p = f"{key_path}.{k}" if key_path else k
            if isinstance(v, str) and k.lower() in ARTIFACT_KEY_NAMES:
                refs.append((p, v))
            else:
                refs.extend(collect_artifact_refs(v, p))
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            refs.extend(collect_artifact_refs(item, f"{key_path}[{idx}]"))
    return refs


def merge_auto_discovered_artifacts(draft: dict[str, Any], out_dir: Path) -> dict[str, Any]:
    merged = dict(draft)
    deck_files = sorted(out_dir.glob("*.pptx"))
    deck_path = deck_files[0] if deck_files else None
    if deck_path and not merged.get("editable_deck"):
        merged["editable_deck"] = deck_path.name
    if (out_dir / "evidence_map.json").is_file() and not merged.get("evidence_map"):
        merged["evidence_map"] = "evidence_map.json"
    if (out_dir / "change_log.json").is_file() and not merged.get("change_log"):
        merged["change_log"] = "change_log.json"
    if (out_dir / "speaker_notes.md").is_file() and not merged.get("speaker_notes"):
        merged["speaker_notes"] = "speaker_notes.md"
    if (out_dir / "audit_report.json").is_file() and not merged.get("audit_report"):
        merged["audit_report"] = "audit_report.json"

    render_rep = read_json(out_dir / "render_report.json") if (out_dir / "render_report.json").is_file() else None
    audit_rep = read_json(out_dir / "audit_report.json") if (out_dir / "audit_report.json").is_file() else None
    build_man = read_json(out_dir / "build_manifest.json") if (out_dir / "build_manifest.json").is_file() else None

    if render_rep:
        merged.setdefault("render_report", "render_report.json")
        if render_rep.get("pdf_path") and Path(render_rep["pdf_path"]).is_file():
            merged.setdefault("rendered_pdf", Path(render_rep["pdf_path"]).name)
        if render_rep.get("png_paths"):
            merged.setdefault(
                "rendered_pngs",
                [str(Path(p).relative_to(out_dir)) if Path(p).is_relative_to(out_dir) else p for p in render_rep["png_paths"]],
            )
        if render_rep.get("contact_sheet") and isinstance(render_rep["contact_sheet"], dict):
            cs_path = Path(render_rep["contact_sheet"].get("path", ""))
            if cs_path.is_file():
                merged.setdefault("contact_sheet", str(cs_path.relative_to(out_dir)) if cs_path.is_relative_to(out_dir) else str(cs_path))

    uncertainties = list(merged.get("uncertainties", []))
    if build_man:
        for u in build_man.get("uncertainties", []):
            if u not in uncertainties:
                uncertainties.append(u)
    if render_rep and render_rep.get("status") == "partial":
        for err in render_rep.get("errors", []):
            if err not in uncertainties:
                uncertainties.append(err)
    merged["uncertainties"] = uncertainties

    if not merged.get("status"):
        if audit_rep and audit_rep.get("errors"):
            merged["status"] = "partial"
            merged.setdefault("reason", f"Audit reported {len(audit_rep['errors'])} error(s).")
        elif render_rep and render_rep.get("status") == "partial":
            merged["status"] = "completed_with_warnings" if not (audit_rep and audit_rep.get("errors")) else "partial"
        elif uncertainties or (audit_rep and audit_rep.get("warnings")):
            merged["status"] = "completed_with_warnings"
        else:
            merged["status"] = "completed"

    if deck_path and not merged.get("deck_sha256"):
        merged["deck_sha256"] = sha256_file(deck_path)
    return merged


def audit_result_against_case(case_data: dict[str, Any], result: dict[str, Any], out_dir: Path) -> dict[str, Any]:
    contract = case_data.get("output_contract", {})
    errors: list[str] = []
    warnings: list[str] = []
    checks: list[dict[str, Any]] = []

    for path, schema, req in walk_contract(contract):
        val = get_by_path(result, path)
        if val is MISSING or val is None or val == "":
            if req:
                errors.append(f"Missing or empty required contract field: {path}")
            continue
        exp = expected_type(schema)
        if exp and not type_ok(val, exp):
            errors.append(f"Type mismatch at {path}: expected {exp}, got {type(val).__name__}")
        if isinstance(schema, dict):
            if "enum" in schema and val not in schema["enum"]:
                errors.append(f"Value outside enum at {path}: {val!r}")
            if "const" in schema and val != schema["const"]:
                errors.append(f"Value differs from const at {path}")
        checks.append({"path": path, "required": req, "present": True})

    if not list(walk_contract(contract)):
        warnings.append("output_contract had no nested schema paths; verify domain fields manually.")

    expected_case_id = case_data.get("case_id", case_data.get("id"))
    if expected_case_id is not None and result.get("case_id") != expected_case_id:
        errors.append(f"case_id mismatch: expected {expected_case_id!r}, got {result.get('case_id')!r}")

    placeholders = find_unresolved_placeholders(result)
    for p in placeholders:
        errors.append(f"Unresolved placeholder at {p}")

    if result.get("status") not in {"completed", "completed_with_warnings", "partial", "failed"}:
        errors.append("status must be one of completed / completed_with_warnings / partial / failed")
    if result.get("status") in {"partial", "failed"} and not result.get("reason"):
        errors.append("partial/failed status requires a non-empty reason")

    # Refuse false completed if audit_report has errors
    audit_path = out_dir / "audit_report.json"
    if audit_path.is_file():
        ar = read_json(audit_path)
        if ar.get("errors") and result.get("status") == "completed":
            errors.append("Cannot mark status='completed' when audit_report.json contains errors.")

    for key_path, raw_ref in collect_artifact_refs(result):
        if raw_ref.startswith(("http://", "https://", "mem://")):
            continue
        p = Path(raw_ref)
        target = p if p.is_absolute() else (out_dir / p)
        if not target.is_file():
            errors.append(f"Declared artifact file missing at {key_path}: {raw_ref}")

    return {
        "status": "failed" if errors else ("completed_with_warnings" if warnings else "completed"),
        "errors": errors,
        "warnings": warnings,
        "checks": checks,
        "checked_at": utc_now(),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    sc = sub.add_parser("scaffold")
    sc.add_argument("--case", required=True)
    sc.add_argument("--out", required=True)

    fn = sub.add_parser("finalize")
    fn.add_argument("--case", required=True)
    fn.add_argument("--draft", required=True)
    fn.add_argument("--out", required=True)

    args = parser.parse_args(argv)
    case_data = read_json(args.case)

    if args.command == "scaffold":
        scaffold = scaffold_from_contract(case_data.get("output_contract", {}))
        if not isinstance(scaffold, dict):
            scaffold = {"result": scaffold}
        cid = case_data.get("case_id", case_data.get("id"))
        if cid is not None:
            scaffold["case_id"] = cid
        scaffold.setdefault("status", "<REQUIRED:status>")
        write_json(args.out, scaffold)
        print(json.dumps(scaffold, ensure_ascii=False, indent=2))
        return 0

    out_dir = Path(args.out).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    draft = read_json(args.draft)
    cid = case_data.get("case_id", case_data.get("id"))
    if cid is not None and not draft.get("case_id"):
        draft["case_id"] = cid

    result = merge_auto_discovered_artifacts(draft, out_dir)
    write_json(out_dir / "result.json", result)
    audit = audit_result_against_case(case_data, result, out_dir)
    write_json(out_dir / "contract_audit.json", audit)
    print(json.dumps({"result_path": str(out_dir / "result.json"), "contract_audit": audit}, ensure_ascii=False, indent=2))
    return 2 if audit["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
