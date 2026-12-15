#!/usr/bin/env python3
"""Harbor /input/case.json contract scaffolder, finalizer, and validator."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from ooxml_utils import PLACEHOLDER_LEAK_RE, load_json, now_iso, save_json

META_KEYS = {
    "description", "title", "$schema", "$id", "examples", "example",
    "additionalProperties", "definitions", "$defs", "version",
}
MISSING = object()

ARTIFACT_KEY_NAMES = {
    "path", "file_path", "artifact", "artifact_path", "editable_source",
    "editable_deck", "deck", "pptx", "pdf", "png", "evidence_map",
    "change_log", "template_mapping", "render_report", "audit_report",
    "source_map", "validation", "contact_sheet",
}


def _field_name(item: Any) -> Optional[str]:
    if isinstance(item, str):
        return item
    if isinstance(item, dict):
        for k in ("name", "key", "field", "path", "id"):
            if isinstance(item.get(k), str):
                return item[k]
    return None


def _expected_type(schema: Any) -> Optional[str]:
    if not isinstance(schema, dict):
        return None
    for k in ("type", "value_type", "data_type"):
        v = schema.get(k)
        if isinstance(v, str):
            return v
    return None


def _type_matches(value: Any, expected: str) -> bool:
    mapping = {
        "object": dict, "array": list, "string": str, "boolean": bool,
        "number": (int, float), "integer": int, "null": type(None),
        "file": str, "path": str, "url": str,
    }
    py_t = mapping.get(expected)
    if not py_t:
        return True
    if expected in {"number", "integer"} and isinstance(value, bool):
        return False
    return isinstance(value, py_t)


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
    if isinstance(contract.get("fields"), (list, dict)):
        fields = contract["fields"]
        it = list(fields.items()) if isinstance(fields, dict) else [(_field_name(x), x) for x in fields]
        for name, schema in it:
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
        if name in META_KEYS:
            continue
        path = f"{prefix}.{name}" if prefix else name
        req = schema.get("required", True) if isinstance(schema, dict) else True
        yield path, schema, req
        yield from walk_contract(schema, path)


def get_path(value: Any, path: str) -> Any:
    parts = path.split(".") if path else []

    def visit(cur: Any, rem: List[str]) -> Any:
        if not rem:
            return cur
        part = rem[0]
        arr = part.endswith("[]")
        key = part[:-2] if arr else part
        if key:
            if not isinstance(cur, dict) or key not in cur:
                return MISSING
            cur = cur[key]
        if arr:
            if not isinstance(cur, list):
                return MISSING
            vals = [visit(item, rem[1:]) for item in cur]
            return [v for v in vals if v is not MISSING]
        return visit(cur, rem[1:])

    return visit(value, parts)


def scaffold_from_contract(contract: Any) -> Any:
    if isinstance(contract, dict) and isinstance(contract.get("properties"), dict):
        return {name: scaffold_from_contract(schema) for name, schema in contract["properties"].items()}
    if isinstance(contract, dict) and isinstance(contract.get("fields"), (dict, list)):
        fields = contract["fields"]
        if isinstance(fields, dict):
            return {name: scaffold_from_contract(schema) for name, schema in fields.items()}
        return {_field_name(item): scaffold_from_contract(item) for item in fields if _field_name(item)}
    if isinstance(contract, dict) and "items" in contract:
        return [scaffold_from_contract(contract["items"])]
    if isinstance(contract, list):
        return [scaffold_from_contract(contract[0])] if contract else []
    if isinstance(contract, dict) and not any(
        k in contract for k in ("type", "enum", "const", "required", "value_type", "data_type")
    ):
        return {name: scaffold_from_contract(schema) for name, schema in contract.items() if name not in META_KEYS}
    expected = _expected_type(contract) or "value"
    return f"<REQUIRED:{expected}>"


def find_placeholders(value: Any, path: str = "result") -> List[str]:
    found: List[str] = []
    if isinstance(value, dict):
        for k, v in value.items():
            found.extend(find_placeholders(v, f"{path}.{k}"))
    elif isinstance(value, list):
        for i, v in enumerate(value):
            found.extend(find_placeholders(v, f"{path}[{i}]"))
    elif isinstance(value, str):
        if PLACEHOLDER_LEAK_RE.search(value.strip()):
            found.append(path)
    return found


def collect_artifact_paths(value: Any, key_path: str = "") -> List[Tuple[str, str]]:
    records: List[Tuple[str, str]] = []
    # Input/source references inside template.* or *.figures[] live under /input or /app/work, not /app/output
    if key_path == "template" or key_path.endswith(".figures") or ".figures[" in key_path:
        return records
    if isinstance(value, dict):
        for k, v in value.items():
            p = f"{key_path}.{k}" if key_path else k
            if isinstance(v, str) and k.lower() in ARTIFACT_KEY_NAMES:
                records.append((p, v))
            else:
                records.extend(collect_artifact_paths(v, p))
    elif isinstance(value, list):
        for idx, v in enumerate(value):
            records.extend(collect_artifact_paths(v, f"{key_path}[{idx}]"))
    return records


def init_contract(case_path: str | Path, work_dir: str | Path, out_dir: str | Path) -> Dict[str, Any]:
    case = load_json(case_path)
    wdir = Path(work_dir)
    odir = Path(out_dir)
    wdir.mkdir(parents=True, exist_ok=True)
    odir.mkdir(parents=True, exist_ok=True)

    contract = case.get("output_contract", {})
    checklist = [
        {"path": p, "required": req, "expected_type": _expected_type(sch)}
        for p, sch, req in walk_contract(contract)
    ]
    scaffold = scaffold_from_contract(contract)
    if not isinstance(scaffold, dict):
        scaffold = {"result": scaffold}

    case_id = case.get("case_id", case.get("id"))
    if case_id is not None:
        scaffold["case_id"] = case_id
    scaffold["status"] = "<REQUIRED:status>"

    save_json(wdir / "contract-checklist.json", {"case_id": case_id, "fields": checklist, "created_at": now_iso()})
    save_json(wdir / "result-scaffold.json", scaffold)

    # Initial honest partial deliverable in /app/output/result.json
    partial_init = {
        "case_id": case_id,
        "status": "partial",
        "reason": "Initialization complete; template inspection and adaptation in progress.",
        "uncertainties": ["Final artifacts not yet generated."],
        "updated_at": now_iso(),
    }
    save_json(odir / "result.json", partial_init)
    return {"case_id": case_id, "required_field_count": len(checklist), "scaffold": str(wdir / "result-scaffold.json")}


def _deep_merge(base: Dict[str, Any], extra: Dict[str, Any]) -> Dict[str, Any]:
    merged = dict(base)
    for k, v in extra.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge(merged[k], v)
        else:
            merged[k] = v
    return merged


def _strip_placeholder_strings(obj: Any) -> Any:
    if isinstance(obj, dict):
        cleaned = {}
        for k, v in obj.items():
            c = _strip_placeholder_strings(v)
            cleaned[k] = c
        return cleaned
    if isinstance(obj, list):
        return [_strip_placeholder_strings(x) for x in obj]
    if isinstance(obj, str) and obj.strip().startswith("<REQUIRED:"):
        return ""
    return obj


def finalize_result(
    case_path: str | Path,
    work_dir: str | Path,
    out_dir: str | Path,
    *,
    fields_json: Optional[str | Path] = None,
    status_override: Optional[str] = None,
    uncertainties: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Assemble final /app/output/result.json from actual outputs, audit, and render reports."""
    case = load_json(case_path)
    odir = Path(out_dir)
    wdir = Path(work_dir)
    odir.mkdir(parents=True, exist_ok=True)
    case_id = case.get("case_id", case.get("id"))
    contract = case.get("output_contract", {})

    scaffold = scaffold_from_contract(contract)
    if not isinstance(scaffold, dict):
        scaffold = {}

    ev_map = load_json(odir / "evidence-map.json") if (odir / "evidence-map.json").is_file() else {}
    ch_log = load_json(odir / "change-log.json") if (odir / "change-log.json").is_file() else {}
    tpl_map = load_json(odir / "template-mapping.json") if (odir / "template-mapping.json").is_file() else {}
    audit_rep = load_json(odir / "audit-report.json") if (odir / "audit-report.json").is_file() else {}
    render_rep = load_json(odir / "render-report.json") if (odir / "render-report.json").is_file() else (
        load_json(odir / "rendered" / "render-report.json") if (odir / "rendered" / "render-report.json").is_file() else {}
    )

    # Determine honest status from actual reports
    all_uncertainties: List[str] = list(ev_map.get("uncertainties") or [])
    if uncertainties:
        all_uncertainties.extend(uncertainties)

    derived_status = "completed"
    reasons: List[str] = []
    if not (odir / "deck.pptx").is_file():
        derived_status = "failed"
        reasons.append("deck.pptx was not produced")
    elif audit_rep.get("errors"):
        derived_status = "partial"
        reasons.extend(audit_rep["errors"][:5])
    elif render_rep.get("status") == "partial":
        derived_status = "completed_with_warnings" if not audit_rep.get("errors") else "partial"
        all_uncertainties.extend(render_rep.get("errors", []))
    elif audit_rep.get("warnings") or all_uncertainties:
        derived_status = "completed_with_warnings"

    if status_override:
        derived_status = status_override

    # Relative artifact paths present in out_dir
    rel_artifacts: Dict[str, Any] = {}
    for key, rel in (
        ("editable_deck", "deck.pptx"),
        ("deck", "deck.pptx"),
        ("pptx", "deck.pptx"),
        ("evidence_map", "evidence-map.json"),
        ("change_log", "change-log.json"),
        ("template_mapping", "template-mapping.json"),
        ("adaptation_plan", "adaptation-plan.json"),
        ("audit_report", "audit-report.json"),
        ("pdf", "rendered/deck.pdf"),
        ("render_report", "rendered/render-report.json" if (odir / "rendered/render-report.json").is_file() else "render-report.json"),
        ("contact_sheet", "rendered/review_contact_sheet.png"),
    ):
        if (odir / rel).is_file():
            rel_artifacts[key] = rel

    # Fill contract fields if present in scaffold
    defaults: Dict[str, Any] = {
        "case_id": case_id,
        "status": derived_status,
        "slides": ev_map.get("slides", []),
        "template": ev_map.get("template", {}),
        "template_mapping": tpl_map.get("mapping", []),
        "evidence": ev_map.get("slides", []),
        "change_records": ch_log.get("slide_records", []),
        "render_summary": {
            "status": render_rep.get("status", "not_run"),
            "pdf_page_count": render_rep.get("pdf_page_count"),
            "pptx_slide_count": render_rep.get("pptx_slide_count"),
            "embedded_fonts": render_rep.get("embedded_fonts", []),
        },
        "audit_summary": {
            "status": audit_rep.get("status", "not_run"),
            "error_count": len(audit_rep.get("errors", [])),
            "warning_count": len(audit_rep.get("warnings", [])),
        },
        "uncertainties": list(dict.fromkeys(str(u) for u in all_uncertainties if u)),
        "artifacts": rel_artifacts,
        "generated_at": now_iso(),
    }
    if reasons and derived_status in {"partial", "failed"}:
        defaults["reason"] = "; ".join(reasons)

    # Map artifact paths into matching top-level contract keys if requested by output_contract
    merged = _strip_placeholder_strings(scaffold)
    for k, v in defaults.items():
        if k in merged or k in {"case_id", "status", "uncertainties", "artifacts", "render_summary", "audit_summary", "generated_at", "reason"}:
            merged[k] = v
    for k, rel in rel_artifacts.items():
        if k in merged:
            merged[k] = rel

    if fields_json:
        extra = load_json(fields_json)
        merged = _deep_merge(merged, extra)

    if case_id is not None:
        merged["case_id"] = case_id

    out_path = odir / "result.json"
    save_json(out_path, merged)
    contract_audit = audit_contract(case_path, out_path, odir)
    save_json(wdir / "contract-audit.json", contract_audit)
    return {"result_path": str(out_path), "contract_audit": contract_audit}


def audit_contract(
    case_path: str | Path,
    result_path: str | Path,
    output_root: Optional[str | Path] = None,
) -> Dict[str, Any]:
    """Validate result.json against case.json output_contract, placeholders, and files."""
    case = load_json(case_path)
    result = load_json(result_path)
    contract = case.get("output_contract", {})
    errors: List[str] = []
    warnings: List[str] = []
    checks: List[Dict[str, Any]] = []

    for path, schema, required in walk_contract(contract):
        value = get_path(result, path)
        if value is MISSING or value is None or value == "":
            if required:
                errors.append(f"missing or empty required field: {path}")
            continue
        expected = _expected_type(schema)
        if expected and not _type_matches(value, expected):
            errors.append(f"type mismatch at {path}: expected {expected}, got {type(value).__name__}")
        if isinstance(schema, dict):
            if "enum" in schema and value not in schema["enum"]:
                errors.append(f"value outside enum at {path}: {value!r}")
            if "const" in schema and value != schema["const"]:
                errors.append(f"value differs from const at {path}")
        checks.append({"path": path, "required": required, "present": True, "type": type(value).__name__})

    if not list(walk_contract(contract)):
        warnings.append("output_contract had no recognizable schema fields; verified core status/case_id/artifacts")

    expected_case_id = case.get("case_id", case.get("id"))
    if expected_case_id is not None and result.get("case_id") != expected_case_id:
        errors.append(f"case_id mismatch: expected {expected_case_id!r}, got {result.get('case_id')!r}")

    placeholders = find_placeholders(result)
    for ph in placeholders:
        errors.append(f"unresolved placeholder at {ph}")

    if result.get("status") not in {"completed", "completed_with_warnings", "partial", "failed"}:
        errors.append(f"invalid or missing status: {result.get('status')!r}")
    if result.get("status") in {"partial", "failed"} and not result.get("reason"):
        errors.append("partial/failed result must include a non-empty reason")

    if output_root:
        root = Path(output_root)
        for key_path, raw in collect_artifact_paths(result):
            if not raw or raw.startswith(("http://", "https://", "mem://")):
                continue
            p = Path(raw)
            actual = p if p.is_absolute() else root / p
            if not actual.is_file() or actual.stat().st_size == 0:
                errors.append(f"declared artifact missing or empty at {key_path}: {raw}")

    return {
        "status": "failed" if errors else ("completed_with_warnings" if warnings else "completed"),
        "errors": errors,
        "warnings": warnings,
        "checks": checks,
        "placeholder_paths": placeholders,
        "checked_at": now_iso(),
    }


def write_failure_result(
    case_path: str | Path,
    out_dir: str | Path,
    reason: str,
    *,
    partial_artifacts: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    case = load_json(case_path) if Path(case_path).is_file() else {}
    case_id = case.get("case_id", case.get("id"))
    odir = Path(out_dir)
    odir.mkdir(parents=True, exist_ok=True)
    payload = {
        "case_id": case_id,
        "status": "failed",
        "reason": reason,
        "artifacts": partial_artifacts or {},
        "uncertainties": [reason],
        "updated_at": now_iso(),
    }
    save_json(odir / "result.json", payload)
    return payload
