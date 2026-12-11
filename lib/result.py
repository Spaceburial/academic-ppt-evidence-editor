"""Output-contract mirroring and honest result status construction."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from .caseio import empty_for_type, expected_type, write_json


def _is_empty(value: Any) -> bool:
    return value is None or value == "" or value == [] or value == {}


def _wants_path(field: str, schema: Any) -> bool:
    description = schema if isinstance(schema, str) else (schema.get("description", "") if isinstance(schema, dict) else "")
    text = (field + " " + str(description)).casefold()
    return any(word in text for word in ("path", "file", "filename", "文件", "路径"))


def _coerce(value: Any, schema: Any, field: str) -> Any:
    kind = expected_type(schema) if isinstance(schema, dict) else None
    if kind == "string" and not isinstance(value, str):
        if isinstance(value, list) and value and all(isinstance(item, str) for item in value):
            return value[0] if len(value) == 1 else value
        return value
    if kind == "array" and not isinstance(value, list):
        return [value]
    if kind == "integer" and isinstance(value, (int, float, str)):
        try:
            return int(value)
        except (TypeError, ValueError):
            return value
    return value


def contract_value(field: str, schema: Any, context: dict[str, Any]) -> Any:
    if field in context.get("root", {}):
        return context["root"][field]
    folded = field.casefold().replace("-", "_")
    artifacts = context["artifacts"]
    document = context.get("document") or {}
    pages = document.get("pages", [])
    if folded in ("case_id", "caseid", "id") and ("case" in folded or folded == "case_id"):
        return context["case_id"]
    if "slide_count" in folded or "page_count" in folded or folded in ("n_slides", "num_slides"):
        return len(pages)
    if "pptx" in folded or ("editable" in folded and any(word in folded for word in ("deck", "presentation", "slide", "source"))):
        return "deck.pptx"
    if folded in ("deck", "presentation", "presentation_file", "editable_source"):
        return "deck.pptx"
    if "pdf" in folded:
        return artifacts.get("pdf") or ""
    if any(word in folded for word in ("preview", "previews", "png", "renders", "rendered_pages")):
        value: Any = artifacts.get("previews", [])
        return _coerce(value, schema, field)
    if "citation" in folded and any(word in folded for word in ("audit", "check", "validation")):
        return "citation_audit.json" if _wants_path(field, schema) else context.get("citation_audit", {})
    if "evidence" in folded or "citation" in folded or "source_mapping" in folded:
        return "evidence.json" if _wants_path(field, schema) else context.get("evidence", [])
    if any(word in folded for word in ("untouched_slides_preserved", "master_xml_preserved", "surgical_integrity", "preservation_report")):
        preservation = context.get("preservation", [])
        valid = bool(preservation) and all(item.get("preserved_xml", True) and item.get("surgical_integrity", True) for item in preservation)
        if folded.endswith("_preserved") or expected_type(schema) == "boolean":
            return valid
        return "preservation.json" if _wants_path(field, schema) else preservation
    if "layout_map" in folded or ("template" in folded and any(word in folded for word in ("map", "inherit", "report"))):
        return "layout_map.json" if _wants_path(field, schema) else context.get("layout_map", {})
    if "page_report" in folded or "page_check" in folded or "gold_standard" in folded:
        return "page_report.json" if _wants_path(field, schema) else context.get("page_report", [])
    if "outline" in folded:
        return "outline.json" if _wants_path(field, schema) else context.get("outline", [])
    if "pages" in folded or "slides" in folded:
        if "count" in folded:
            return len(pages)
        return "pages.json" if _wants_path(field, schema) else pages
    if "notes" in folded or "speaker" in folded:
        value = [{"slide": index, "notes": page.get("notes", "")} for index, page in enumerate(pages, 1)]
        return _coerce(value, schema, field)
    if "diff" in folded:
        return "diff.json" if _wants_path(field, schema) else context.get("diff", {})
    if "change" in folded or "version" in folded or "revision" in folded:
        return context.get("change_log", [])
    if "verification" in folded or "validation" in folded or "checks" in folded:
        return context.get("verification", [])
    if "missing" in folded:
        return context.get("missing_information", [])
    if "uncertainty" in folded or "limitations" in folded:
        return context.get("uncertainty", [])
    if "status" in folded:
        return context.get("case_status", "incomplete")
    if "source" in folded and _wants_path(field, schema):
        return "source_index.json"
    if "source" in folded:
        return context.get("source_index", {})
    if "artifact" in folded or "export" in folded:
        return artifacts
    return empty_for_type(schema)


def initial_result(case_data: dict[str, Any], out_dir: str | Path) -> dict[str, Any]:
    missing = list(case_data.get("missing_information", []))
    result: dict[str, Any] = {
        "case_id": case_data.get("case_id", "unknown"),
        "parse": case_data.get("parse", {"status": "failed", "notes": ["case not loaded"]}),
        "case_status": "blocked" if missing else "incomplete",
        "artifact": {"editable_source": "deck.pptx", "exports": [], "preview": None},
        "evidence": [], "verification": [{"check": "skeleton saved before rendering", "result": "pass"}],
        "page_report": [], "preservation": [], "citation_audit": {}, "input_provenance": [],
        "change_log": [], "missing_information": missing, "uncertainty": ["Result is an early incomplete skeleton until final verification finishes."],
    }
    for field in case_data.get("contract_fields", []):
        if field not in result:
            result[field] = empty_for_type(case_data.get("contract_schemas", {}).get(field))
    write_json(Path(out_dir) / "result.json", result)
    return result


def build_final_result(case_data: dict[str, Any], context: dict[str, Any], curated_contract: dict[str, Any] | None = None) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    artifacts = context["artifacts"]
    root = {
        "case_id": case_data["case_id"], "parse": case_data["parse"],
        "case_status": "incomplete", "artifact": artifacts,
        "evidence": context.get("evidence", []), "verification": context.get("verification", []),
        "page_report": context.get("page_report", []), "preservation": context.get("preservation", []),
        "citation_audit": context.get("citation_audit", {}), "input_provenance": context.get("input_provenance", []),
        "change_log": context.get("change_log", []), "missing_information": context.get("missing_information", []),
        "uncertainty": context.get("uncertainty", []),
    }
    context = dict(context, root=root, case_id=case_data["case_id"], case_status="incomplete")
    values: dict[str, Any] = {}
    contract_missing = []
    curated_contract = curated_contract or {}
    for field in case_data.get("contract_fields", []):
        schema = case_data.get("contract_schemas", {}).get(field)
        value = curated_contract.get(field, contract_value(field, schema, context))
        values[field] = value
    for field in case_data.get("required_fields", []):
        if _is_empty(values.get(field)):
            contract_missing.append({"field": field, "reason": "Required output_contract field has no verified value; supply it in contract_values.json or provide the missing artifact"})
    result = dict(root)
    result.update(values)
    for fixed, value in root.items():
        if fixed in case_data.get("contract_fields", []) and _is_empty(result.get(fixed)):
            result[fixed] = value
    result["missing_information"] = list(result.get("missing_information", [])) + contract_missing
    return result, contract_missing


def write_result(out_dir: str | Path, result: dict[str, Any]) -> None:
    write_json(Path(out_dir) / "result.json", result)
