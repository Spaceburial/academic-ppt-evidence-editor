"""Case-contract loading and input discovery; standard library only."""
from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

MATERIAL_SUFFIXES = {".pdf", ".pptx", ".md", ".txt", ".csv", ".tsv", ".json"}


def read_json(path: str | Path, default: Any = None) -> Any:
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, UnicodeError, json.JSONDecodeError):
        return default


def write_json(path: str | Path, value: Any) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_name(target.name + ".tmp")
    with open(temporary, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    os.replace(temporary, target)


def _contract_root(case: dict[str, Any]) -> Any:
    for key in ("output_contract", "outputContract", "contract", "contracts"):
        value = case.get(key)
        if value:
            return value
    spec = case.get("spec")
    if isinstance(spec, dict):
        for key in ("output_contract", "outputContract", "contract"):
            if spec.get(key):
                return spec[key]
    return {}


def contract_details(case: dict[str, Any]) -> tuple[list[str], list[str], dict[str, Any], Any]:
    """Return field order, required fields, per-field schemas, original contract."""
    root = _contract_root(case)
    fields: list[str] = []
    required: list[str] = []
    schemas: dict[str, Any] = {}
    if isinstance(root, dict):
        properties = root.get("properties")
        if isinstance(properties, dict):
            fields = [str(key) for key in properties]
            schemas = dict(properties)
            raw_required = root.get("required", [])
            if isinstance(raw_required, list):
                required = [str(key) for key in raw_required]
        else:
            reserved = {"required", "title", "description", "type", "$schema", "additionalProperties"}
            fields = [str(key) for key in root if key not in reserved]
            schemas = {key: root[key] for key in fields}
            raw_required = root.get("required", [])
            if isinstance(raw_required, list):
                required = [str(key) for key in raw_required]
    elif isinstance(root, list):
        for item in root:
            if isinstance(item, str):
                fields.append(item)
            elif isinstance(item, dict):
                name = item.get("name") or item.get("key") or item.get("field")
                if name:
                    fields.append(str(name))
                    schemas[str(name)] = item
                    if item.get("required") is True:
                        required.append(str(name))
    if not required:
        required = list(fields)
    return fields, required, schemas, root


def _task_path(case_path: Path) -> Path | None:
    candidates = [case_path.parent / "task.md", Path("/input/task.md")]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return None


def _resolve_reference(value: str, case_path: Path) -> str | None:
    if not value or value.startswith(("http://", "https://", "data:")):
        return None
    candidate = Path(value)
    possibilities = [candidate] if candidate.is_absolute() else [case_path.parent / candidate, Path("/input") / candidate]
    for item in possibilities:
        try:
            if item.is_file():
                return str(item.resolve())
        except OSError:
            pass
    return None


def discover_materials(case: dict[str, Any], case_path: str | Path) -> list[dict[str, Any]]:
    """Discover actual files, retaining the JSON key that supplied each path."""
    source_path = Path(case_path)
    found: dict[str, dict[str, Any]] = {}

    def add(path: Path, origin: str) -> None:
        try:
            resolved = path.resolve()
            if not resolved.is_file() or resolved.suffix.lower() not in MATERIAL_SUFFIXES:
                return
            if resolved == source_path.resolve() or resolved.name == "task.md":
                return
            key = str(resolved)
            if key not in found:
                found[key] = {"path": key, "name": resolved.name, "suffix": resolved.suffix.lower(), "origin": origin}
        except OSError:
            return

    def walk_json(value: Any, key: str = "") -> None:
        if isinstance(value, dict):
            for child_key, child in value.items():
                walk_json(child, str(child_key))
        elif isinstance(value, list):
            for child in value:
                walk_json(child, key)
        elif isinstance(value, str):
            reference = _resolve_reference(value, source_path)
            if reference:
                add(Path(reference), key)

    walk_json(case)
    input_root = source_path.parent
    if Path("/input").is_dir():
        input_root = Path("/input")
    try:
        for path in sorted(input_root.rglob("*")):
            try:
                relative_parts = path.relative_to(input_root).parts
            except ValueError:
                relative_parts = path.parts
            if any(part in {"output", "out", "work", "versions", "__pycache__", ".git"} for part in relative_parts[:-1]):
                continue
            if path.is_file() and not path.is_symlink():
                add(path, "input-directory")
    except OSError:
        pass
    task = _task_path(source_path)
    if task:
        found[str(task.resolve())] = {"path": str(task.resolve()), "name": "task.md", "suffix": ".md", "origin": "task"}
    return list(found.values())


def choose_presentations(materials: list[dict[str, Any]]) -> tuple[str | None, str | None]:
    """Return template and starting-deck paths using explicit origins first."""
    decks = [item for item in materials if item["suffix"] == ".pptx"]
    template = None
    starting = None
    for item in decks:
        label = (item.get("origin", "") + " " + item["name"]).casefold()
        if any(word in label for word in ("template", "master", "模板", "母版")):
            template = template or item["path"]
        if any(word in label for word in ("start", "deck", "presentation", "source", "原始", "现成")):
            starting = starting or item["path"]
    if decks:
        explicit_template_only = template is not None and len(decks) == 1
        if not explicit_template_only:
            starting = starting or decks[0]["path"]
        template = template or starting or decks[0]["path"]
    return template, starting


def requested_slide_count(case: dict[str, Any], task_text: str) -> tuple[int | None, str | None]:
    for key in ("slide_count", "slideCount", "n_slides", "num_slides", "pages", "page_count"):
        value = case.get(key)
        if isinstance(value, int) and 1 <= value <= 100:
            return value, "case.json:" + key
    constraints = case.get("constraints")
    if isinstance(constraints, dict):
        for key in ("slide_count", "slides", "n_slides", "page_count"):
            value = constraints.get(key)
            if isinstance(value, int) and 1 <= value <= 100:
                return value, "case.json:constraints." + key
    patterns = [
        r"(?:exactly|total of|limit(?:ed)? to|compress(?:ed)? to|reduce(?:d)? to|within)\s+(\d{1,2})\s+(?:slides|pages)",
        r"(\d{1,2})\s*(?:slides|pages)(?:\s+(?:total|exactly|only))?",
        r"(?:压缩|控制|限制|调整|改为|保留|共|恰好|不超过)[^。\n]{0,12}?(\d{1,2})\s*页",
        r"(\d{1,2})\s*页(?:幻灯片|PPT|演示)",
    ]
    for pattern in patterns:
        match = re.search(pattern, task_text, re.IGNORECASE)
        if match:
            value = int(match.group(1))
            if 1 <= value <= 100:
                return value, "task.md:" + match.group(0)
    return None, None


def load_case(path: str | Path) -> dict[str, Any]:
    case_path = Path(path)
    result: dict[str, Any] = {"case": {}, "case_path": str(case_path), "parse": {"status": "failed", "notes": []}, "missing_information": []}
    try:
        with open(case_path, "r", encoding="utf-8") as handle:
            case = json.load(handle)
        if not isinstance(case, dict):
            raise ValueError("case.json root must be an object")
        result["case"] = case
        result["parse"]["status"] = "ok"
    except (OSError, UnicodeError, json.JSONDecodeError, ValueError) as exc:
        result["parse"]["notes"].append(str(exc))
        result["missing_information"].append({"field": "case.json", "reason": str(exc)})
        result.update({"case_id": "unknown", "task_text": "", "task_path": None, "materials": [], "contract_fields": [], "required_fields": [], "contract_schemas": {}, "contract": {}, "requested_slide_count": None, "slide_count_source": None})
        return result
    case_id = case.get("case_id") or case.get("id") or case.get("caseId")
    if case_id is None:
        case_id = case_path.parent.name
        result["missing_information"].append({"field": "case_id", "reason": "case.json has no case_id/id; directory name used for traceability"})
        result["parse"]["status"] = "partial"
    task_path = _task_path(case_path)
    task_text = ""
    if task_path:
        try:
            task_text = task_path.read_text(encoding="utf-8")
        except (OSError, UnicodeError) as exc:
            result["missing_information"].append({"field": "task.md", "reason": str(exc)})
            result["parse"]["status"] = "partial"
    else:
        result["missing_information"].append({"field": "task.md", "reason": "No task.md beside case.json or under /input"})
        result["parse"]["status"] = "partial"
    materials = discover_materials(case, case_path)
    scientific = [item for item in materials if item["name"] != "task.md"]
    if not scientific:
        result["missing_information"].append({"field": "materials", "reason": "No readable source PDF, PPTX, Markdown, text, CSV, or JSON material was found"})
        result["parse"]["status"] = "partial"
    fields, required, schemas, raw_contract = contract_details(case)
    if not fields:
        result["missing_information"].append({"field": "output_contract", "reason": "No output_contract fields were declared"})
        result["parse"]["status"] = "partial"
    count, count_source = requested_slide_count(case, task_text)
    result.update({
        "case_id": str(case_id), "task_text": task_text, "task_path": str(task_path) if task_path else None,
        "materials": materials, "contract_fields": fields, "required_fields": required,
        "contract_schemas": schemas, "contract": raw_contract,
        "requested_slide_count": count, "slide_count_source": count_source,
    })
    return result


def expected_type(schema: Any) -> str | None:
    if isinstance(schema, str):
        lowered = schema.casefold()
        for kind in ("array", "object", "boolean", "integer", "number", "string"):
            if re.search(r"\b" + kind + r"\b", lowered):
                return kind
        return "string"
    if isinstance(schema, dict):
        value = schema.get("type")
        if isinstance(value, str):
            return value
        if isinstance(value, list) and value:
            return str(next((item for item in value if item != "null"), value[0]))
        if isinstance(schema.get("items"), (dict, list)):
            return "array"
        if isinstance(schema.get("properties"), dict):
            return "object"
    return None


def empty_for_type(schema: Any) -> Any:
    kind = expected_type(schema)
    if kind == "array":
        return []
    if kind == "object":
        return {}
    if kind == "boolean":
        return False
    return ""
