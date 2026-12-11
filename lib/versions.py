"""Deterministic page-level diff, immutable snapshots, and rollback source."""
from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

from .caseio import read_json, write_json


def _by_id(pages: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    return {str(page.get("id", "p%02d" % index)): page for index, page in enumerate(pages, 1)}


def page_diff(before: dict[str, Any] | None, after: dict[str, Any], reason: str) -> dict[str, Any]:
    old_pages = _by_id((before or {}).get("pages", []))
    new_pages = _by_id(after.get("pages", []))
    changes = []
    for page_id in sorted(set(old_pages) | set(new_pages)):
        old = old_pages.get(page_id)
        new = new_pages.get(page_id)
        if old == new:
            continue
        if old is None:
            changes.append({"page_id": page_id, "op": "add", "after": new, "reason": reason})
            continue
        if new is None:
            changes.append({"page_id": page_id, "op": "remove", "before": old, "reason": reason})
            continue
        fields = []
        for field in sorted(set(old) | set(new)):
            if old.get(field) != new.get(field):
                fields.append({"field": field, "before": old.get(field), "after": new.get(field)})
        changes.append({"page_id": page_id, "op": "update", "fields": fields, "reason": reason})
    old_order = [str(page.get("id")) for page in (before or {}).get("pages", [])]
    new_order = [str(page.get("id")) for page in after.get("pages", [])]
    if old_order != new_order:
        changes.append({"page_id": "deck", "op": "reorder", "before": old_order, "after": new_order, "reason": reason})
    return {"from_case_id": (before or {}).get("case_id"), "to_case_id": after.get("case_id"), "slide_count_before": len(old_pages), "slide_count_after": len(new_pages), "changes": changes}


def save_version(out_dir: str | Path, document: dict[str, Any], deck_path: str | Path, before: dict[str, Any] | None, reason: str) -> tuple[int, dict[str, Any]]:
    out = Path(out_dir)
    versions = out / "versions"
    versions.mkdir(parents=True, exist_ok=True)
    numbers = []
    for path in versions.iterdir():
        match = re.fullmatch(r"v(\d+)", path.name)
        if match and path.is_dir():
            numbers.append(int(match.group(1)))
    number = max(numbers or [0]) + 1
    diff = page_diff(before, document, reason)
    diff.update({"version": "v%d" % number, "reason": reason})
    directory = versions / ("v%d" % number)
    directory.mkdir(parents=True, exist_ok=False)
    write_json(directory / "pages.json", document)
    write_json(directory / "diff.json", diff)
    shutil.copy2(deck_path, directory / "deck.pptx")
    history = read_json(out / "diff.json", {"rounds": []})
    if not isinstance(history, dict) or not isinstance(history.get("rounds"), list):
        history = {"rounds": []}
    history["rounds"].append(diff)
    history["current_version"] = "v%d" % number
    history["rollback"] = "python3 run.py --case /input/case.json --out /app/output --rollback %d" % number
    write_json(out / "diff.json", history)
    return number, diff


def change_log(history: dict[str, Any]) -> list[dict[str, Any]]:
    records = []
    for round_item in history.get("rounds", []):
        version = round_item.get("version")
        for change in round_item.get("changes", []):
            records.append({"file": "pages.json", "version": version, "page": change.get("page_id"), "change": change.get("op"), "reason": change.get("reason")})
    return records
