"""Scientific citation and protected-fact guards for generated and surgical edits."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

_REFERENCE = re.compile(
    r"(?ix)(?<![A-Za-z])(?:"
    r"(?P<figure>fig(?:ure)?s?\.?)\s*(?P<figno>S?\d+(?:[.:-]\d+)*[A-Z]?)"
    r"|(?P<table>tables?)\s*(?P<tableno>S?\d+(?:[.:-]\d+)*[A-Z]?)"
    r"|(?P<equation>eq(?:uation)?s?\.?)\s*(?P<eqno>S?\d+(?:[.:-]\d+)*[A-Z]?)"
    r")|(?P<cn>图|表|式)\s*(?P<cnno>S?\d+(?:[.:-]\d+)*[A-Z]?)"
)
_NUMBER = re.compile(r"(?<![A-Za-z0-9])[-+]?\d+(?:,\d{3})*(?:\.\d+)?(?:\s*(?:%|ppm|ppb|ms|min|h|s|mM|µM|μM|nM|um|µm|μm|nm|mm|cm|mL|µL|μL|L|kg|mg|g|Hz|kHz|MHz|K|°C))?")


def references(text: str) -> list[dict[str, str]]:
    """Return canonical figure/table/equation labels, ignoring formatting variants."""
    found = []
    for match in _REFERENCE.finditer(text or ""):
        if match.group("cn"):
            kind = {"图": "figure", "表": "table", "式": "equation"}[match.group("cn")]
            number = match.group("cnno")
        elif match.group("figure"):
            kind, number = "figure", match.group("figno")
        elif match.group("table"):
            kind, number = "table", match.group("tableno")
        else:
            kind, number = "equation", match.group("eqno")
        found.append({"kind": kind, "number": number.upper(), "label": match.group(0).strip()})
    return found


def _scientific_tokens(text: str) -> set[str]:
    numbers = {re.sub(r"\s+", "", match.group(0)) for match in _NUMBER.finditer(text or "")}
    labels = {(item["kind"], item["number"]) for item in references(text or "")}
    return numbers | {"%s:%s" % item for item in labels}


def audit_guards(pages: list[dict[str, Any]], source_index: dict[str, Any]) -> dict[str, Any]:
    source_texts = []
    for source in source_index.get("sources", []):
        if source.get("name") == "task.md" or source.get("status") == "failed":
            continue
        try:
            text = Path(source["extracted_text"]).read_text(encoding="utf-8")
            source_texts.append((source.get("id"), text))
        except (OSError, KeyError, UnicodeError):
            continue
    source_references: dict[tuple[str, str], list[str]] = {}
    for source_id, text in source_texts:
        for item in references(text):
            source_references.setdefault((item["kind"], item["number"]), []).append(str(source_id))

    citation_audit = []
    protected_audit = []
    for slide, page in enumerate(pages, 1):
        visible = "\n".join([str(page.get("claim", "")), str(page.get("title", "")), *page.get("body", []), str(page.get("notes", ""))])
        seen = set()
        for item in references(visible):
            key = (item["kind"], item["number"])
            if key in seen:
                continue
            seen.add(key)
            citation_audit.append({"slide": slide, **item, "source_ids": sorted(set(source_references.get(key, []))), "result": "pass" if source_references.get(key) else "fail"})
        if page.get("edit_mode") == "surgical":
            for index, replacement in enumerate(page.get("replacements", [])):
                if not isinstance(replacement, dict):
                    continue
                old_tokens = _scientific_tokens(str(replacement.get("old", "")))
                new_tokens = _scientific_tokens(str(replacement.get("new", "")))
                changed = old_tokens != new_tokens
                authorized = bool(page.get("allow_fact_change")) and bool(page.get("evidence"))
                protected_audit.append({
                    "slide": slide, "replacement": index, "old_tokens": sorted(old_tokens), "new_tokens": sorted(new_tokens),
                    "scientific_tokens_changed": changed, "allow_fact_change": bool(page.get("allow_fact_change")),
                    "evidence_supplied": bool(page.get("evidence")), "result": "pass" if not changed or authorized else "fail",
                })
    return {"citations": citation_audit, "protected_tokens": protected_audit}
