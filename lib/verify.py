"""Cross-artifact acceptance checks and status derivation."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from .caseio import write_json
from .content import outline_from_pages
from .evidence import _numeric_provenance, norm
from .guards import audit_guards
from .ooxml import inspect_deck
from .result import build_final_result, write_result


def _check(checks: list[dict[str, Any]], name: str, passed: bool, detail: Any, critical: bool = True) -> None:
    checks.append({"check": name, "result": "pass" if passed else "fail", "detail": detail, "critical": critical})


def _template_preserved(base: str | None, output: str) -> tuple[bool, str]:
    if not base:
        return False, "No organizer template/starting deck was available; fallback master used"
    prefixes = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")
    try:
        with zipfile.ZipFile(base, "r") as source, zipfile.ZipFile(output, "r") as generated:
            names = [name for name in source.namelist() if name.startswith(prefixes) and not name.endswith("/")]
            changed = [name for name in names if name not in generated.namelist() or source.read(name) != generated.read(name)]
        return not changed, {"base": base, "parts_checked": len(names), "changed_or_missing": changed}
    except (OSError, zipfile.BadZipFile) as exc:
        return False, str(exc)


def _font_embedding(export: dict[str, Any]) -> tuple[bool, str]:
    lines = export.get("fonts", [])
    data = []
    for line in lines:
        match = re.search(r"\s+(yes|no)\s+(yes|no)\s+(yes|no)\s+\d+\s+\d+\s*$", line)
        if match:
            data.append(match.group(1))
    if not data:
        return False, "No parseable pdffonts rows; inspect export_report.json"
    return all(value == "yes" for value in data), {"fonts": len(data), "not_embedded": data.count("no")}


def verify_and_write(case_data: dict[str, Any], out_dir: str | Path, document: dict[str, Any], source_index: dict[str, Any], evidence: list[dict[str, Any]], evidence_checks: list[dict[str, Any]], build: dict[str, Any], export: dict[str, Any], history: dict[str, Any], change_log: list[dict[str, Any]], missing: list[dict[str, Any]], uncertainty: list[dict[str, Any]], curated_contract: dict[str, Any] | None, deck_path: str | Path, base_path: str | None) -> dict[str, Any]:
    out = Path(out_dir)
    pages = document.get("pages", [])
    checks: list[dict[str, Any]] = list(evidence_checks)
    requested = case_data.get("requested_slide_count")
    _check(checks, "requested slide count", requested is None or requested == len(pages), {"requested": requested, "actual": len(pages), "source": case_data.get("slide_count_source")})
    _check(checks, "minimum evidence coverage", len(evidence) >= min(5, len(pages)), {"evidence_items": len(evidence), "required_minimum": min(5, len(pages))})
    notes_ok = all(str(page.get("notes", "")).strip() for page in pages)
    _check(checks, "speaker notes on every slide", notes_ok, "Nonempty true notesSlide required on every page")
    notes_distinct = all(" ".join(page.get("body", [])).strip() != str(page.get("notes", "")).strip() for page in pages)
    _check(checks, "notes add presentation guidance", notes_distinct, "Notes must not merely duplicate visible bullets", critical=False)
    density = [{"slide": index, "bullets": len(page.get("body", [])), "max_bullet_chars": max([len(str(item)) for item in page.get("body", [])] or [0])} for index, page in enumerate(pages, 1) if len(page.get("body", [])) > 5 or any(len(str(item)) > 260 for item in page.get("body", []))]
    _check(checks, "readable page content density", not density, density or "At most 5 bullets and 260 characters per bullet", critical=False)

    slide_by_number = {item.get("slide"): item for item in build.get("slides", [])}
    rendered_pages = []
    hybrid_mismatches = []
    for number, original in enumerate(pages, 1):
        page = dict(original)
        if page.get("edit_mode") in ("preserve", "surgical"):
            actual = slide_by_number.get(number, {})
            texts = list(actual.get("texts", []))
            page["title"] = texts[0] if texts else ""
            page["body"] = texts[1:]
            page["claim"] = "\n".join(texts)
            page["notes"] = actual.get("notes", "")
            expected = norm(" ".join([str(original.get("title", "")), *original.get("body", [])]))
            observed = norm(" ".join(texts))
            if expected != observed or norm(original.get("notes", "")) != norm(actual.get("notes", "")):
                hybrid_mismatches.append({"slide": number, "expected_text": expected, "actual_text": observed, "expected_notes": original.get("notes", ""), "actual_notes": actual.get("notes", "")})
            quotes = [norm(item.get("quote")) for item in evidence if item.get("slide") == number and item.get("match")]
            numeric = _numeric_provenance("\n".join([*texts, str(actual.get("notes", ""))]), quotes)
            checks.append({"check": "slide %d rendered numeric provenance" % number, "result": numeric["result"], "detail": numeric["missing_numbers"] or "Every numeric token in the actual slide and notes occurs in matched evidence", "critical": True})
        rendered_pages.append(page)
    _check(checks, "pages.json matches actual hybrid slide content", not hybrid_mismatches, hybrid_mismatches or "Hybrid page models match actual slide text and notes")

    guards = audit_guards(rendered_pages, source_index)
    bad_citations = [item for item in guards["citations"] if item["result"] == "fail"]
    _check(checks, "figure/table/equation references exist in sources", not bad_citations, bad_citations or guards["citations"] or "No explicit figure/table/equation labels used")
    bad_protected = [item for item in guards["protected_tokens"] if item["result"] == "fail"]
    _check(checks, "protected scientific tokens unchanged or explicitly evidence-backed", not bad_protected, bad_protected or guards["protected_tokens"] or "No surgical scientific-token changes")
    write_json(out / "citation_audit.json", guards)

    preservation = build.get("preservation", [])
    preserve_bad = [item for item in preservation if item.get("edit_mode") == "preserve" and not (item.get("preserved_xml") and item.get("preserved_rels") and item.get("preserved_notes"))]
    surgical_bad = [item for item in preservation if item.get("edit_mode") == "surgical" and not (item.get("surgical_integrity") and item.get("notes_xml_integrity", True))]
    _check(checks, "untouched source slides preserved exactly", not preserve_bad, preserve_bad or "All preserve-mode slide XML/rels/notes are byte-identical")
    _check(checks, "surgical edits change text only", not surgical_bad, surgical_bad or "All surgical slide/notes XML is structurally unchanged outside text values")
    write_json(out / "preservation.json", {"case_id": case_data["case_id"], "slides": preservation})
    roles = {str(page.get("role", "")).casefold() for page in pages}
    narrative = {
        "question": any(any(word in role for word in ("question", "background", "title", "opening")) for role in roles),
        "method": any(any(word in role for word in ("method", "approach", "design")) for role in roles),
        "result": any(any(word in role for word in ("result", "finding", "evaluation")) for role in roles),
        "limitation": any(any(word in role for word in ("limitation", "uncertainty", "caveat")) for role in roles),
        "conclusion": any(any(word in role for word in ("conclusion", "takeaway", "summary")) for role in roles),
    }
    _check(checks, "research narrative roles", all(narrative.values()), narrative)
    _check(checks, "no unresolved text overflow", not build.get("overflow"), build.get("overflow", []))
    _check(checks, "all requested visuals resolved", not build.get("errors"), build.get("errors", []))
    deck = Path(deck_path)
    inspected = None
    try:
        with zipfile.ZipFile(deck, "r") as archive:
            corrupt = archive.testzip()
            autofit = []
            for report in build.get("slides", []):
                part = report.get("part")
                if part in archive.namelist():
                    text = archive.read(part)
                    if b"normAutofit" in text or b"spAutoFit" in text:
                        autofit.append(part)
        inspected = inspect_deck(deck)
        _check(checks, "editable PPTX package opens", corrupt is None, {"bytes": deck.stat().st_size, "zip_error": corrupt})
        _check(checks, "PPTX slide order and count", len(inspected["slides"]) == len(pages), {"pptx": len(inspected["slides"]), "pages_json": len(pages)})
        _check(checks, "true notes slides retained", all(slide.get("notes", "").strip() for slide in inspected["slides"]), [slide["number"] for slide in inspected["slides"] if not slide.get("notes", "").strip()])
        _check(checks, "actual slide-layout relationship per slide", all(slide.get("layout_part") for slide in inspected["slides"]), [slide["number"] for slide in inspected["slides"] if not slide.get("layout_part")])
        _check(checks, "automatic text compression disabled", not autofit, autofit or "No normAutofit/spAutoFit in generated slide parts")
    except Exception as exc:
        _check(checks, "editable PPTX package opens", False, str(exc))
    preserved, preservation_detail = _template_preserved(base_path, str(deck))
    _check(checks, "organizer master/layout/theme preserved", preserved, preservation_detail, critical=base_path is not None)
    pdf_ok = bool(export.get("pdf")) and (out / str(export.get("pdf"))).is_file()
    _check(checks, "real PDF export", pdf_ok, export.get("errors", []))
    _check(checks, "PDF page count", export.get("page_count") == len(pages), {"pdf": export.get("page_count"), "pptx": len(pages)})
    previews = export.get("previews", [])
    previews_ok = len(previews) == len(pages) and all(item.get("bytes", 0) >= 1000 and item.get("dimensions") for item in previews)
    _check(checks, "nonblank per-page PNG previews", previews_ok, {"count": len(previews), "small_or_invalid": [item for item in previews if item.get("bytes", 0) < 1000 or not item.get("dimensions")]})
    if previews:
        dimensions = {tuple(item.get("dimensions") or []) for item in previews}
        _check(checks, "consistent preview page geometry", len(dimensions) == 1, sorted(dimensions))
    fonts_ok, font_detail = _font_embedding(export)
    _check(checks, "exported PDF fonts embedded", fonts_ok, font_detail, critical=False)
    artifacts = {
        "editable_source": "deck.pptx", "exports": [name for name in [export.get("pdf")] if name],
        "preview": previews[0]["file"] if previews else None,
        "previews": [item["file"] for item in previews], "pdf": export.get("pdf"),
        "pages": "pages.json", "outline": "outline.json", "evidence": "evidence.json",
        "layout_map": "layout_map.json", "page_report": "page_report.json", "preservation": "preservation.json", "citation_audit": "citation_audit.json", "diff": "diff.json", "versions": "versions/",
        "source_index": "source_index.json", "run_log": "run_log.json",
    }
    layout_map = {"template_base": base_path, "slides": build.get("slides", []), "slide_width": build.get("slide_width"), "slide_height": build.get("slide_height"), "template_preservation": preservation_detail, "media": build.get("media", [])}
    write_json(out / "layout_map.json", layout_map)
    page_report = []
    for number, page in enumerate(rendered_pages, 1):
        related_checks = [item for item in checks if item.get("check", "").startswith("slide %d " % number)]
        page_overflow = [item for item in build.get("overflow", []) if str(item.get("page_id")) == str(page.get("id"))]
        page_errors = [item for item in build.get("errors", []) if str(item.get("page_id")) == str(page.get("id"))]
        slide_layout = next((item for item in build.get("slides", []) if item.get("slide") == number), {})
        page_report.append({
            "slide": number, "page_id": page.get("id"), "role": page.get("role"),
            "edit_mode": page.get("edit_mode", "generated"), "source_slide": page.get("source_slide"),
            "claim": page.get("claim"), "title": page.get("title"), "body": page.get("body", []),
            "notes": page.get("notes", ""), "evidence": [item for item in evidence if item.get("slide") == number],
            "citations": [item for item in guards["citations"] if item.get("slide") == number],
            "protected_tokens": [item for item in guards["protected_tokens"] if item.get("slide") == number],
            "layout": slide_layout.get("layout"), "layout_part": slide_layout.get("layout_part"),
            "preserved_xml": slide_layout.get("preserved_xml"), "surgical_integrity": slide_layout.get("surgical_integrity"),
            "placeholders": slide_layout.get("placeholders", []), "preview": previews[number - 1]["file"] if number <= len(previews) else None,
            "overflow": page_overflow, "errors": page_errors, "verification": related_checks,
            "result": "pass" if not page_overflow and not page_errors and all(item.get("result") == "pass" for item in related_checks) else "fail",
        })
    write_json(out / "page_report.json", {"case_id": case_data["case_id"], "pages": page_report})
    verification_path = out / "verification.json"
    context = {
        "artifacts": artifacts, "document": document, "evidence": evidence,
        "outline": outline_from_pages(document),
        "layout_map": layout_map, "page_report": page_report, "preservation": preservation, "citation_audit": guards, "diff": history, "change_log": change_log,
        "verification": checks, "missing_information": missing, "uncertainty": uncertainty,
        "source_index": source_index,
        "input_provenance": [{"source_id": item.get("id"), "path": item.get("path"), "sha256": item.get("sha256"), "bytes": item.get("bytes")} for item in source_index.get("sources", []) if item.get("name") != "task.md"],
    }
    result, contract_missing = build_final_result(case_data, context, curated_contract)
    _check(checks, "output_contract required fields", not contract_missing, contract_missing or "Every required key has a non-empty value")
    result["verification"] = checks
    write_json(verification_path, {"checks": checks})
    critical_failures = [item for item in checks if item.get("result") == "fail" and item.get("critical", True)]
    input_blocking = [item for item in missing if str(item.get("field", "")).startswith(("case", "output_contract", "materials", "task.md", "source:"))]
    if critical_failures or result.get("missing_information"):
        status = "blocked" if contract_missing or input_blocking or case_data["parse"]["status"] == "failed" else "incomplete"
    else:
        status = "complete"
    result["case_status"] = status
    for field in case_data.get("contract_fields", []):
        if field.casefold() in ("status", "case_status", "completion_status"):
            result[field] = status
    result["uncertainty"] = list(dict.fromkeys(str(item) for item in uncertainty))
    write_result(out, result)
    return result
