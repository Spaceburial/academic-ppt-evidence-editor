#!/usr/bin/env python3
"""One-case academic presentation generation/editing pipeline (stdlib core)."""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import time
import traceback
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from lib.caseio import choose_presentations, load_case, read_json, write_json
from lib.catalog import build_support_catalogs
from lib.content import make_auto_pages, normalize_pages, outline_from_pages
from lib.evidence import verify_page_evidence
from lib.exporter import export_deck
from lib.ooxml import build_deck, extract_deck_text
from lib.result import initial_result, write_result
from lib.sources import extract_materials, probe_environment, resolve_visual
from lib.verify import verify_and_write
from lib.versions import change_log, save_version


def arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate/edit one evidence-mapped academic deck; no third-party package is required for PPTX I/O.")
    parser.add_argument("--case", required=True, help="Path to one case.json; never process multiple cases")
    parser.add_argument("--out", required=True, help="Final output directory, normally /app/output")
    parser.add_argument("--work", help="Intermediate directory, normally /app/work")
    parser.add_argument("--pages", help="Agent-curated pages.json; rendering reads this single source of truth")
    parser.add_argument("--prepare", action="store_true", help="Extract sources and write editable pages/contract skeletons, then stop")
    parser.add_argument("--rollback", type=int, metavar="N", help="Rebuild from versions/vN/pages.json as a new recorded version")
    return parser.parse_args()


def _starting_snapshot(path: str | None, case_id: str) -> dict[str, Any] | None:
    if not path:
        return None
    try:
        slides = extract_deck_text(path)
    except Exception:
        return None
    pages = []
    for number in sorted(slides):
        item = slides[number]
        texts = [str(text) for text in item.get("texts", []) if str(text).strip()]
        title = texts[0] if texts else "Source slide %d" % number
        body = texts[1:]
        quote = "\n".join(texts)
        pages.append({"id": "p%02d" % number, "role": "source", "title": title, "body": body, "notes": item.get("notes", ""), "evidence": [{"source": path, "page": number, "quote": quote}] if quote else []})
    return {"case_id": case_id, "curation": {"status": "starting-deck"}, "pages": pages}


def _curated_contract(work: Path, pages_path: str | None) -> dict[str, Any]:
    candidates = [work / "contract_values.json"]
    if pages_path:
        candidates.append(Path(pages_path).resolve().parent / "contract_values.json")
    for candidate in candidates:
        value = read_json(candidate, None)
        if isinstance(value, dict):
            if isinstance(value.get("values"), dict):
                value = value["values"]
            return {key: item for key, item in value.items() if not key.startswith("_") and item is not None}
    return {}


def _write_failure(out: Path, case_data: dict[str, Any], message: str, trace: str) -> None:
    result = read_json(out / "result.json", None) or initial_result(case_data, out)
    result["case_status"] = "failed" if case_data.get("parse", {}).get("status") == "failed" else "incomplete"
    result.setdefault("missing_information", []).append({"field": "runtime", "reason": message})
    result.setdefault("verification", []).append({"check": "pipeline completed", "result": "fail", "detail": message, "critical": True})
    result["uncertainty"] = list(result.get("uncertainty", [])) + ["Partial artifacts, if present, are retained; see run_log.json for the failure stage."]
    write_result(out, result)
    log = read_json(out / "run_log.json", {"events": []})
    log.setdefault("events", []).append({"stage": "pipeline", "returncode": 1, "stderr": message, "traceback": trace[-6000:]})
    write_json(out / "run_log.json", log)


def main() -> int:
    args = arguments()
    started = time.monotonic()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    if args.work:
        work = Path(args.work).resolve()
    elif Path("/app").is_dir():
        work = Path("/app/work")
    else:
        work = out.parent / (out.name + "_work")
    work.mkdir(parents=True, exist_ok=True)
    case_data = load_case(args.case)
    initial_result(case_data, out)
    probe_environment(out)
    try:
        source_index, extraction_missing = extract_materials(case_data.get("materials", []), work, out)
        curated_input = read_json(args.pages, None) if args.pages else None
        missing = list(case_data.get("missing_information", [])) + extraction_missing
        template_path, starting_path = choose_presentations(case_data.get("materials", []))
        support_catalogs = build_support_catalogs(case_data, source_index, template_path, starting_path, work, out)
        auto_document = make_auto_pages(case_data, source_index)
        auto_document = normalize_pages(auto_document, case_data)
        work_pages = work / "pages.json"
        if not args.pages or Path(args.pages).resolve() != work_pages.resolve():
            write_json(work_pages, auto_document)
        write_json(work / "outline.json", outline_from_pages(auto_document))
        contract_skeleton = work / "contract_values.json"
        if not contract_skeleton.exists():
            write_json(contract_skeleton, {"_instructions": "Optional: map exact output_contract keys to verified values. Delete the underscore key or leave it; only declared contract keys are consumed.", "values": {}})
        brief = {
            "case_id": case_data["case_id"], "one_case_only": True, "requested_slide_count": case_data.get("requested_slide_count"),
            "slide_count_source": case_data.get("slide_count_source"), "template": template_path, "starting_deck": starting_path,
            "pages_source_of_truth": str(work / "pages.json"), "edit_operations": auto_document.get("edit_operations", []),
            "support_catalogs": {"evidence": str(work / "evidence_candidates.json"), "visuals": str(work / "visual_catalog.json"), "template": str(work / "template_map.json"), "starting_deck": str(work / "starting_deck.json")},
            "agent_next": "Read source_digest.md, evidence_candidates.json and cited full pages; inspect visual_catalog/template_map/starting_deck; replace fallback pages with concise scientific claims, exact evidence, notes and source visuals; then rerun with --pages.",
        }
        write_json(work / "brief.json", brief)
        write_json(out / "brief.json", brief)
        if args.prepare:
            result = read_json(out / "result.json", {})
            result["case_status"] = "blocked" if missing else "incomplete"
            result["missing_information"] = missing
            result["uncertainty"] = ["Preparation complete only. Agent curation, rendering and final verification have not yet run."]
            result["verification"] = [{"check": "source preparation", "result": "pass", "detail": "source_index.json, pages.json and contract_values.json are ready"}]
            write_result(out, result)
            return 0

        reason = "Initial generation from supplied materials"
        if args.rollback is not None:
            rollback_path = out / "versions" / ("v%d" % args.rollback) / "pages.json"
            document = read_json(rollback_path, None)
            if not isinstance(document, dict):
                raise ValueError("Rollback version does not exist: " + str(rollback_path))
            document = normalize_pages(document, case_data)
            document.setdefault("curation", {})["status"] = "curated"
            reason = "Rollback to v%d page model" % args.rollback
        elif args.pages:
            document = curated_input
            if not isinstance(document, dict):
                raise ValueError("Could not read curated pages: " + args.pages)
            document = normalize_pages(document, case_data)
            document.setdefault("curation", {})["status"] = "curated"
            reason = "Agent-curated generation/edit operations from task.md"
        else:
            document = auto_document
            reason = "Conservative source-only fallback render"
        previous = read_json(out / "pages.json", None)
        if not isinstance(previous, dict):
            previous = _starting_snapshot(starting_path, case_data["case_id"])
        write_json(out / "pages.json", document)
        write_json(out / "outline.json", outline_from_pages(document))

        visuals: dict[str, str] = {}
        for page in document["pages"]:
            resolved, error = resolve_visual(page, case_data.get("materials", []), work)
            if resolved:
                visuals[page["id"]] = resolved
            if error:
                missing.append({"field": "visual:" + str(page["id"]), "reason": error.get("reason", "visual extraction failed"), "detail": error})
        if not template_path:
            missing.append({"field": "template", "reason": "No actual PPTX template or starting deck was found; a clearly recorded fallback master was used"})
        deck_path = out / "deck.pptx"
        build = build_deck(template_path, document["pages"], visuals, deck_path, work_dir=str(work))
        version, current_diff = save_version(out, document, deck_path, previous, reason)
        history = read_json(out / "diff.json", {"rounds": []})
        export = export_deck(deck_path, out)
        evidence, evidence_checks = verify_page_evidence(document, source_index)
        write_json(out / "evidence.json", evidence)
        submission = SCRIPT_DIR / "SUBMISSION.md"
        if submission.is_file():
            shutil.copyfile(submission, out / "SUBMISSION.md")
        uncertainty = [
            "Text-fit checking uses deterministic Unicode width estimates; exported PDF/PNG checks remain necessary for renderer-specific layout.",
            "Only exact source quotes after whitespace normalization are accepted as evidence; interpretation must remain bounded by those quotes.",
        ]
        if document.get("curation", {}).get("status") == "fallback":
            uncertainty.append("This is the conservative fallback draft: generic role titles and source-extract bullets should be curated by the Harness Agent for final scientific presentation quality.")
        if not template_path:
            uncertainty.append("Fallback master used because no organizer PPTX template was discoverable.")
        if any(source.get("ocr_recommended") for source in source_index.get("sources", [])):
            uncertainty.append("At least one PDF has sparse extracted text and may require OCR; unread visual content is not treated as verified.")
        log = read_json(out / "run_log.json", {"events": []})
        log.setdefault("events", []).extend([
            {"stage": "stdlib-pptx-build", "returncode": 0 if not build.get("errors") else 1, "slides": len(build.get("slides", [])), "overflow": len(build.get("overflow", [])), "errors": build.get("errors", [])},
            {"stage": "version", "returncode": 0, "version": "v%d" % version, "changes": len(current_diff.get("changes", []))},
            {"stage": "export", "returncode": 0 if export.get("pdf") and not export.get("errors") else 1, "pdf": export.get("pdf"), "previews": len(export.get("previews", [])), "errors": export.get("errors", [])},
        ])
        log["elapsed_sec_before_verification"] = round(time.monotonic() - started, 3)
        write_json(out / "run_log.json", log)
        result = verify_and_write(
            case_data, out, document, source_index, evidence, evidence_checks, build, export,
            history, change_log(history), missing, uncertainty, _curated_contract(work, args.pages),
            deck_path, template_path,
        )
        log = read_json(out / "run_log.json", {"events": []})
        log["total_elapsed_sec"] = round(time.monotonic() - started, 3)
        log["case_status"] = result.get("case_status")
        write_json(out / "run_log.json", log)
        print(json.dumps({"case_id": result.get("case_id"), "case_status": result.get("case_status"), "slides": len(document["pages"]), "version": version, "elapsed_sec": log["total_elapsed_sec"], "output": str(out)}, ensure_ascii=False))
        return 0
    except Exception as exc:
        _write_failure(out, case_data, str(exc), traceback.format_exc())
        print(json.dumps({"case_id": case_data.get("case_id"), "case_status": "incomplete", "error": str(exc), "output": str(out)}, ensure_ascii=False))
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
