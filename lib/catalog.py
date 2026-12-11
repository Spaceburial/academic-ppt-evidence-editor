"""Preparation catalogs that reduce Agent search without adding scientific facts."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from .caseio import write_json
from .content import ROLE_KEYWORDS, _collect_candidates
from .ooxml import inspect_deck


def _matches(keyword: str, text: str) -> bool:
    folded = keyword.casefold()
    if re.fullmatch(r"[a-z]+", folded):
        return re.search(r"\b" + re.escape(folded) + r"s?\b", text) is not None
    return folded in text


def build_support_catalogs(case_data: dict[str, Any], source_index: dict[str, Any], template_path: str | None, starting_path: str | None, work_dir: str | Path, out_dir: str | Path) -> dict[str, Any]:
    work = Path(work_dir)
    out = Path(out_dir)
    candidates = _collect_candidates(source_index)
    role_buckets: dict[str, list[dict[str, Any]]] = {}
    numeric_facts = []
    for position, candidate in enumerate(candidates):
        quote = candidate["quote"]
        lowered = quote.casefold()
        base = {"source_id": candidate["source"]["id"], "source": candidate["source"]["path"], "page": candidate["page"], "quote": quote}
        if re.search(r"\d", quote):
            numeric_facts.append(base)
        for role, keywords in ROLE_KEYWORDS.items():
            score = sum(3 for keyword in keywords if _matches(keyword, lowered))
            if role == "result" and score and re.search(r"\d", quote):
                score += 2
            if 45 <= len(quote) <= 280:
                score += 1 if score else 0
            if score:
                role_buckets.setdefault(role, []).append({"score": score, "position": position, **base})
    selected_roles = {}
    for role, rows in role_buckets.items():
        rows.sort(key=lambda row: (-row["score"], row["position"]))
        selected_roles[role] = [{key: value for key, value in row.items() if key not in ("score", "position")} for row in rows[:15]]
    evidence_catalog = {
        "case_id": case_data["case_id"],
        "derivation": "Exact extracted sentences grouped by likely narrative role; labels are retrieval aids, not scientific conclusions. Verify context in the cited full page before use.",
        "roles": selected_roles,
        "numeric_facts": numeric_facts[:100],
        "visual_candidates": [candidate for source in source_index.get("sources", []) for candidate in source.get("visual_candidates", [])],
    }
    write_json(work / "evidence_candidates.json", evidence_catalog)
    write_json(out / "evidence_candidates.json", evidence_catalog)
    visual_catalog = {"case_id": case_data["case_id"], "items": evidence_catalog["visual_candidates"], "rule": "A preview is the full source page, not the final crop. Inspect it and provide a normalized bbox; never treat this catalog as permission to invent a figure."}
    write_json(work / "visual_catalog.json", visual_catalog)
    write_json(out / "visual_catalog.json", visual_catalog)

    if template_path:
        try:
            template_map = {"status": "ok", "path": template_path, **inspect_deck(template_path)}
        except Exception as exc:
            template_map = {"status": "failed", "path": template_path, "error": str(exc)}
    else:
        template_map = {"status": "missing", "path": None}
    write_json(work / "template_map.json", template_map)
    write_json(out / "template_map.json", template_map)

    if starting_path:
        try:
            inspection = inspect_deck(starting_path)
            starting = {"status": "ok", "path": starting_path, **inspection}
            editable_pages = []
            for slide in inspection.get("slides", []):
                texts = list(slide.get("content_texts", slide.get("texts", [])))
                notes = str(slide.get("notes", "") or "")
                visible_quote = "\n".join(texts).strip()
                evidence = [{"source": starting_path, "slide": slide["number"], "quote": visible_quote}] if visible_quote else []
                if notes:
                    evidence.append({"source": starting_path, "slide": slide["number"], "field": "notes", "quote": notes})
                editable_pages.append({
                    "id": "p%02d" % slide["number"], "source_slide": slide["number"], "edit_mode": "preserve",
                    "role": "source", "title": texts[0] if texts else "Source slide %d" % slide["number"],
                    "claim": texts[0] if texts else "Source slide %d" % slide["number"], "body": texts[1:],
                    "notes": notes, "evidence": evidence,
                })
            starting["editable_pages"] = editable_pages
            starting["edit_guidance"] = "Copy editable_pages for unchanged pages and keep edit_mode=preserve. For local text changes use edit_mode=surgical plus replacements:[{old,new}] and final title/body/evidence; set allow_fact_change=true only for an intentional evidence-backed numeric or citation change. If original notes are absent, add notes through surgical mode. Global redesign/retargeting may use generated pages instead."
        except Exception as exc:
            starting = {"status": "failed", "path": starting_path, "error": str(exc)}
    else:
        starting = {"status": "not_provided", "path": None, "slides": []}
    write_json(work / "starting_deck.json", starting)
    write_json(out / "starting_deck.json", starting)
    return {"evidence_candidates": evidence_catalog, "visual_catalog": visual_catalog, "template_map": template_map, "starting_deck": starting}
