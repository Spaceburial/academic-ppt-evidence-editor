---
name: academic-ppt-evidence-editor
description: Use when asked to generate, edit, compress, expand, translate, retarget, or reorder an academic presentation from papers, research materials, a template, or an actual starting deck. Reads /input/case.json and task.md; writes an editable evidence-mapped PPTX, PDF/PNG previews, notes, diffs, and result.json.
---

## Workflow
1. Read `/input/case.json` and `/input/task.md`. Copy exact `output_contract` keys, audience, language, time and slide-count limits; identify the actual template and starting deck. One run handles one case only.
2. Run `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --prepare`. Do not install packages or call external APIs; PPTX I/O is standard-library OOXML.
3. Read `/app/work/source_digest.md`, `brief.json`, `evidence_candidates.json`, `starting_deck.json`, and `template_map.json`. Candidate roles are retrieval aids only: verify every chosen quote and its context in the cited full page under `extracted/`; inspect the actual starting deck/template, not filenames or domain labels.
4. Rewrite `/app/work/pages.json` as the only content source of truth. Follow `schema/pages.schema.json`: exact page order and count; one source-bounded claim per page; at most 5 concise bullets (260 characters each); distinct notes for transitions/emphasis; explicit research question, methods, results, limitations, and conclusion. Do not merely keep generic fallback titles.
5. Give every page evidence `{source,page,quote}` (or slide/row/field). Quotes must occur verbatim after whitespace normalization; every displayed/notes number must occur in a matched quote. Preserve units, sign, precision, figure/table numbers, and uncertainty. Never invent or round values.
6. Implement `edit_operations` (compress/expand/retarget/translate/reorder). For local edits to an actual starting deck, copy `starting_deck.json:editable_pages`. Keep unaffected pages as `{source_slide:N,edit_mode:"preserve"}` so slide XML, relationships, media and notes remain byte-identical. For local text/notes changes use `edit_mode:"surgical"` with exact `replacements:[{old,new}]`; update title/body/notes to the requested final content. Each old string must be unique within one source paragraph; cross-run text is supported. Set `allow_fact_change:true` only for an intentional evidence-backed numeric/citation change. Use generated pages only for new or globally redesigned slides.
7. For visuals inspect `visual_catalog.json` full-page previews and original captions, then use PDF `{source,page,bbox:[left,top,right,bottom]}` with normalized coordinates, or original deck `{source,slide,image}` on generated pages. When a relevant source figure exists, place it on its corresponding result slide; if no crop can be verified, record the gap. Preserve/surgical pages reject new visuals rather than disturbing existing objects. No placeholders or synthetic data curves.
8. If automatic contract mapping is insufficient, write `/app/work/contract_values.json` as `{"values":{"exact_output_key":verified_value}}`. Then run `python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --pages /app/work/pages.json`.
9. Inspect `result.json`, `page_report.json`, `preservation.json`, `citation_audit.json`, `verification.json`, `diff.json`, PDF and every page PNG (at least all flagged pages plus first/middle/last). If evidence, protected-token, preservation, overflow, rendering, or contract checks fail, revise only `pages.json`/contract values and rerender. Keep the final version unambiguous.

## Validation
- `result.json` contains `case_id` and every original contract key at root; required values are nonempty, `parse.status` and `case_status` are distinct, and `complete` requires every critical check to pass.
- PPTX opens; requested page count/order, narrative roles, true notesSlide parts, layout relationships, and inherited master/layout/theme parts all verify. Preserve pages are byte-identical; surgical pages change only text values, with valid backlinks and final-text agreement.
- Evidence covers at least five items when the deck has five pages, with exact quote/locator matches and numeric provenance per page. Figure/table/equation labels must exist in a source; scientific-token edits require explicit evidence-backed authorization.
- `deck.pdf` and one nonblank PNG per slide exist; PDF page count and preview geometry match; inspect cropping, overflow, font substitution, captions and image aspect ratio.
- `pages.json`, `outline.json`, `evidence.json`, `page_report.json`, `layout_map.json`, `run_log.json`, `diff.json`, and `versions/vN/` support independent replay. Roll back with `--rollback N`.

## Failure modes
| Symptom | Action |
|---|---|
| Missing case field/material | Record `missing_information`; use `blocked`, never fabricate |
| Sparse/scanned PDF | Mark OCR need and partial evidence; do not claim unread content |
| Missing visual or coordinates | Omit it and record the gap; never substitute a placeholder |
| Text overflow | Shorten/split within page budget; never enable auto-fit or silently truncate |
| Ambiguous/missing surgical replacement | Inspect `starting_deck.json`; use a longer unique source string, never approximate |
| Protected number/citation changed | Restore it, or supply exact new-value evidence plus `allow_fact_change:true` |
| Export/renderer unavailable | Retain editable PPTX and exact error; mark incomplete |
| Unknown contract key | Fill from verified output via `contract_values.json`, else blocked |

## Budget
900 seconds and 64 model requests per case. Prepare once, curate once, render once, then repair only failed checks. Save partial JSON early; reserve time for real PDF/PNG export and inspection.
