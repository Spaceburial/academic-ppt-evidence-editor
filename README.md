# Academic PPT Evidence Editor

Generate or edit one academic presentation while preserving scientific provenance, actual template inheritance, speaker notes, and page-level versions. The deliverable is a Skill, not a pre-generated deck.

## Runtime and dependencies

- Python 3 with standard library for case parsing, PDF text orchestration, OOXML PPTX reading/writing, notes, image sizing, diffs, and verification. No `pip`, `python-pptx`, network API, or embedded binary template is required.
- `pdftotext`/`pdfinfo` for source PDF extraction; `pdftoppm` for source regions and page previews; `pdffonts` for export inspection.
- LibreOffice or `soffice` for real PPTX→PDF rendering. If unavailable, the editable PPTX is retained and the result remains incomplete; no fake preview is created.

## Call sequence

```bash
python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --prepare
# Agent reads /app/work/source_digest.md and cited full pages, then edits /app/work/pages.json.
python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --pages /app/work/pages.json
```

Running without `--prepare` or `--pages` produces a conservative source-extract fallback and a complete verification record. Agent curation is recommended for scientific narrative quality. Each invocation processes exactly one case.

## Inputs and editing model

`case.json` and `task.md` determine the contract, exact slide count, audience, language, and editing instruction. Actual PDF/PPTX/Markdown/text/CSV/JSON files are discovered from JSON references and `/input`. A PPTX explicitly identified as a template/master is preferred as the base; an actual starting deck can serve as both content baseline and template.

Only `pages.json` controls final page content. Its evidence quotes must match the cited extracted page after whitespace normalization. Numeric tokens in visible content and notes must also occur in a matched quote. Source visuals are PDF regions with normalized `bbox` coordinates or original PNG/JPEG media from a starting deck; missing coordinates are reported rather than replaced with placeholders.

For local editing, `starting_deck.json:editable_pages` supplies positional page models. `edit_mode:"preserve"` reuses the exact original slide XML, relationships, notes and media; `edit_mode:"surgical"` clones one source slide and applies unique exact `replacements` within a paragraph, including across text runs, while preserving all non-text structure. New visuals are rejected in these modes. Numeric/citation changes additionally require `allow_fact_change:true` and matched new-value evidence. Generated pages remain available for new slides and global redesigns.

Optional `/app/work/contract_values.json` has the form `{"values":{"exact_output_contract_key":verified_value}}`. It is used only when automatic mapping cannot faithfully populate an organizer-defined field.

## Outputs

`/app/output` contains `deck.pptx`, `deck.pdf`, `page-01.png…`, `pages.json`, `outline.json`, `evidence.json`, `page_report.json`, `preservation.json`, `citation_audit.json`, `layout_map.json`, `source_index.json`, `verification.json`, `export_report.json`, `run_log.json`, `diff.json`, `versions/vN/`, `probe.json`, and `result.json`. Preparation also emits `evidence_candidates.json`, `visual_catalog.json`, `template_map.json`, and `starting_deck.json`: exact source-sentence retrieval aids, full source-page previews for crop selection, actual layout/placeholder geometry, and original slide/media locators. The result mirrors all original `output_contract` keys at root, records input SHA-256/byte provenance, and separates parse status from case completion.

Every render creates an immutable page/deck snapshot and a field-level diff. To rebuild from an earlier page model as a new recorded version:

```bash
python3 /skills/weekly-skill/run.py --case /input/case.json --out /app/output --rollback 1
```

## Validation and limits

The verifier checks contract coverage, exact slide count, narrative roles, notes, quote/locator and numeric provenance, figure/table/equation reference existence, protected scientific-token changes, unresolved overflow, PPTX integrity, slide order, layout relationships, unchanged master/layout/theme parts, PDF pages, nonblank previews, and font reporting. Hybrid pages are checked again against actual rendered text; preserve pages must be byte-identical and surgical pages structurally unchanged outside text. `page_report.json` joins each claim, evidence set, notes, layout, preview, overflow state and page checks into one inspection record. `complete` is emitted only when all critical checks pass and no required field is missing.

Text fit is a deterministic estimate rather than renderer-specific font shaping. PDFs with sparse text require OCR or visual inspection. PDF visual regions need explicit normalized coordinates; whole-page excerpts require `full_page=true`. Surgical replacement does not cross paragraph boundaries, and notes edits retain the existing fixed paragraph/break structure or use a reported generated-notes fallback. Starting-deck EMF/SVG media and JPEG EXIF rotation are not converted by the stdlib writer. These limits are surfaced in `missing_information` or `uncertainty`.

## Minimal example

`examples/make_demo.py` creates a clearly labeled synthetic example outside the submission tree, generates an XML-only example template, and runs the complete pipeline:

```bash
python3 examples/make_demo.py
```

The example is not a formal test case or prepared answer. See `examples/example_source.md` and `examples/fake_case.json` for its input shape.
