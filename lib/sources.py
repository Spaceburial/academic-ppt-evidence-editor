"""Input extraction, environment probing, and source-faithful visual extraction."""
from __future__ import annotations

import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import time
import zipfile
from pathlib import Path
from typing import Any

from .caseio import write_json
from .ooxml import extract_deck_text, inspect_deck


def run_command(command: list[str], timeout: int = 60) -> dict[str, Any]:
    started = time.monotonic()
    try:
        completed = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout, check=False)
        return {
            "command": command, "returncode": completed.returncode,
            "stdout": completed.stdout.decode("utf-8", "replace"),
            "stderr": completed.stderr.decode("utf-8", "replace"),
            "duration_sec": round(time.monotonic() - started, 3),
        }
    except (OSError, subprocess.TimeoutExpired) as exc:
        return {"command": command, "returncode": None, "stdout": "", "stderr": str(exc), "duration_sec": round(time.monotonic() - started, 3)}


def probe_environment(out_dir: str | Path) -> dict[str, Any]:
    commands = ["libreoffice", "soffice", "pdftotext", "pdfinfo", "pdftoppm", "pdffonts", "pdfimages", "fc-list", "tesseract"]
    modules = ["pptx", "PIL", "fontTools", "fitz", "pymupdf", "cairosvg", "lxml", "yaml", "matplotlib"]
    report: dict[str, Any] = {
        "python": os.sys.version.split()[0],
        "stdlib_ooxml": True,
        "commands": {name: shutil.which(name) for name in commands},
        "modules": {name: bool(importlib.util.find_spec(name)) for name in modules},
        "fonts": [], "notes": ["Core PPTX reading/writing uses only the Python standard library."],
    }
    if shutil.which("fc-list"):
        result = run_command(["fc-list", ":lang=zh", "family"], timeout=15)
        if result["returncode"] == 0:
            report["fonts"] = sorted({line.strip() for line in result["stdout"].splitlines() if line.strip()})[:40]
    write_json(Path(out_dir) / "probe.json", report)
    return report


def _safe_stem(path: str, index: int) -> str:
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(path).stem).strip("_") or "source"
    return "S%02d_%s_%s" % (index, stem[:50], hashlib.sha256(path.encode("utf-8")).hexdigest()[:8])


def _sha256(path: str | Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _page_marked_text(pages: list[str]) -> str:
    return "\n".join("=== PAGE %d ===\n%s" % (number, text.strip()) for number, text in enumerate(pages, 1)) + "\n"


def _captions(text: str) -> list[str]:
    captions = []
    pattern = re.compile(r"^\s*(?:figure|fig\.?|table|图|表)\s*[SIVX0-9A-Z一二三四五六七八九十.-]*\s*[:.]?\s*.+$", re.IGNORECASE)
    for line in text.splitlines():
        clean = line.strip()
        if 4 <= len(clean) <= 500 and pattern.match(clean):
            captions.append(clean)
    return captions[:100]


def _extract_pdf(item: dict[str, Any], target: Path, log: list[dict[str, Any]]) -> tuple[str, list[str], dict[str, Any]]:
    path = item["path"]
    info: dict[str, Any] = {}
    info_result = run_command(["pdfinfo", path], timeout=30)
    log.append({"stage": "pdfinfo", "source": path, "returncode": info_result["returncode"], "duration_sec": info_result["duration_sec"], "stderr": info_result["stderr"][-1000:]})
    if info_result["returncode"] == 0:
        match = re.search(r"^Pages:\s+(\d+)", info_result["stdout"], re.MULTILINE)
        if match:
            info["declared_pages"] = int(match.group(1))
        match = re.search(r"^Page size:\s+([^\n]+)", info_result["stdout"], re.MULTILINE)
        if match:
            info["page_size"] = match.group(1).strip()
    result = run_command(["pdftotext", "-layout", path, "-"], timeout=75)
    log.append({"stage": "pdftotext", "source": path, "returncode": result["returncode"], "duration_sec": result["duration_sec"], "stderr": result["stderr"][-1000:]})
    if result["returncode"] != 0:
        raise RuntimeError("pdftotext failed: " + (result["stderr"].strip() or "unknown error"))
    text = result["stdout"]
    pages = text.split("\f")
    if pages and not pages[-1].strip():
        pages.pop()
    if not pages:
        pages = [""]
    return _page_marked_text(pages), pages, info


def _extract_pptx(item: dict[str, Any], target: Path, log: list[dict[str, Any]]) -> tuple[str, list[str], dict[str, Any]]:
    path = item["path"]
    started = time.monotonic()
    slides = extract_deck_text(path)
    pages = []
    for number in sorted(slides):
        entry = slides[number]
        text = "\n".join(entry.get("texts", []))
        if entry.get("notes"):
            text += "\n[NOTES]\n" + entry["notes"]
        pages.append(text)
    log.append({"stage": "stdlib-pptx-read", "source": path, "returncode": 0, "duration_sec": round(time.monotonic() - started, 3), "stderr": ""})
    inspected = inspect_deck(path)
    return _page_marked_text(pages), pages, {"declared_pages": len(pages), "layouts": inspected.get("layouts", [])}


def extract_materials(materials: list[dict[str, Any]], work_dir: str | Path, out_dir: str | Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    work = Path(work_dir)
    extracted_dir = work / "extracted"
    extracted_dir.mkdir(parents=True, exist_ok=True)
    entries: list[dict[str, Any]] = []
    logs: list[dict[str, Any]] = []
    missing: list[dict[str, Any]] = []
    for index, item in enumerate(materials, 1):
        path = item["path"]
        source_id = "S%02d" % index
        target = extracted_dir / (_safe_stem(path, index) + ".txt")
        entry: dict[str, Any] = {"id": source_id, **item, "sha256": None, "extracted_text": str(target), "status": "ok", "captions": []}
        try:
            entry["sha256"] = _sha256(path)
            entry["bytes"] = Path(path).stat().st_size
            suffix = item["suffix"]
            if suffix == ".pdf":
                marked, pages, info = _extract_pdf(item, target, logs)
            elif suffix == ".pptx":
                marked, pages, info = _extract_pptx(item, target, logs)
            else:
                raw = Path(path).read_bytes()
                if len(raw) > 2_000_000:
                    raise RuntimeError("Text source exceeds 2,000,000 bytes; split or selectively extract it")
                marked = raw.decode("utf-8-sig")
                pages = [marked]
                info = {"declared_pages": 1}
                marked = _page_marked_text(pages)
                logs.append({"stage": "text-read", "source": path, "returncode": 0, "duration_sec": 0, "stderr": ""})
            truncated = len(marked) > 3_000_000
            if truncated:
                marked = marked[:3_000_000]
                entry["status"] = "partial"
                missing.append({"field": "source:" + source_id, "reason": "Extracted text exceeded 3,000,000 characters; retained the first 3,000,000 characters only"})
            target.write_text(marked, encoding="utf-8", newline="\n")
            entry.update(info)
            entry["page_count"] = len(pages)
            entry["characters"] = len(marked)
            entry["captions"] = _captions(marked)
            if suffix == ".pdf":
                visual_candidates = []
                for page_number, page_text in enumerate(pages, 1):
                    for caption in _captions(page_text):
                        visual_candidates.append({"source_id": source_id, "source": path, "page": page_number, "caption": caption})
                entry["visual_candidates"] = visual_candidates
                preview_dir = work / "figure_pages"
                preview_dir.mkdir(parents=True, exist_ok=True)
                preview_pages = sorted({candidate["page"] for candidate in visual_candidates})[:6]
                for page_number in preview_pages:
                    output_base = preview_dir / ("%s_page_%d" % (source_id, page_number))
                    preview_result = run_command(["pdftoppm", "-f", str(page_number), "-l", str(page_number), "-singlefile", "-r", "100", "-png", path, str(output_base)], timeout=45)
                    logs.append({"stage": "source-page-preview", "source": path, "page": page_number, "returncode": preview_result["returncode"], "duration_sec": preview_result["duration_sec"], "stderr": preview_result["stderr"][-1000:]})
                    preview_path = output_base.with_suffix(".png")
                    for candidate in visual_candidates:
                        if candidate["page"] == page_number and preview_result["returncode"] == 0 and preview_path.is_file():
                            candidate["preview"] = str(preview_path)
                if len(preview_pages) < len({candidate["page"] for candidate in visual_candidates}):
                    entry["visual_preview_limit"] = "Only the first 6 pages containing figure/table captions were rasterized during preparation."
            if suffix == ".pdf" and sum(len(page.strip()) for page in pages) < 400:
                entry["status"] = "partial"
                entry["ocr_recommended"] = True
                missing.append({"field": "source:" + source_id, "reason": "PDF yielded fewer than 400 text characters; likely scanned. OCR or visual inspection is required before making factual claims."})
        except Exception as exc:
            entry["status"] = "failed"
            entry["error"] = str(exc)
            entry["page_count"] = 0
            missing.append({"field": "source:" + source_id, "reason": str(exc)})
            logs.append({"stage": "extract", "source": path, "returncode": 1, "duration_sec": 0, "stderr": str(exc)})
        entries.append(entry)
    index = {"sources": entries, "extraction_log": logs}
    write_json(work / "source_index.json", index)
    write_json(Path(out_dir) / "source_index.json", index)
    write_json(Path(out_dir) / "run_log.json", {"events": logs, "note": "Runtime command log; no network APIs are called."})
    digest_lines = ["# Extracted source map", "", "This is an extraction index, not a substitute for reading the cited pages.", ""]
    for entry in entries:
        digest_lines.extend([
            "## %s — %s" % (entry["id"], entry["name"]),
            "Path: `%s`" % entry["path"], "Status: %s; pages/slides: %s; characters: %s" % (entry["status"], entry.get("page_count", 0), entry.get("characters", 0)),
            "Extracted text: `%s`" % entry["extracted_text"], "",
        ])
        if entry.get("captions"):
            digest_lines.append("Captions:")
            digest_lines.extend("- " + caption for caption in entry["captions"][:30])
            digest_lines.append("")
        if entry.get("visual_candidates"):
            digest_lines.append("Visual candidate pages (inspect the real preview before choosing a normalized bbox):")
            for candidate in entry["visual_candidates"][:20]:
                digest_lines.append("- Page %d: %s%s" % (candidate["page"], candidate["caption"], "; preview `" + candidate["preview"] + "`" if candidate.get("preview") else ""))
            digest_lines.append("")
        if entry["status"] == "ok" and entry["name"] != "task.md":
            try:
                text = Path(entry["extracted_text"]).read_text(encoding="utf-8")
                digest_lines.extend(["Opening excerpt (verify against full extraction):", "```text", text[:3000], "```", ""])
            except OSError:
                pass
    (work / "source_digest.md").write_text("\n".join(digest_lines), encoding="utf-8", newline="\n")
    return index, missing


def _material_for(source: Any, materials: list[dict[str, Any]]) -> dict[str, Any] | None:
    if isinstance(source, dict):
        source = source.get("source") or source.get("path") or source.get("file")
    value = str(source or "")
    folded = value.casefold()
    for item in materials:
        if folded in (item["path"].casefold(), item["name"].casefold()):
            return item
    for item in materials:
        if folded and (folded in item["path"].casefold() or Path(item["path"]).stem.casefold() == folded):
            return item
    return None


def resolve_visual(page: dict[str, Any], materials: list[dict[str, Any]], work_dir: str | Path) -> tuple[str | None, dict[str, Any] | None]:
    """Rasterize an explicitly located source region; never invent a visual."""
    visual = page.get("visual")
    if not isinstance(visual, dict) or not visual:
        return None, None
    page_id = str(page.get("id", "page"))
    item = _material_for(visual.get("source"), materials)
    if item is None:
        return None, {"page_id": page_id, "reason": "Visual source file was not found", "visual": visual}
    suffix = item["suffix"]
    target_dir = Path(work_dir) / "visuals"
    target_dir.mkdir(parents=True, exist_ok=True)
    if suffix == ".pdf":
        try:
            source_page = int(visual.get("page", 0))
        except (TypeError, ValueError):
            source_page = 0
        if source_page < 1:
            return None, {"page_id": page_id, "reason": "PDF visual requires a positive source page"}
        dpi = min(180, max(100, int(visual.get("dpi", 140))))
        bbox = visual.get("bbox")
        command = ["pdftoppm", "-f", str(source_page), "-l", str(source_page), "-singlefile", "-r", str(dpi)]
        if bbox is not None:
            if not isinstance(bbox, list) or len(bbox) != 4:
                return None, {"page_id": page_id, "reason": "bbox must be [left, top, right, bottom] in normalized page coordinates"}
            try:
                left, top, right, bottom = [float(value) for value in bbox]
                if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
                    raise ValueError("bbox outside page")
                info = run_command(["pdfinfo", "-f", str(source_page), "-l", str(source_page), item["path"]], timeout=20)
                match = re.search(r"Page\s+\d+\s+size:\s+([0-9.]+)\s+x\s+([0-9.]+)\s+pts", info["stdout"])
                if not match:
                    match = re.search(r"Page size:\s+([0-9.]+)\s+x\s+([0-9.]+)\s+pts", info["stdout"])
                if not match:
                    raise ValueError("Could not determine PDF page dimensions")
                width_pts, height_pts = float(match.group(1)), float(match.group(2))
                width_px, height_px = width_pts * dpi / 72.0, height_pts * dpi / 72.0
                x = max(0, int(left * width_px))
                y = max(0, int(top * height_px))
                w = max(1, min(int((right - left) * width_px + 2), int(width_px) - x))
                h = max(1, min(int((bottom - top) * height_px + 2), int(height_px) - y))
                command += ["-x", str(x), "-y", str(y), "-W", str(w), "-H", str(h)]
            except (ValueError, TypeError) as exc:
                return None, {"page_id": page_id, "reason": "Invalid PDF crop: " + str(exc)}
        elif not visual.get("full_page"):
            return None, {"page_id": page_id, "reason": "PDF visual needs a normalized bbox; full_page=true is required for an intentional whole-page excerpt"}
        output_base = target_dir / (re.sub(r"[^A-Za-z0-9_.-]", "_", page_id) + "_p" + str(source_page))
        command += ["-png", item["path"], str(output_base)]
        result = run_command(command, timeout=60)
        output = output_base.with_suffix(".png")
        if result["returncode"] != 0 or not output.is_file() or output.stat().st_size < 100:
            return None, {"page_id": page_id, "reason": "pdftoppm visual extraction failed", "stderr": result["stderr"][-1000:]}
        return str(output), None
    if suffix == ".pptx":
        try:
            slide_number = int(visual.get("slide", visual.get("page", 0)))
            image_index = int(visual.get("image", 1)) - 1
            inspected = inspect_deck(item["path"])
            slide = next(slide for slide in inspected["slides"] if slide["number"] == slide_number)
            media_part = slide["images"][image_index]
            if media_part.startswith(("http:", "https:")):
                raise ValueError("External image relationships are not fetched")
            with zipfile.ZipFile(item["path"], "r") as archive:
                data = archive.read(media_part)
            extension = Path(media_part).suffix.lower()
            if extension not in (".png", ".jpg", ".jpeg"):
                raise ValueError("Only source PNG/JPEG media can be embedded without conversion")
            output = target_dir / (re.sub(r"[^A-Za-z0-9_.-]", "_", page_id) + "_slide%d_image%d%s" % (slide_number, image_index + 1, extension))
            output.write_bytes(data)
            return str(output), None
        except Exception as exc:
            return None, {"page_id": page_id, "reason": "Could not extract starting-deck image: " + str(exc)}
    return None, {"page_id": page_id, "reason": "Visual extraction supports source PDF pages/regions and starting-deck PNG/JPEG media"}
