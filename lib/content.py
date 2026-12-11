"""Conservative source-only fallback outline and page-model helpers."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any


ROLE_SEQUENCE = ["question", "background", "method", "result", "result", "discussion", "limitation", "conclusion"]
ROLE_KEYWORDS = {
    "question": ("research question", "objective", "aim", "hypothesis", "problem", "asks whether", "we investigate", "this study", "研究问题", "研究目的", "目标", "假设"),
    "background": ("background", "introduction", "previous", "prior work", "prior", "背景", "引言", "已有研究"),
    "method": ("method", "materials", "experiment", "procedure", "dataset", "model", "comparison", "compared", "analysis", "analyzed", "collected", "measured", "reviewers", "simulation", "calculated", "implemented", "方法", "材料", "实验", "数据", "比较", "测量", "分析"),
    "result": ("result", "we found", "showed", "observed", "outperform", "accuracy", "reduced", "increased", "decreased", "improved", "achieved", "yielded", "median", "performance", "outcome", "significant", "结果", "发现", "表明", "提高", "下降", "上升", "提升", "达到", "显著"),
    "discussion": ("discussion", "interpret", "suggest", "implication", "讨论", "解释", "提示"),
    "limitation": ("limitation", "limited", "however", "future work", "caveat", "cannot", "does not", "not reported", "not clinical", "局限", "限制", "未来工作", "但", "无法", "不能", "未报告"),
    "conclusion": ("conclusion", "in summary", "overall", "demonstrate", "the results support", "we conclude", "结论", "总结", "总之"),
}
ROLE_TITLES = {
    "question": "Research question and objective", "background": "Background and evidence scope",
    "method": "Methods and study design", "result": "Results: source-reported findings",
    "discussion": "Interpretation within the reported evidence", "limitation": "Limitations and uncertainty",
    "conclusion": "Conclusion bounded by the source",
}


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _sentences(page_text: str) -> list[str]:
    lines = []
    for raw in page_text.splitlines():
        line = _norm(raw)
        if not line or line.startswith(("===", "#")) or len(line) < 25 or len(line) > 700:
            continue
        if re.match(r"^(references|acknowledg|appendix|参考文献|致谢)", line, re.IGNORECASE):
            continue
        pieces = re.split(r"(?<=[.!?。！？])\s+(?=[A-Z0-9(（\[一-龥])", line)
        for piece in pieces:
            clean = _norm(piece)
            if 25 <= len(clean) <= 420 and len(clean.split()) >= 4:
                lines.append(clean)
    return lines


def _evidence(source: dict[str, Any], page: int, quote: str) -> dict[str, Any]:
    item = {"source": source["path"], "page": page, "quote": quote}
    caption = next((value for value in source.get("captions", []) if value and value in quote), None)
    if caption:
        item["caption"] = caption
    return item


def _collect_candidates(source_index: dict[str, Any]) -> list[dict[str, Any]]:
    candidates = []
    for source in source_index.get("sources", []):
        if source.get("status") == "failed" or source.get("name") == "task.md":
            continue
        try:
            marked = Path(source["extracted_text"]).read_text(encoding="utf-8")
        except OSError:
            continue
        chunks = re.split(r"^=== PAGE (\d+) ===\s*$", marked, flags=re.MULTILINE)
        for index in range(1, len(chunks) - 1, 2):
            page_number = int(chunks[index])
            for sentence in _sentences(chunks[index + 1]):
                candidates.append({"source": source, "page": page_number, "quote": sentence})
    return candidates


def _pick(candidates: list[dict[str, Any]], role: str, used: set[str], count: int = 2) -> list[dict[str, Any]]:
    keywords = ROLE_KEYWORDS.get(role, ())
    scored = []
    for position, candidate in enumerate(candidates):
        quote = candidate["quote"]
        if quote in used:
            continue
        lowered = quote.casefold()
        score = 0
        for word in keywords:
            lowered_word = word.casefold()
            if re.fullmatch(r"[a-z]+", lowered_word):
                matched = re.search(r"\b" + re.escape(lowered_word) + r"s?\b", lowered) is not None
            else:
                matched = lowered_word in lowered
            if matched:
                score += 3
        if role == "result" and re.search(r"\d", quote) and score:
            score += 2
        if role == "limitation" and not score:
            continue
        if score and 45 <= len(quote) <= 280:
            score += 1
        scored.append((-score, position, candidate))
    scored.sort(key=lambda row: (row[0], row[1]))
    positive = [row for row in scored if row[0] < 0]
    pool = positive or scored
    selected = []
    for negative_score, _, candidate in pool:
        selected.append(candidate)
        used.add(candidate["quote"])
        if len(selected) >= count:
            break
    return selected


def infer_operations(task_text: str) -> list[dict[str, str]]:
    operations = []
    rules = [
        ("compress", r"compress|reduce|shorten|压缩|精简|压到|减少"),
        ("expand", r"expand|elaborate|add detail|扩写|扩展|增加细节"),
        ("retarget", r"audience|reviewer|panel|advisor|peer|听众|受众|评审|导师|同行"),
        ("translate", r"translate|in English|in Chinese| bilingual|翻译|英文|中文|双语"),
        ("reorder", r"reorder|move .*slide|page order|重排|调整.*顺序|移动.*页"),
        ("adapt_template", r"template|master|layout|模板|母版|版式"),
    ]
    for operation, pattern in rules:
        match = re.search(pattern, task_text, re.IGNORECASE)
        if match:
            operations.append({"op": operation, "instruction": match.group(0), "reason": "Explicit task language; Agent must implement it in pages.json before rendering"})
    return operations


def make_auto_pages(case_data: dict[str, Any], source_index: dict[str, Any]) -> dict[str, Any]:
    case = case_data["case"]
    count = case_data.get("requested_slide_count") or 8
    count = max(4, min(16, count))
    title = str(case.get("title") or case.get("paper_title") or case.get("topic") or "Source-grounded academic presentation")
    task_quote = next((_norm(line).lstrip("# ").strip() for line in case_data.get("task_text", "").splitlines() if _norm(line)), "Academic presentation")
    task_source = case_data.get("task_path") or "task.md"
    pages: list[dict[str, Any]] = [{
        "id": "p01", "role": "title", "title": title[:180], "subtitle": "Editable draft with page-level evidence",
        "body": [], "claim": title[:180], "notes": "State the presentation purpose and source scope. Replace generic draft language during Agent curation.",
        "evidence": [{"source": task_source, "page": 1, "quote": task_quote}],
    }]
    candidates = _collect_candidates(source_index)
    used: set[str] = set()
    slots = max(1, count - 2)
    if slots >= 4:
        roles = ["question", "method", "result"]
        fillers = ["background", "result", "discussion", "method", "result"]
        while len(roles) < slots - 1:
            roles.append(fillers[(len(roles) - 3) % len(fillers)])
        roles.append("limitation")
    elif slots == 3:
        roles = ["question", "method_result", "limitation"]
    elif slots == 2:
        roles = ["question_method", "result_limitation"]
    else:
        roles = ["question_method_result_limitation"]
    for index, role in enumerate(roles, 2):
        pick_role = next((part for part in role.split("_") if part in ROLE_KEYWORDS), "result")
        selected = _pick(candidates, pick_role, used, 1)
        if not selected:
            selected = _pick(candidates, "result", used, 1)
        evidence = [_evidence(item["source"], item["page"], item["quote"]) for item in selected]
        body = [item["quote"] for item in selected]
        pages.append({
            "id": "p%02d" % index, "role": role, "title": ROLE_TITLES.get(role, role.replace("_", " / ").title()),
            "body": body, "claim": ROLE_TITLES.get(role, role.replace("_", " / ").title()),
            "notes": "Explain how this page advances the argument; distinguish source statements from interpretation. This fallback retains source wording for verification.",
            "evidence": evidence,
        })
    conclusion_items = _pick(candidates, "conclusion", used, 1) or _pick(candidates, "result", used, 1)
    pages.append({
        "id": "p%02d" % len(pages + [1]), "role": "conclusion", "title": ROLE_TITLES["conclusion"],
        "body": [item["quote"] for item in conclusion_items], "claim": ROLE_TITLES["conclusion"],
        "notes": "Close with conclusions explicitly supported by the cited material; state unresolved uncertainty rather than extending the findings.",
        "evidence": [_evidence(item["source"], item["page"], item["quote"]) for item in conclusion_items],
    })
    pages = pages[:count]
    for index, page in enumerate(pages, 1):
        page["id"] = "p%02d" % index
    return {
        "case_id": case_data["case_id"], "slide_count": len(pages),
        "requested_slide_count": case_data.get("requested_slide_count"),
        "language": str(case.get("language") or case.get("output_language") or "source"),
        "audience": str(case.get("audience") or case.get("target_audience") or "as specified in task.md"),
        "edit_operations": infer_operations(case_data.get("task_text", "")),
        "curation": {"status": "fallback", "instruction": "Harness Agent should replace generic titles and source-dump bullets with concise, source-faithful claims before final rendering."},
        "pages": pages,
    }


def normalize_pages(document: dict[str, Any], case_data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(document, dict) or not isinstance(document.get("pages"), list):
        raise ValueError("pages.json must be an object containing a pages array")
    pages = document["pages"]
    if not 1 <= len(pages) <= 60:
        raise ValueError("pages array must contain 1–60 slides")
    for index, page in enumerate(pages, 1):
        if not isinstance(page, dict):
            raise ValueError("page %d is not an object" % index)
        page.setdefault("id", "p%02d" % index)
        page.setdefault("role", "content")
        page["title"] = str(page.get("title") or "").strip()
        if not page["title"]:
            raise ValueError("page %d has an empty title" % index)
        body = page.get("body", [])
        if isinstance(body, str):
            body = [body]
        if not isinstance(body, list):
            raise ValueError("page %d body must be an array" % index)
        page["body"] = [str(item).strip() for item in body if str(item).strip()]
        page["notes"] = str(page.get("notes") or "").strip()
        evidence = page.get("evidence", [])
        if isinstance(evidence, dict):
            evidence = [evidence]
        page["evidence"] = evidence if isinstance(evidence, list) else []
        page.setdefault("claim", page["title"])
    document["case_id"] = case_data["case_id"]
    document["slide_count"] = len(pages)
    document["requested_slide_count"] = case_data.get("requested_slide_count")
    document.setdefault("edit_operations", infer_operations(case_data.get("task_text", "")))
    return document


def outline_from_pages(document: dict[str, Any]) -> list[dict[str, Any]]:
    return [{
        "page": index, "id": page["id"], "role": page["role"], "claim": page.get("claim", page["title"]),
        "title": page["title"], "evidence": page.get("evidence", []), "notes": page.get("notes", ""),
    } for index, page in enumerate(document["pages"], 1)]
