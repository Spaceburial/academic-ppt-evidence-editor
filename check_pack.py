#!/usr/bin/env python3
"""Submission-tree mechanical preflight; optional zip uses explicit Unix modes."""
from __future__ import annotations

import argparse
import ast
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

ALLOWED = {".md", ".json", ".csv", ".txt", ".py", ".sh"}


def inspect(root: Path) -> dict:
    errors = []
    files = sorted(path for path in root.rglob("*") if (path.is_file() or path.is_symlink()) and ".git" not in path.relative_to(root).parts)
    if not (root / "SKILL.md").is_file():
        errors.append("missing root SKILL.md")
    if any(path.is_symlink() for path in files):
        errors.append("symlink present")
    if len(files) > 50:
        errors.append("more than 50 files")
    total = 0
    crlf = 0
    for path in files:
        if path.is_symlink():
            continue
        data = path.read_bytes()
        total += len(data)
        if len(data) > 500_000:
            errors.append("file exceeds 500KB: " + str(path))
        if path.suffix.lower() not in ALLOWED:
            errors.append("extension not allowed: " + str(path))
        if data.startswith(b"\xef\xbb\xbf"):
            errors.append("UTF-8 BOM: " + str(path))
        crlf += data.count(b"\r\n") + data.count(b"\r")
        try:
            text = data.decode("utf-8")
        except UnicodeDecodeError:
            errors.append("not UTF-8: " + str(path))
            continue
        if re.search(r"(?:asp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|sk-[A-Za-z0-9]{20,})", text):
            errors.append("credential-like content: " + str(path))
        if path.suffix == ".py":
            try:
                ast.parse(text, filename=str(path))
            except SyntaxError as exc:
                errors.append("Python syntax: %s: %s" % (path, exc))
    if total > 2_000_000:
        errors.append("total exceeds 2MB")
    skill = root / "SKILL.md"
    if skill.is_file():
        text = skill.read_text(encoding="utf-8")
        if len(text.splitlines()) > 60:
            errors.append("SKILL.md exceeds 60 lines")
        if not text.startswith("---\n") or "\n---\n" not in text[4:]:
            errors.append("invalid frontmatter delimiters")
        else:
            frontmatter = text.split("---", 2)[1]
            try:
                import yaml
                parsed = yaml.safe_load(frontmatter)
            except ImportError:
                parsed = {line.split(":", 1)[0].strip(): line.split(":", 1)[1].strip() for line in frontmatter.splitlines() if ":" in line and not line.startswith((" ", "\t"))}
            if not isinstance(parsed, dict) or not parsed.get("name") or not parsed.get("description"):
                errors.append("frontmatter needs name and description")
    for required in ("SUBMISSION.md", "GITHUB_URL.txt", "run.py"):
        if not (root / required).is_file():
            errors.append("missing " + required)
    return {"root": str(root), "files": len(files), "bytes": total, "crlf": crlf, "errors": errors, "ok": not errors and crlf == 0}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("root", type=Path)
    parser.add_argument("--zip", type=Path, dest="zip_path")
    args = parser.parse_args()
    root = args.root.resolve()
    report = inspect(root)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not report["ok"]:
        return 1
    if args.zip_path:
        target = args.zip_path.resolve()
        if target.suffix != ".zip":
            raise SystemExit("--zip target must end in .zip")
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for path in sorted(root.rglob("*")):
                if path.is_file() and ".git" not in path.relative_to(root).parts:
                    relative = path.relative_to(root).as_posix()
                    info = zipfile.ZipInfo(relative, date_time=(2000, 1, 1, 0, 0, 0))
                    info.create_system = 3
                    info.external_attr = ((0o755 if path.suffix in (".py", ".sh") else 0o644) << 16)
                    info.compress_type = zipfile.ZIP_DEFLATED
                    archive.writestr(info, path.read_bytes())
        print("zip_sha256", hashlib.sha256(target.read_bytes()).hexdigest())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
