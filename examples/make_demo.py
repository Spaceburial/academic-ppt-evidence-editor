#!/usr/bin/env python3
"""Create and run a synthetic example entirely outside the Skill package."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from lib.ooxml import minimal_base


def main() -> None:
    destination = Path(tempfile.mkdtemp(prefix="academic-ppt-example-"))
    shutil.copyfile(Path(__file__).with_name("example_source.md"), destination / "example_source.md")
    minimal_base(destination / "template.pptx")
    case = json.loads(Path(__file__).with_name("fake_case.json").read_text(encoding="utf-8"))
    (destination / "case.json").write_text(json.dumps(case, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (destination / "task.md").write_text("# EXAMPLE task\n\nCreate exactly 8 slides for example reviewers in English. Preserve every synthetic number and include methods, results, limitations and conclusion.\n", encoding="utf-8")
    output = destination / "output"
    completed = subprocess.run([sys.executable, str(ROOT / "run.py"), "--case", str(destination / "case.json"), "--out", str(output), "--work", str(destination / "work")], check=False)
    print("Synthetic example directory:", destination)
    print("Runner exit code:", completed.returncode)
    print("Read", output / "result.json")


if __name__ == "__main__":
    main()
