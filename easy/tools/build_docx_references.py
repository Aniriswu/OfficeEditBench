"""Build private DOCX reference answers with bundled python-docx."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document


PACK = Path(__file__).resolve().parents[1]
INDEX = json.loads((PACK / "tasks/index.json").read_text(encoding="utf-8"))


def replace_in_runs(paragraph, old: str, new: str):
    matches = [run for run in paragraph.runs if old in run.text]
    if len(matches) != 1:
        raise ValueError(f"expected one run with {old!r}, got {len(matches)}")
    matches[0].text = matches[0].text.replace(old, new, 1)


for item in INDEX:
    if item["category"] != "docx":
        continue
    task_dir = PACK / "tasks" / item["id"]
    task = json.loads((task_dir / "task.json").read_text(encoding="utf-8"))
    doc = Document(task_dir / "input" / task["input_file"])
    for edit in task["edits"]:
        if edit["kind"] == "paragraph":
            replace_in_runs(doc.paragraphs[edit["index"]], edit["old"], edit["new"])
        else:
            replace_in_runs(doc.tables[edit["table"]].cell(edit["row"], edit["col"]).paragraphs[0], edit["old"], edit["new"])
    out_dir = PACK / "qa" / "reference" / item["id"]
    out_dir.mkdir(parents=True, exist_ok=True)
    answer = out_dir / task["output_file"]
    doc.save(answer)
    print(item["id"], answer)
