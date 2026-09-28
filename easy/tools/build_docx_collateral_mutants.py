"""Build DOCX answers with one unrelated title/body change for QA."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document


PACK = Path(__file__).resolve().parents[1]
INDEX = json.loads((PACK / "tasks/index.json").read_text(encoding="utf-8"))
for item in INDEX:
    if item["category"] != "docx":
        continue
    task = json.loads((PACK / "tasks" / item["id"] / "task.json").read_text(encoding="utf-8"))
    source = PACK / "qa/reference" / item["id"] / task["output_file"]
    doc = Document(source)
    other_para = 1 if task["edits"][0]["kind"] == "paragraph" else 0
    para = doc.paragraphs[other_para]
    if not para.runs:
        raise ValueError(item["id"])
    para.runs[0].text += " QA"
    out_dir = PACK / "qa/collateral_mutant" / item["id"]
    out_dir.mkdir(parents=True, exist_ok=True)
    doc.save(out_dir / task["output_file"])
    print(item["id"])
