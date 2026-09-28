#!/usr/bin/env python3
"""Reference, untouched-input, and unrelated-edit controls for document tasks."""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

from docx import Document
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, evaluate  # noqa: E402


def main():
    reports = []
    for number in range(51, 71):
        task_id = f"OBM-{number:03d}"
        gold = json.loads((ROOT / "private/gold" / f"{task_id}.json").read_text())
        source = ROOT / "tasks" / task_id / "input" / gold["file"]
        reference = ROOT / "private/reference" / task_id
        baseline = ROOT / "qa/baseline" / task_id
        adversarial = ROOT / "qa/adversarial" / task_id
        wrong_target = ROOT / "qa/wrong_target" / task_id
        baseline.mkdir(parents=True, exist_ok=True)
        adversarial.mkdir(parents=True, exist_ok=True)
        wrong_target.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, baseline / gold["file"])
        if gold["type"] == "pptx":
            edited = Presentation(reference / gold["file"])
            edited.slides[0].shapes[3].text += " QA unrelated change"
            edited.save(adversarial / gold["file"])
            wrong = Presentation(reference / gold["file"])
            first = gold["targets"][0]
            assert first["kind"] == "text"
            wrong.slides[first["slide"] - 1].shapes[first["shape"]].text = first["old"]
            wrong.save(wrong_target / gold["file"])
        else:
            edited = Document(reference / gold["file"])
            edited.paragraphs[1].text += " QA deliberately changed unrelated metadata."
            edited.save(adversarial / gold["file"])
            wrong = Document(reference / gold["file"])
            first = gold["targets"][0]
            if "index" in first:
                if first.get("style_expected"):
                    wrong.paragraphs[first["index"]].style = first["style_old"]
                else:
                    wrong.paragraphs[first["index"]].text = first["old"]
            else:
                wrong.tables[first["table"]].cell(first["row"], first["col"]).text = first["old"]
            wrong.save(wrong_target / gold["file"])
        if gold.get("interaction"):
            shutil.copy2(reference / "first_turn.txt", adversarial / "first_turn.txt")
            shutil.copy2(reference / "first_turn.txt", wrong_target / "first_turn.txt")
        for kind, directory in (("reference", reference), ("baseline", baseline), ("adversarial", adversarial)):
            result = evaluate(task_id, directory)
            reports.append({"case": kind, **result})
            print(task_id, kind, "PASS" if result["passed"] else "FAIL", result["score"], flush=True)
        result = evaluate(task_id, wrong_target)
        reports.append({"case": "wrong_target", **result})
        print(task_id, "wrong_target", "PASS" if result["passed"] else "FAIL", result["score"], flush=True)
        assert not result["passed"] and result["preservation_score"] == 100 and result["semantic_score"] < 100
    destination = ROOT / "qa/qa_results.json"
    destination.write_text(json.dumps(reports, ensure_ascii=False, indent=2) + "\n")
    assert all(result["passed"] == (result["case"] == "reference") for result in reports)
    print("All 20 reference/baseline/adversarial/wrong-target controls distinguished.")


if __name__ == "__main__":
    main()
