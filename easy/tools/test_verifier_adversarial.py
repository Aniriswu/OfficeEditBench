"""Probe two common XLSX false-positive risks with near-miss answers."""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl


PACK = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PACK))
from verifier_core import verify_task  # noqa: E402


def probe(task_id: str, mutate):
    answer = PACK / "qa/reference" / task_id / "edited.xlsx"
    output_dir = PACK / "qa/adversarial" / task_id
    output_dir.mkdir(parents=True, exist_ok=True)
    output = output_dir / "edited.xlsx"
    book = openpyxl.load_workbook(answer)
    mutate(book)
    book.save(output)
    book.close()
    report = verify_task(PACK / "tasks" / task_id, output_dir)
    assert not report["passed"], report
    assert any(c["name"] == "目标修改正确且类型适当" and not c["passed"] for c in report["checks"]), report
    return {"task_id": task_id, "passed": report["passed"], "score": report["score"], "checks": report["checks"]}


def fake_date(book):
    cell = book["Data"]["B2"]
    cell.value = "2025-01-03"
    cell.number_format = "yyyy-mm-dd"


def hardcoded_formula(book):
    sheet = book["Data"]
    sheet["G4"] = sheet["E4"].value * sheet["F4"].value


results = [
    probe("E2-001_order_date", fake_date),
    probe("E2-002_missing_revenue", hardcoded_formula),
]
(PACK / "qa/adversarial_report.json").write_text(json.dumps(results, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(json.dumps([{"task_id": item["task_id"], "score": item["score"]} for item in results], ensure_ascii=False))
