"""Adversarial probes for pilot dynamic formulas and non-target formats."""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from verify_task import Score, recalc, verify  # noqa: E402


def main():
    cases = [("OBM-001", "unrelated_format"), ("OBM-002", "constant_status"),
             ("OBM-004", "constant_summary")]
    rows = []
    with tempfile.TemporaryDirectory(prefix="obm_pilot_second_") as tmp:
        for task_id, label in cases:
            out = Path(tmp) / task_id
            out.mkdir()
            source = ROOT / "private" / "reference" / task_id
            office = next(path for path in source.iterdir() if path.suffix == ".xlsx")
            target = out / office.name
            shutil.copy2(office, target)
            book = load_workbook(target)
            if label == "unrelated_format":
                book["Requests"]["C2"].number_format = "0.00%"
            elif label == "constant_status":
                value = recalc(target, Score(task_id))["Inspections"]["G3"].value
                book["Inspections"]["G3"] = f'=\"{value}\"'
            else:
                value = recalc(target, Score(task_id))["MonthlySummary"]["C3"].value
                book["MonthlySummary"]["C3"] = f"={value}"
            book.save(target)
            report = verify(task_id, out)
            rows.append({"id": task_id, "case": label, "passed": report["passed"],
                         "failed_checks": [item["id"] for item in report["results"] if not item["passed"]]})
    print(json.dumps(rows, ensure_ascii=False, indent=2))
    assert all(not row["passed"] for row in rows)


if __name__ == "__main__":
    main()
