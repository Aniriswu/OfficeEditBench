"""Run positive, unchanged-input, and collateral-edit verifier probes."""

from __future__ import annotations

import json
import sys
from pathlib import Path


PACK = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PACK))
from verifier_core import verify_task  # noqa: E402


index = json.loads((PACK / "tasks/index.json").read_text(encoding="utf-8"))
probes = {name: [] for name in ("positive", "baseline", "collateral_mutant")}
for item in index:
    task_dir = PACK / "tasks" / item["id"]
    task = json.loads((task_dir / "task.json").read_text(encoding="utf-8"))
    probes["positive"].append(verify_task(task_dir, PACK / "qa/reference" / item["id"]))
    probes["baseline"].append(verify_task(task_dir, task_dir / "input" / task["input_file"]))
    probes["collateral_mutant"].append(verify_task(task_dir, PACK / "qa/collateral_mutant" / item["id"]))

summary = {}
for name, reports in probes.items():
    expected_pass = name == "positive"
    wrong = []
    for report in reports:
        if report["passed"] != expected_pass:
            wrong.append(report["task_id"])
        if name == "collateral_mutant" and not any(c["name"].startswith("非目标") and not c["passed"] for c in report["checks"]):
            wrong.append(report["task_id"] + " (collateral not detected)")
    summary[name] = {"count": len(reports), "passed": sum(x["passed"] for x in reports), "average_score": round(sum(x["score"] for x in reports) / len(reports), 2), "unexpected": wrong}
    (PACK / "qa" / f"{name}_report.json").write_text(json.dumps(reports, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

(PACK / "qa/summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(json.dumps(summary, ensure_ascii=False, indent=2))
raise SystemExit(0 if all(not item["unexpected"] for item in summary.values()) else 1)
