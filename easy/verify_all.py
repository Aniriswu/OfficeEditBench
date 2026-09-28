#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from pathlib import Path

from verifier_core import verify_task


ROOT = Path(__file__).resolve().parent
parser = argparse.ArgumentParser(description="Verify a directory of easy submissions")
parser.add_argument("submissions", type=Path)
parser.add_argument("--output", type=Path)
args = parser.parse_args()
index = json.loads((ROOT / "tasks" / "index.json").read_text(encoding="utf-8"))
reports = [verify_task(ROOT / "tasks" / item["id"], args.submissions / item["id"]) for item in index]
summary = {"task_count": len(reports), "passed": sum(r["passed"] for r in reports), "average_score": round(sum(r["score"] for r in reports) / len(reports), 2), "reports": reports}
body = json.dumps(summary, ensure_ascii=False, indent=2)
if args.output:
    args.output.write_text(body + "\n", encoding="utf-8")
else:
    print(body)
raise SystemExit(0 if summary["passed"] == summary["task_count"] else 1)
