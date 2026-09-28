#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from pathlib import Path

from verifier_core import verify_task


ROOT = Path(__file__).resolve().parent
parser = argparse.ArgumentParser(description="Verify one OfficeEditBench easy task")
parser.add_argument("task_id")
parser.add_argument("submission", type=Path)
args = parser.parse_args()
task_dir = ROOT / "tasks" / args.task_id
if not task_dir.is_dir():
    raise SystemExit(f"unknown task: {args.task_id}")
report = verify_task(task_dir, args.submission)
print(json.dumps(report, ensure_ascii=False, indent=2))
raise SystemExit(0 if report["passed"] else 1)
