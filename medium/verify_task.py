#!/usr/bin/env python3
"""Unified entry point for the 70-task medium tier."""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parent
COHORTS = (
    (1, 10, "pilot", ROOT / "pilot"),
    (11, 30, "retail_ops", ROOT / "cohorts" / "retail_ops"),
    (31, 50, "cross_media", ROOT / "cohorts" / "cross_media"),
    (51, 70, "sector_reports", ROOT / "cohorts" / "sector_reports"),
)


def verify(task_id: str, submission: Path) -> dict:
    match = re.fullmatch(r"OBM-(\d{3})", task_id)
    if match is None:
        raise ValueError(f"Invalid medium task ID: {task_id}")
    number = int(match.group(1))
    cohort = next(((name, path) for low, high, name, path in COHORTS if low <= number <= high), None)
    if cohort is None:
        raise ValueError(f"Unknown medium task ID: {task_id}")
    cohort_name, cohort_dir = cohort
    entry = cohort_dir / "verify_task.py"
    if not entry.is_file() or not (cohort_dir / "tasks" / task_id).is_dir():
        raise ValueError(f"Task {task_id} is not installed in {cohort_name}")

    process = subprocess.run(
        [sys.executable, str(entry), task_id, str(submission.resolve()), "--json"],
        cwd=cohort_dir,
        capture_output=True,
        text=True,
        check=False,
    )
    try:
        report = json.loads(process.stdout)
    except json.JSONDecodeError as exc:
        raise RuntimeError(
            f"{cohort_name} verifier returned invalid JSON (exit {process.returncode}): "
            f"{process.stderr.strip() or process.stdout[-500:]}"
        ) from exc
    if report.get("task_id") != task_id or not isinstance(report.get("passed"), bool):
        raise RuntimeError(f"Malformed {cohort_name} verifier result for {task_id}")
    if cohort_name == "pilot":
        for key in ("score", "semantic_score", "preservation_score"):
            if key in report:
                report[key] = round(float(report[key]) * 100, 2)
    report["tier"] = "medium"
    report["cohort"] = cohort_name
    if process.returncode not in (0, 1):
        raise RuntimeError(
            f"{cohort_name} verifier failed with exit {process.returncode}: {process.stderr.strip()}"
        )
    return report


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("task_id", help="OBM-001 through OBM-070")
    parser.add_argument("submission_dir", type=Path)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    try:
        result = verify(args.task_id, args.submission_dir)
    except (ValueError, RuntimeError) as exc:
        parser.error(str(exc))
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        verdict = "PASS" if result["passed"] else "FAIL"
        print(f"{args.task_id}: {verdict} ({result['score']:.2f}/100)")
    raise SystemExit(0 if result["passed"] else 1)


if __name__ == "__main__":
    main()
