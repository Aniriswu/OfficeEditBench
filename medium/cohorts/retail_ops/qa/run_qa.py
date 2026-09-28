#!/usr/bin/env python3
"""Reference, untouched-input baseline and adversarial verifier QA."""

import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, evaluate  # noqa: E402


def main():
    report = []
    baseline_root = ROOT / "qa" / "baseline"
    baseline_root.mkdir(parents=True, exist_ok=True)
    ids = sorted(path.stem for path in (ROOT / "private/gold").glob("OBM-0*.json") if 11 <= int(path.stem[-3:]) <= 30)
    for id in ids:
        gold = json.loads((ROOT / "private/gold" / f"{id}.json").read_text())
        target = baseline_root / id
        target.mkdir(parents=True, exist_ok=True)
        for source in (ROOT / "tasks" / id / "input").iterdir():
            if source.is_file():
                shutil.copy2(source, target / source.name)
        for name, directory in (
            ("reference", ROOT / "private/reference" / id),
            ("baseline", target),
            ("adversarial", ROOT / "qa/adversarial" / id),
        ):
            result = evaluate(id, directory)
            report.append({"case": name, **result})
            print(f"{id} {name}: {'PASS' if result['passed'] else 'FAIL'} {result['score']:.1f}/100", flush=True)
    destination = ROOT / "qa" / "qa_results.json"
    destination.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
    assert all(row["passed"] == (row["case"] == "reference") for row in report)
    print(f"Saved {destination}")


if __name__ == "__main__":
    main()
