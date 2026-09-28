#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import shutil
import tempfile
from pathlib import Path

from verifier_core import load_task, validate
from seed_input import seed_input_files


def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--output",type=Path)
    args=ap.parse_args()
    root=Path(__file__).resolve().parent
    catalog=json.loads((root/"catalog.json").read_text(encoding="utf-8"))
    rows=[]
    with tempfile.TemporaryDirectory(prefix="officeeditbench-baseline-") as tmp:
        destination=Path(tmp)
        for item in catalog["tasks"]:
            task=load_task(root,item["id"])
            for name in task["deliverables"]:
                shutil.copy2(root/"fixtures"/task["scenario"]/name,destination/name)
            seed_input_files(destination,task)
            result=validate(task,destination,root,
                            baseline_paths={name:destination/name for name in task["deliverables"]})
            rows.append({
                "task_id":task["id"],
                "score":result["score"],
                "semantic_score":result["semantic_score"],
                "preservation_score":result["preservation_score"],
                "file_passed":result["file_passed"],
            })
            for name in task["deliverables"]:
                (destination/name).unlink()
    passed=all(r["semantic_score"]==0 and r["preservation_score"]==100 and r["score"]==20 and not r["file_passed"] for r in rows)
    report={"passed":passed,"expected":"every unmodified task has semantic 0, preservation 100, score 20, strict fail","tasks":rows}
    text=json.dumps(report,ensure_ascii=False,indent=2)
    print(text)
    if args.output:
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(text,encoding="utf-8")
    raise SystemExit(0 if passed else 1)


if __name__=="__main__":
    main()
