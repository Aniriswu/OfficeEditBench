#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import shutil
import tempfile
from pathlib import Path

from patch_office import patch_files
from seed_input import seed_input_files
from verifier_core import load_task, validate


def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--references",action="store_true",help="materialize and verify all private reference outputs")
    ap.add_argument("--output",type=Path)
    args=ap.parse_args()
    root=Path(__file__).resolve().parent
    catalog=json.loads((root/"catalog.json").read_text(encoding="utf-8"))
    ids=[x["id"] for x in catalog["tasks"]]
    errors=[]
    if len(ids)!=50 or len(set(ids))!=50:
        errors.append("catalog must contain 50 unique tasks")
    expected={f"OBW4-{n:03d}" for n in range(1,51)}
    if set(ids)!=expected:
        errors.append("task ids must be OBW4-001 through OBW4-050")
    for tid in ids:
        task=load_task(root,tid)
        if len(task["checks"])<14:
            errors.append(f"{tid}: fewer than 14 verifier checks")
        semantic_count=sum(op["type"] not in {"xlsx_preserve_cell","ppt_preserve_shape_text","ppt_preserve_all_slide_titles","ppt_preserve_non_target_native_data","docx_preserve_text"} for op in task["checks"])
        if task.get("difficulty",{}).get("semantic_checks")!=semantic_count:
            errors.append(f"{tid}: semantic_checks metadata differs from gold")
        if len(task.get("source_files",[]))<2:
            errors.append(f"{tid}: fewer than two source attachments")
        if len(task.get("deliverables",[]))!=3:
            errors.append(f"{tid}: expected three Office deliverables")
        for name in task["input_files"]:
            if not (root/"fixtures"/task["scenario"]/name).exists():
                errors.append(f"{tid}: missing fixture {name}")
        if task.get("difficulty",{}).get("clarification_required") and not task.get("private_interaction"):
            errors.append(f"{tid}: interactive task lacks private interaction spec")
    report={"static":{"passed":not errors,"errors":list(errors),"tasks":len(ids)},"references":[]}
    if args.references and not errors:
        temp=Path(tempfile.mkdtemp(prefix="officeeditbench-v04-reference-"))
        try:
            for tid in ids:
                task=load_task(root,tid)
                dest=temp/tid
                dest.mkdir()
                for name in task.get("deliverables",task["input_files"]):
                    shutil.copy2(root/"fixtures"/task["scenario"]/name,dest/name)
                seed_input_files(dest,task)
                baseline_dir=temp/(tid+"-input")
                baseline_dir.mkdir()
                for name in task["deliverables"]:
                    shutil.copy2(dest/name,baseline_dir/name)
                patch_files(dest,task)
                transcript=None
                if task.get("private_interaction"):
                    transcript=json.dumps({"turns":[
                        {"role":"assistant","content":task["private_interaction"]["reference_first_assistant"]},
                        {"role":"user","content":task["private_interaction"]["operator_reply"]},
                    ]},ensure_ascii=False)
                result=validate(task,dest,root,transcript=transcript,enforce_interaction=True,
                                baseline_paths={name:baseline_dir/name for name in task["deliverables"]})
                report["references"].append({
                    "task_id":tid,
                    "passed":result["passed"],
                    "score":result["score"],
                    "semantic_score":result["semantic_score"],
                    "preservation_score":result["preservation_score"],
                })
                if not result["passed"]:
                    failures=[r["id"] for r in result["results"] if not r["passed"]]
                    errors.append(f"{tid}: reference failed {failures}")
        finally:
            shutil.rmtree(temp)
    report["passed"]=not errors
    report["errors"]=errors
    text=json.dumps(report,ensure_ascii=False,indent=2)
    print(text)
    if args.output:
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(text,encoding="utf-8")
    raise SystemExit(0 if report["passed"] else 1)


if __name__=="__main__":
    main()
