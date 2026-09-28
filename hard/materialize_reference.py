#!/usr/bin/env python3
from __future__ import annotations
import argparse, json, shutil
from pathlib import Path
from patch_office import patch_files
from seed_input import seed_input_files
from verifier_core import load_task

def main():
    ap=argparse.ArgumentParser(description="Materialize the private/reference answer for one task")
    ap.add_argument("task_id"); ap.add_argument("destination",type=Path); ap.add_argument("--overwrite",action="store_true"); args=ap.parse_args()
    root=Path(__file__).resolve().parent
    task=load_task(root,args.task_id)
    if args.destination.exists() and any(args.destination.iterdir()) and not args.overwrite:
        raise SystemExit("destination is not empty; pass --overwrite")
    args.destination.mkdir(parents=True,exist_ok=True)
    for name in task.get("deliverables",task["input_files"]): shutil.copy2(root/"fixtures"/task["scenario"]/name,args.destination/name)
    seed_input_files(args.destination,task)
    patch_files(args.destination,task)
    print(json.dumps({"task_id":args.task_id,"reference":str(args.destination)},ensure_ascii=False))

if __name__=="__main__": main()
