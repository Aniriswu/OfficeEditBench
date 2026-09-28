#!/usr/bin/env python3
from __future__ import annotations
import argparse, json, shutil
from pathlib import Path
from seed_input import seed_input_files

def main():
    ap=argparse.ArgumentParser(description="Materialize one task from shared fixtures")
    ap.add_argument("task_id"); ap.add_argument("destination",type=Path); ap.add_argument("--overwrite",action="store_true"); args=ap.parse_args()
    root=Path(__file__).resolve().parent
    task=json.loads((root/"tasks"/args.task_id/"task.json").read_text(encoding="utf-8"))
    if args.destination.exists() and any(args.destination.iterdir()) and not args.overwrite:
        raise SystemExit("destination is not empty; pass --overwrite to replace same-named files")
    input_dir=args.destination/"input"; output_dir=args.destination/"output"; input_dir.mkdir(parents=True,exist_ok=True); output_dir.mkdir(parents=True,exist_ok=True)
    for name in task["input_files"]:
        src=root/"fixtures"/task["scenario"]/name
        shutil.copy2(src,input_dir/name)
    seed_input_files(input_dir,task)
    shutil.copy2(root/"tasks"/args.task_id/"instruction.md",args.destination/"instruction.md")
    shutil.copy2(root/"tasks"/args.task_id/"task.json",args.destination/"task.json")
    card=root/"private"/"operator_cards"/f"{args.task_id}.md"
    result={"task_id":args.task_id,"input":str(input_dir),"submit_to":str(output_dir),"evaluation_protocol":task.get("evaluation_protocol","deterministic")}
    if card.exists():result["operator_card_do_not_upload"]=str(card)
    print(json.dumps(result,ensure_ascii=False))

if __name__=="__main__": main()
