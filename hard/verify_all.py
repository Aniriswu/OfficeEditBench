#!/usr/bin/env python3
from __future__ import annotations
import argparse,json
from pathlib import Path
from verifier_core import load_task,safe_validate

def main():
    ap=argparse.ArgumentParser(description="Verify submissions laid out as SUBMISSIONS/OBW4-001, ...")
    ap.add_argument("submissions",type=Path)
    ap.add_argument("--transcripts",type=Path,help="Optional folder containing <task-id>.json or .txt")
    ap.add_argument("--pilot10",action="store_true",help="Score only OBW4-001 through OBW4-010")
    ap.add_argument("--ids",help="Comma-separated task ids, for example OBW4-011,OBW4-012")
    ap.add_argument("--output",type=Path)
    args=ap.parse_args()
    root=Path(__file__).resolve().parent
    catalog=json.loads((root/"catalog.json").read_text(encoding="utf-8"))
    selected=set(catalog.get("pilot10",[])) if args.pilot10 else None
    if args.ids:
        selected={task_id.strip() for task_id in args.ids.split(",") if task_id.strip()}
    results=[]
    for item in catalog["tasks"]:
        tid=item["id"]
        if selected is not None and tid not in selected:
            continue
        folder=args.submissions/tid
        if not folder.exists():results.append({"task_id":tid,"passed":False,"score":0,"error":"submission folder missing"})
        else:
            transcript=None
            if args.transcripts:
                candidate=next((p for p in [args.transcripts/f"{tid}.json",args.transcripts/f"{tid}.txt"] if p.exists()),None)
                if candidate:transcript=candidate.read_text(encoding="utf-8")
            results.append(safe_validate(load_task(root,tid),folder,root,transcript=transcript,enforce_interaction=True))
    summary={"tasks":len(results),"passed":sum(r.get("passed",False) for r in results),"mean_score":round(sum(r.get("score",0) for r in results)/len(results),2),"protocol_unverified":[r["task_id"] for r in results if r.get("valid_run") is False],"results":results}
    text=json.dumps(summary,ensure_ascii=False,indent=2); print(text)
    if args.output:
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(text,encoding="utf-8")

if __name__=="__main__":main()
