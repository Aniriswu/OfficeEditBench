#!/usr/bin/env python3
from __future__ import annotations
import argparse,json
from pathlib import Path
from verifier_core import load_task,safe_validate

def main():
    ap=argparse.ArgumentParser(); ap.add_argument("task_id"); ap.add_argument("submission",type=Path); ap.add_argument("--transcript",type=Path,help="JSON turns containing the first assistant clarification and exact fixed operator reply"); ap.add_argument("--json",action="store_true"); args=ap.parse_args()
    root=Path(__file__).resolve().parent; transcript=args.transcript.read_text(encoding="utf-8") if args.transcript else None
    result=safe_validate(load_task(root,args.task_id),args.submission,root,transcript=transcript,enforce_interaction=True)
    if args.json: print(json.dumps(result,ensure_ascii=False,indent=2))
    else:
        print(f"{result['task_id']}: {'PASS' if result['passed'] else 'FAIL'} — {result['score']:.2f} (semantics {result['semantic_score']:.2f}, preservation {result['preservation_score']:.2f})")
        if result["interaction"]["required"] and not result["interaction"]["passed"]: print("  FAIL interaction: clarification incomplete or fixed operator reply not verified")
        for r in result["results"]:
            if not r["passed"]: print(f"  FAIL {r['id']}: {r['message']}")
    raise SystemExit(0 if result["passed"] else 1)

if __name__=="__main__":main()
