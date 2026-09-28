#!/usr/bin/env python3
"""Run the verifier against author reference or untouched-input baselines."""
from __future__ import annotations
import argparse
import json
from pathlib import Path
from verify_task import ROOT,verify

def main():
    p=argparse.ArgumentParser();p.add_argument('kind',choices=['reference','baseline']);p.add_argument('--output',type=Path);a=p.parse_args()
    rows=[]
    for n in range(31,51):
        task=f'OBM-{n:03d}'
        folder=ROOT/'private'/'reference'/task if a.kind=='reference' else ROOT/'tasks'/task/'input'
        row=verify(task,folder);rows.append(row)
        print(f"{task}: {'PASS' if row['passed'] else 'FAIL'} score={row['score']:.2f}",flush=True)
    payload={'kind':a.kind,'tasks':rows,'passed':sum(x['passed'] for x in rows),'total':len(rows)}
    if a.output:
        a.output.parent.mkdir(parents=True,exist_ok=True)
        a.output.write_text(json.dumps(payload,ensure_ascii=False,indent=2)+'\n')
    print(f"{a.kind}: {payload['passed']}/{payload['total']}")

if __name__=='__main__':main()
