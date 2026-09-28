#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from pathlib import Path

from verify_task import ROOT, verify


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('--output',type=Path)
    args=parser.parse_args()
    rows=[]
    for number in range(1,11):
        task_id=f'OBM-{number:03d}'
        reference=verify(task_id,ROOT/'private'/'reference'/task_id)
        baseline=verify(task_id,ROOT/'tasks'/task_id/'input')
        rows.append({'task_id':task_id,
                     'reference_passed':reference['passed'],
                     'baseline_failed':not baseline['passed'],
                     'reference':reference,
                     'baseline':baseline})
    report={'task_count':len(rows),
            'reference_passed':sum(row['reference_passed'] for row in rows),
            'baseline_failed':sum(row['baseline_failed'] for row in rows),
            'tasks':rows}
    if args.output:
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps({'task_count':report['task_count'],
                      'reference_passed':report['reference_passed'],
                      'baseline_failed':report['baseline_failed'],
                      'failures':[row['task_id'] for row in rows if not(row['reference_passed'] and row['baseline_failed'])]},ensure_ascii=False))
    raise SystemExit(0 if report['reference_passed']==10 and report['baseline_failed']==10 else 1)


if __name__=='__main__':
    main()
