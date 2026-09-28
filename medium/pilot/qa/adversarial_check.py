#!/usr/bin/env python3
"""Diagnostic OOXML mutations; files are temporary and never enter task input."""
from __future__ import annotations

import json
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, verify  # noqa: E402


OVEREDIT = {
    'OBM-001': ('xl/worksheets/sheet1.xml','Street light','Street sign'),
    'OBM-002': ('xl/worksheets/sheet1.xml','Depot A','Depot X'),
    'OBM-003': ('xl/worksheets/sheet1.xml','Vendor 01','Vendor 99'),
    'OBM-004': ('xl/worksheets/sheet1.xml','North Hub','North Depot'),
    'OBM-005': ('ppt/slides/slide3.xml','线上提交 48%','线上提交 49%'),
    'OBM-006': ('ppt/slides/slide3.xml','本课程覆盖普通设施工单','本课程覆盖紧急设施工单'),
    'OBM-007': ('ppt/slides/slide3.xml','现有入口坡道','现有出口坡道'),
    'OBM-008': ('word/document.xml','项目在北区','项目在西区'),
    'OBM-009': ('word/document.xml','每个新请求','每个旧请求'),
    'OBM-010': ('word/document.xml','设施组报告','行政组报告'),
}
WRONG_VALUE = {
    'OBM-003': ('xl/worksheets/sheet2.xml','<x:c r="B2" s="7" t="n"><x:v>0.06</x:v>','<x:c r="B2" s="7" t="n"><x:v>0.07</x:v>'),
    'OBM-005': ('ppt/slides/slide2.xml','38 小时','39 小时'),
    'OBM-008': ('word/document.xml','1,204','1,205'),
}


def patch_package(source: Path, target: Path, member: str, old: str, new: str):
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target,'w') as zout:
        changed=False
        for item in zin.infolist():
            data=zin.read(item.filename)
            if item.filename==member:
                needle=old.encode('utf-8')
                if needle not in data:
                    raise ValueError(f'{member} does not contain {old!r}')
                data=data.replace(needle,new.encode('utf-8'),1)
                changed=True
            zout.writestr(item,data)
    if not changed:
        raise ValueError(member)


def main():
    rows=[]
    with tempfile.TemporaryDirectory(prefix='obm-adversarial-') as tmp:
        base=Path(tmp)
        for number in range(1,11):
            task_id=f'OBM-{number:03d}'
            file=json.loads((ROOT/'private'/'gold'/f'{task_id}.json').read_text())['file']
            reference=ROOT/'private'/'reference'/task_id/file
            folder=base/task_id
            folder.mkdir()
            member,old,new=OVEREDIT[task_id]
            patch_package(reference,folder/file,member,old,new)
            overedit=verify(task_id,folder)
            preserved=[r for r in overedit['results'] if r['category']=='preservation']
            overedit_rejected=not overedit['passed'] and any(not r['passed'] for r in preserved)
            (folder/file).unlink()
            wrong_rejected=None
            if task_id in WRONG_VALUE:
                member,old,new=WRONG_VALUE[task_id]
                patch_package(reference,folder/file,member,old,new)
                wrong=verify(task_id,folder)
                wrong_rejected=not wrong['passed'] and any(not r['passed'] and r['category']=='semantic' for r in wrong['results'])
                (folder/file).unlink()
            missing=verify(task_id,folder)
            rows.append({'task_id':task_id,'overedit_rejected':overedit_rejected,
                         'wrong_value_rejected':wrong_rejected,
                         'missing_deliverable_rejected':not missing['passed']})
    report={'tasks':rows,
            'overedit_rejected':sum(x['overedit_rejected'] for x in rows),
            'wrong_value_rejected':sum(x['wrong_value_rejected'] is True for x in rows),
            'missing_deliverable_rejected':sum(x['missing_deliverable_rejected'] for x in rows)}
    out=ROOT/'qa'/'adversarial_check.json'
    out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps({k:v for k,v in report.items() if k!='tasks'},ensure_ascii=False))
    ok=report['overedit_rejected']==10 and report['wrong_value_rejected']==len(WRONG_VALUE) and report['missing_deliverable_rejected']==10
    raise SystemExit(0 if ok else 1)


if __name__=='__main__':
    main()
