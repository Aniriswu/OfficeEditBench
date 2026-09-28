#!/usr/bin/env python3
"""Blind derivation from public input/instruction; deliberately never reads gold JSON."""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
SOFFICE = os.environ.get('OFFICEEDITBENCH_SOFFICE') or shutil.which('soffice') or shutil.which('libreoffice')


def paths(number: int, name: str):
    task = f'OBM-{number:03d}'
    instruction = (ROOT/'tasks'/task/'instruction.md').read_text(encoding='utf-8')
    return task, instruction, ROOT/'tasks'/task/'input'/name, ROOT/'private'/'reference'/task/name


def recalc(path: Path):
    if not SOFFICE:
        raise RuntimeError('LibreOffice executable not found; set OFFICEEDITBENCH_SOFFICE.')
    with tempfile.TemporaryDirectory(prefix='obm-independent-') as tmp:
        base = Path(tmp)
        source, output = base/'source'/path.name, base/'output'
        source.parent.mkdir()
        output.mkdir()
        shutil.copy2(path, source)
        run = subprocess.run([str(SOFFICE), '--headless',
                              f'-env:UserInstallation={(base/"profile").as_uri()}',
                              '--convert-to', 'xlsx', '--outdir', str(output), str(source)],
                             capture_output=True, text=True, timeout=60)
        assert run.returncode == 0 and (output/path.name).exists(), run.stderr
        return load_workbook(output/path.name, data_only=True)


def slide_text(slide):
    return '\n'.join(shape.text for shape in slide.shapes if shape.has_text_frame)


def titled(deck):
    return {next(shape.text for shape in slide.shapes if shape.has_text_frame and shape.text.strip()): slide
            for slide in deck.slides}


def document_text(doc):
    return '\n'.join(p.text for p in doc.paragraphs)


def check_001():
    _, ins, src, ref = paths(1, 'service_requests.xlsx')
    a,b = load_workbook(src),load_workbook(ref)
    assert '24' in ins and 'yyyy-mm-dd' in ins
    first = date.fromisoformat(a['Requests']['B2'].value.replace('/','-'))
    assert all(isinstance(a['Requests'].cell(r,2).value,str) for r in range(2,26))
    assert all(b['Requests'].cell(r,2).value.date()==first+timedelta(days=r-2)
               for r in range(2,26))
    return '24 text dates independently mapped to Jan 1–24'


def check_002():
    _, ins, src, ref = paths(2, 'inspections.xlsx')
    a,b = load_workbook(src),recalc(ref)
    assert '状态' in ins
    today=a['Settings']['B2'].value
    expected=[]
    for row in list(a['Inspections'].values)[1:]:
        due,done=row[3],row[4]
        expected.append('Closed on time' if done is not None and done<=due else
                        'Closed late' if done is not None else
                        'Overdue' if due<today else 'Open')
    got=[b['Inspections'].cell(r,7).value for r in range(2,602)]
    assert got==expected
    return f'{len(got)} statuses independently recomputed from dates'


def check_003():
    _, ins, src, ref = paths(3, 'purchases.xlsx')
    a,b=load_workbook(src),recalc(ref)
    assert '例外' in ins
    approved=a['Rates']['B3'].value
    exceptions={row[0]:row[1] for row in list(a['Exceptions'].values)[1:] if row[0]}
    assert b['Rates']['B2'].value==approved
    expected=[exceptions.get(row[0],approved) for row in list(a['Purchases'].values)[1:]]
    actual=[b['Purchases'].cell(r,6).value for r in range(2,702)]
    assert all(abs(x-y)<1e-8 for x,y in zip(actual,expected))
    return f'{len(actual)} invoice rates derive from signed rate and {len(exceptions)} exceptions'


def check_004():
    _, ins, src, ref = paths(4, 'attendance.xlsx')
    a,b=load_workbook(src),recalc(ref)
    assert '汇总' in ins
    grouped=defaultdict(lambda:[0,0])
    for row in list(a['Attendance'].values)[1:]:
        grouped[(row[1],row[2])][0]+=1
        grouped[(row[1],row[2])][1]+=row[5] or 0
    for row in list(b['MonthlySummary'].values)[1:]:
        count,attended=grouped[(row[0],row[1])]
        assert row[2]==count and row[3]==attended
        assert row[4] in (None,'') if count==0 else abs(row[4]-attended/count)<1e-8
    return '48 site-month count, attendance and blank-denominator cells independently recomputed'


def check_005():
    _,ins,src,ref=paths(5,'service_review.pptx')
    a,b=titled(Presentation(src)),titled(Presentation(ref))
    signed=re.search(r'处理时间中位数：\s*(\d+)\s*小时',slide_text(a['批准数据']))
    assert signed and '可编辑' in ins
    value=int(signed.group(1))
    assert f'工单处理时间中位数：{value} 小时' in slide_text(b['关键服务指标'])
    chart=next(s.chart for s in b['处理时间趋势'].shapes if s.has_chart)
    cats=[x.label for x in chart.plots[0].categories]
    assert chart.series[0].values[cats.index('Q3')]==value
    return f'signed slide value {value} propagated to text and editable chart'


def check_006():
    _,ins,src,ref=paths(6,'training.pptx')
    a,b=Presentation(src),Presentation(ref)
    assert 'Follow-up' in ins and 'Resolution' in ins
    names=[next(s.text for s in slide.shapes if s.has_text_frame and s.text.strip()) for slide in b.slides]
    assert names.index('On-site work')+1==names.index('Follow-up')
    assert names.index('Follow-up')+1==names.index('Resolution')
    agenda=slide_text(titled(b)['Agenda'])
    assert agenda.index('On-site work')<agenda.index('Follow-up')<agenda.index('Resolution')
    old=titled(a);new=titled(b)
    assert all(old[name].notes_slide.notes_text_frame.text==new[name].notes_slide.notes_text_frame.text
               for name in old)
    assert all(f'{i} / {len(b.slides)}' in slide_text(slide) for i,slide in enumerate(b.slides,1))
    return 'reordered process, agenda, page labels and per-slide notes checked'


def check_007():
    _,ins,src,ref=paths(7,'funding_request.pptx')
    a,b=titled(Presentation(src)),titled(Presentation(ref))
    approved=re.search(r'本次申报应使用预算版本\s*(\d{4}\.\d+)',slide_text(a['批准记录']))
    assert approved and '历史' in ins
    version=approved.group(1)
    target=['社区设施经费申报','预算摘要','风险与应对','提交清单']
    assert all(version in slide_text(b[name]) for name in target)
    assert slide_text(b['历史比较'])==slide_text(a['历史比较'])
    return f'approved version {version} propagated to four active slides; history held'


def check_008():
    _,ins,src,ref=paths(8,'annual_report.docx')
    a,b=Document(src),Document(ref)
    appendix=document_text(a).split('附录：复核记录')[-1]
    assert '执行摘要' in ins and '317' in appendix and '1,204' in appendix
    summary=document_text(b).split('一、项目范围')[0]
    assert '1,204' in summary
    rows=[[c.text for c in r.cells] for r in b.tables[0].rows]
    by_name={row[0]:row[1] for row in rows}
    assert by_name['第四季度']=='317' and by_name['年度合计']=='1,204'
    return 'approved appendix figures propagated to summary and annual table'


def check_009():
    _,ins,src,ref=paths(9,'service_policy.docx')
    a,b=Document(src),Document(ref)
    approval=document_text(a).split('附录 B：修订批准记录')[-1]
    email=re.search(r'变更为\s*([\w.+-]+@[\w.-]+)',approval)
    phone=re.search(r'电话变更为\s*([\d-]+)',approval)
    assert email and phone and '历史' in ins
    text=document_text(b)
    assert text.count(email.group(1))>=3 and text.count(phone.group(1))>=3
    assert document_text(b).split('附录 A：2025 年历史联系方式')[-1].split('附录 B：修订批准记录')[0]==document_text(a).split('附录 A：2025 年历史联系方式')[-1].split('附录 B：修订批准记录')[0]
    return 'approved contact values in current sections; historical appendix unchanged'


def check_010():
    _,ins,src,ref=paths(10,'meeting_minutes.docx')
    a,b=Document(src),Document(ref)
    approval=document_text(a).split('附录 A：已批准补充事项')[-1]
    assert all(term in approval for term in ('ACT-09','郑晨','2026-10-16')) and 'ACT-09' in ins
    old=[[c.text for c in r.cells] for r in a.tables[0].rows]
    new=[[c.text for c in r.cells] for r in b.tables[0].rows]
    assert old==new[:-1] and new[-1]==['ACT-09','完成东区服务点的照明巡检，并向秘书处提交记录','郑晨','2026-10-16']
    return 'approved action appended after eight unchanged original actions'


def main():
    rows=[]
    for number in range(1,11):
        task=f'OBM-{number:03d}'
        detail=globals()[f'check_{number:03d}']()
        rows.append({'task_id':task,'passed':True,'independent_evidence':detail})
        print(f'{task}: {detail}')
    result={'task_count':10,'passed':10,'gold_read':False,'tasks':rows}
    (ROOT/'qa'/'independent_audit.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')


if __name__=='__main__':
    main()
