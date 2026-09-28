#!/usr/bin/env python3
"""Re-derive each target from public inputs only, then compare the reference.

This intentionally does not import the verifier or read private/gold.
"""
from __future__ import annotations
import json
import math
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[1]
def input_file(task,suffix):return next((ROOT/'tasks'/task/'input').glob('*'+suffix))
def reference_file(task,suffix):return ROOT/'private'/'reference'/task/input_file(task,suffix).name
def wb(task,ref=False):return load_workbook(reference_file(task,'.xlsx') if ref else input_file(task,'.xlsx'))
def deck(task,ref=False):return Presentation(reference_file(task,'.pptx') if ref else input_file(task,'.pptx'))
def doc(task,ref=False):return Document(reference_file(task,'.docx') if ref else input_file(task,'.docx'))
def text(slide):return ' '.join(s.text for s in slide.shapes if s.has_text_frame)
def chart(slide):return next(s.chart for s in slide.shapes if s.has_chart)
def values(slide):return list(chart(slide).series[0].values)
def series_name(series):
    from pptx.oxml.ns import qn
    tx=series._element.find(qn('c:tx'))
    literal=tx.find(qn('c:v')) if tx is not None else None
    return (literal.text if literal is not None else series.name)
def close(a,b):return isinstance(a,(int,float)) and math.isclose(a,b,rel_tol=1e-6,abs_tol=1e-4)
def assert_all(*checks):return all(checks)

def audit(task):
    n=task[-3:]
    if n=='031':
        source=wb(task);out=wb(task,True);unit=source['Review']['D2'].value
        row=next(r for r in range(2,source['InstitutionData'].max_row+1) if source['InstitutionData'].cell(r,1).value==unit)
        expected=source['InstitutionData'].cell(row,4).value
        prose=' '.join(p.text for p in doc(task,True).paragraphs)
        return assert_all(close(out['Review']['B2'].value,expected),f'{expected*100:.2f}%' in prose,'首次入学、全日制' in prose)
    if n=='032':
        source=wb(task);out=wb(task,True);records=source['Sales']
        row=next(r for r in range(2,records.max_row+1) if records.cell(r,2).value==1 and records.cell(r,3).value=='CA')
        expected=records.cell(row,8).value
        p=deck(task,True)
        return close(out['Review']['B2'].value,expected) and close(values(p.slides[5])[0],expected/1e6)
    if n=='033':
        source=wb(task);out=wb(task,True)
        approvals={source['Approvals'].cell(r,1).value:source['Approvals'].cell(r,2).value for r in range(2,4)}
        contracts={out['Contracts'].cell(r,1).value:out['Contracts'].cell(r,4).value for r in range(2,out['Contracts'].max_row+1)}
        table=doc(task,True).tables[0]
        memo={row.cells[0].text:row.cells[1].text for row in table.rows[1:]}
        return all(contracts[k]==memo[k]==v for k,v in approvals.items())
    if n=='034':
        source=wb(task);out=wb(task,True);members=[x.strip() for x in source['Approval']['B2'].value.split(',')]
        records={(source['CountryGDP'].cell(r,1).value,source['CountryGDP'].cell(r,3).value):source['CountryGDP'].cell(r,4).value
                 for r in range(2,source['CountryGDP'].max_row+1)}
        expected=sum(records[(k,2023)] for k in members)/len(members)/1e9
        p=deck(task,True)
        return [out['Members'].cell(r,1).value for r in range(2,5)]==members and close(values(p.slides[5])[1],expected)
    if n=='035':
        source=wb(task);flights=source['Flights'];active=sum(flights.cell(r,8).value for r in range(2,flights.max_row+1));on=sum(flights.cell(r,9).value for r in range(2,flights.max_row+1))
        p=deck(task,True);note=p.slides[5].notes_slide.notes_text_frame.text
        return close(values(p.slides[5])[0],100*on/active) and str(active) in note
    if n=='036':
        source=wb(task);p=doc(task,True);value=source['Review']['B2'].value;prior=source['Review']['B4'].value
        t=' '.join(x.text for x in p.paragraphs)
        return f'{value/1e6:,.1f}' in t and f'{(value/1e6/prior-1)*100:.1f}%' in t
    if n=='037':
        p=deck(task);q=deck(task,True);m=re.search(r'签发一月值：([\d,]+) MWh',text(p.slides[10]))
        assert m;expected=int(m.group(1).replace(',',''))
        return close(values(q.slides[5])[0],expected/1e6) and f'{expected:,}' in q.slides[5].notes_slide.notes_text_frame.text
    if n=='038':
        p=deck(task);q=deck(task,True);m=re.search(r'2010-02 £([\d,]+\.\d+)',text(p.slides[10]));assert m
        expected=float(m.group(1).replace(',',''))
        return close(values(q.slides[5])[2],expected) and close(values(q.slides[8])[2],expected) and f'{expected:,.2f}' in text(q.slides[1])
    if n=='039':
        p=deck(task);q=deck(task,True);m=re.search(r'数值 ([\d.]+)% 与 ([\d.]+)%',text(p.slides[10]));assert m
        a,b=map(float,m.groups())
        return all(close(x,y) for x,y in zip(values(q.slides[5]),[a,b])) and 'C150_4' in text(q.slides[12])
    if n=='040':
        p=deck(task);q=deck(task,True);order=re.search(r'批准展示顺序：([A-Z、]+)',text(p.slides[10])).group(1).split('、')
        before={series_name(s):list(s.values) for s in chart(p.slides[5]).series}
        after={series_name(s):list(s.values) for s in chart(q.slides[5]).series}
        return [series_name(s) for s in chart(q.slides[5]).series]==order and before==after
    if n=='041':
        p=deck(task);q=deck(task,True);a,b=values(p.slides[5]),values(q.slides[5])
        return a[1]-1==b[1] and a[2]+1==b[2] and sum(a)==sum(b) and 'Q2' in q.slides[5].notes_slide.notes_text_frame.text
    if n=='042':
        p=deck(task);q=deck(task,True);m=re.search(r'晚点 (\d+)，取消 (\d+)',text(p.slides[10]));assert m
        delayed,cancelled=map(int,m.groups());v=values(q.slides[5])
        return close(v[0],delayed) and close(v[1],cancelled) and close(sum(v),1400)
    if n=='043':
        p=deck(task);q=deck(task,True);period=re.search(r'目标记录财政期间为 (\d{4} Q\d)',text(p.slides[10])).group(1)
        return period in text(q.slides[5]) and period in q.slides[5].notes_slide.notes_text_frame.text and values(p.slides[5])==values(q.slides[5])
    if n=='044':
        p=deck(task);q=deck(task,True);m=re.search(r'CA ([\d,]+) MWh = ([\d,]+) kWh；NY ([\d,]+) MWh',text(p.slides[10]));assert m
        ca,ca_kwh,ny=[int(x.replace(',','')) for x in m.groups()]
        return ca*1000==ca_kwh and all(close(x,y) for x,y in zip(values(q.slides[5]),[ca_kwh,ny*1000]))
    if n=='045':
        p=deck(task);q=deck(task,True);approval=text(p.slides[10]);v=values(q.slides[5])
        with zipfile.ZipFile(reference_file(task,'.pptx')) as package:
            item=next(name for name in package.namelist() if '/charts/' in name and name.endswith('.xml') and '/_rels/' not in name)
            xml=ET.fromstring(package.read(item));display=xml.find('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}dispBlanksAs')
        return '2023、2024 均为缺失' in approval and v[4:] == [None,None] and '缺失' in text(q.slides[1]) and display is not None and display.get('val')=='gap'
    if n=='046':
        p=deck(task);q=deck(task,True)
        assert '受理、证据核对、分派' in text(p.slides[10])
        alts=[]
        for i in [5,8]:
            shape=next(x for x in q.slides[i].shapes if x.shape_type==13)
            alts.append(shape._element._nvXxPr.cNvPr.get('descr',''))
        return all(x in alts[0] for x in ['受理','证据','分派']) and all(x in alts[1] for x in ['现场','回访','结案'])
    if n=='047':
        p=deck(task);q=deck(task,True);m=re.search(r'M-03 数据迁移完成日 (\d{4}-\d\d-\d\d)',text(p.slides[10]));assert m
        rows=[[c.text for c in row.cells] for row in next(x.table for x in q.slides[5].shapes if x.has_table).rows]
        target=next(r for r in rows if r[0]=='M-03')
        return target[2]=='Q4' and target[3]==m.group(1) and 'Q4 数据迁移' in text(q.slides[1])
    if n=='048':
        w=wb(task);rows={w['PublishedValues'].cell(r,1).value:w['PublishedValues'].cell(r,3).value for r in range(2,4)}
        p=deck(task,True);v=values(p.slides[5])
        return close(v[0],rows['CA']/1e6) and close(v[1],rows['NY']/1e6) and f"{rows['CA']-rows['NY']:,}" in text(p.slides[1])
    if n=='049':
        w=wb(task);expected=[w['MonthlyNet'].cell(r,4).value for r in range(2,5)];p=deck(task,True)
        return all(all(close(a,b) for a,b in zip(values(p.slides[i]),expected)) for i in [5,8]) and '负数量退货' in text(p.slides[13])
    if n=='050':
        w=wb(task);rate=w['PublishedValues']['C2'].value;p=deck(task,True)
        return close(values(p.slides[5])[0],rate*100) and values(p.slides[8])[1] is None and 'PS' in text(p.slides[12])
    raise ValueError(task)

def main():
    rows=[]
    for n in range(31,51):
        task=f'OBM-{n:03d}'
        try: result=bool(audit(task));reason='' if result else 'independent target mismatch'
        except Exception as exc:result=False;reason=f'{type(exc).__name__}: {exc}'
        rows.append({'task_id':task,'passed':result,'reason':reason})
        print(f"{task}: {'PASS' if result else 'FAIL'} {reason}")
    report={'passed':sum(x['passed'] for x in rows),'total':len(rows),'tasks':rows}
    (ROOT/'qa'/'independent_audit.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
    print(f"independent: {report['passed']}/{report['total']}")

if __name__=='__main__':main()
