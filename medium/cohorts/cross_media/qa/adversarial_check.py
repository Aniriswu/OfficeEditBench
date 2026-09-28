#!/usr/bin/env python3
"""Inject one wrong answer and one out-of-scope edit per task."""
from __future__ import annotations

import json
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, verify, workbook_diff, slide_text, image_alts, native_tables


def mutate_xlsx(task,path,kind):
    book=load_workbook(path)
    if kind=='overedit':book['Overview']['B2']='Unauthorized renamed workbook'
    else:
        n=task[-3:]
        if n=='031':book['Review']['B2']=.99
        elif n=='032':book['Review']['B2']=1
        elif n=='033':
            row=next(r for r in range(2,book['Contracts'].max_row+1) if book['Contracts'].cell(r,1).value=='CT-0042')
            book['Contracts'].cell(row,4).value='2026-06-30'
        elif n=='034':book['Members']['A4']='CHN'
        elif n=='035':book['Review']['B3']='=COUNTA(Flights!A2:A1401)'
        else:book['Review']['B3']='=B2/1000'
    book.save(path)


def mutate_doc(task,path,kind):
    doc=Document(path)
    if kind=='overedit':doc.paragraphs[1].text += ' Unauthorized change.'
    elif task.endswith('033'):
        doc.tables[0].rows[1].cells[1].text='2026-06-30'
    else:
        anchor='本说明与完成率工作簿' if task.endswith('031') else '本培训稿演示'
        p=next(x for x in doc.paragraphs if anchor in x.text)
        p.text=p.text.replace('28.74%','99.99%').replace('2,466.0','2,466,000.0')
    doc.save(path)


def mutate_ppt(task,path,kind):
    p=Presentation(path)
    if kind=='overedit':
        shape=next(x for x in p.slides[-1].shapes if x.has_text_frame and x.text.strip())
        shape.text += ' Unauthorized change.'
    elif task.endswith('046'):
        shape=next(x for x in p.slides[5].shapes if x.shape_type==13)
        shape._element._nvXxPr.cNvPr.set('descr','')
    elif task.endswith('047'):
        native_tables(p.slides[5])[0].cell(3,2).text='Q3'
    else:
        inp=Presentation(ROOT/'tasks'/task/'input'/path.name)
        for i,(old,new) in enumerate(zip(inp.slides,p.slides)):
            aa=[x for x in old.shapes if x.has_text_frame]
            bb=[x for x in new.shapes if x.has_text_frame]
            changed=[j for j in range(min(len(aa),len(bb))) if aa[j].text!=bb[j].text]
            if changed:
                j=changed[0];bb[j].text=aa[j].text;break
        else:raise RuntimeError(f'{task}: no changed text to revert')
    p.save(path)


def main():
    rows=[]
    with tempfile.TemporaryDirectory(prefix='obm-cross-adversarial-') as td:
        temp=Path(td)
        for n in range(31,51):
            task=f'OBM-{n:03d}'
            meta=json.loads((ROOT/'tasks'/task/'task.json').read_text())
            for kind in ['wrong_answer','overedit']:
                submission=temp/task/kind;submission.mkdir(parents=True)
                for name in meta['deliverables']:
                    shutil.copy2(ROOT/'private'/'reference'/task/name,submission/name)
                chosen=meta['deliverables'][0]
                if chosen.endswith('.xlsx'):mutate_xlsx(task,submission/chosen,'overedit' if kind=='overedit' else 'wrong')
                elif chosen.endswith('.docx'):mutate_doc(task,submission/chosen,'overedit' if kind=='overedit' else 'wrong')
                else:mutate_ppt(task,submission/chosen,'overedit' if kind=='overedit' else 'wrong')
                result=verify(task,submission)
                rows.append({'task_id':task,'kind':kind,'rejected':not result['passed'],
                             'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
                print(f"{task} {kind}: {'REJECT' if not result['passed'] else 'MISSED'}",flush=True)
        # The author reference contains blank data points. Removing only the
        # OOXML gap display setting makes LibreOffice draw a false fall to zero.
        task='OBM-045';name='missing_year_trend.pptx';submission=temp/task/'gap_regression';submission.mkdir(parents=True)
        path=submission/name
        with zipfile.ZipFile(ROOT/'private'/'reference'/task/name) as source,zipfile.ZipFile(path,'w') as target:
            for item in source.infolist():
                data=source.read(item.filename)
                if '/charts/' in item.filename and item.filename.endswith('.xml') and '/_rels/' not in item.filename:
                    tree=ET.fromstring(data);ns='http://schemas.openxmlformats.org/drawingml/2006/chart'
                    parent=tree.find(f'{{{ns}}}chart');display=parent.find(f'{{{ns}}}dispBlanksAs')
                    if display is not None:parent.remove(display)
                    data=ET.tostring(tree,encoding='utf-8',xml_declaration=True)
                target.writestr(item,data)
        result=verify(task,submission)
        rows.append({'task_id':task,'kind':'gap_regression','rejected':not result['passed'],
                     'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        print(f"{task} gap_regression: {'REJECT' if not result['passed'] else 'MISSED'}",flush=True)
    report={'tests':rows,'rejected':sum(x['rejected'] for x in rows),'total':len(rows)}
    (ROOT/'qa'/'adversarial.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
    print(f"adversarial: {report['rejected']}/{report['total']} rejected")

if __name__=='__main__':main()
