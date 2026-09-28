#!/usr/bin/env python3
"""Independent second-pass mutations for OBM-031..050 verifier behavior.

All modified Office files live in a temporary directory.  No public input or
reference is rewritten by this test.
"""
from __future__ import annotations

import json
import io
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT,verify


def make_submission(base:Path,task:str,label:str)->Path:
    out=base/task/label
    out.mkdir(parents=True)
    for path in (ROOT/'private'/'reference'/task).iterdir():
        shutil.copy2(path,out/path.name)
    return out


def patch_pptx(path:Path,replacements:dict[str,str])->None:
    temp=path.with_suffix('.test-tmp')
    seen={old:0 for old in replacements}
    with zipfile.ZipFile(path) as src,zipfile.ZipFile(temp,'w') as dst:
        for item in src.infolist():
            data=src.read(item.filename)
            if item.filename.startswith('ppt/slides/slide') and item.filename.endswith('.xml'):
                for old,new in replacements.items():
                    needle=old.encode('utf-8')
                    seen[old]+=data.count(needle)
                    data=data.replace(needle,new.encode('utf-8'))
            dst.writestr(item,data)
    if not all(seen.values()):
        temp.unlink()
        raise AssertionError(f'PPT text to replace not found: {seen}')
    temp.replace(path)


def mutate_formula(path:Path,number:int,constant:bool)->None:
    book=load_workbook(path)
    if number==34:
        sheet=book['RegionalSummary']
        if constant:
            approved=['AUS','BRA','CAN']
            values={}
            raw=book['CountryGDP']
            for row in range(2,raw.max_row+1):
                code,year=raw.cell(row,1).value,raw.cell(row,3).value
                if code in approved and year in (2022,2023):
                    values[(code,year)]=raw.cell(row,4).value
            for address,year in [('B2',2022),('B3',2023)]:
                sheet[address]='='+repr(sum(values[(code,year)] for code in approved)/3/1e9)
        else:
            for address in ('B2','B3'):
                sheet[address]=sheet[address].value.replace('AVERAGE(','SUM(').replace(')/1000000000',')/3/1000000000')
    elif number==35:
        sheet=book['Review']
        if constant:
            sheet['B3']='='+str(sum(book['Flights'].cell(row,8).value for row in range(2,book['Flights'].max_row+1)))
        else:
            sheet['B3']='=SUM(Flights!H2:H1401)+0'
    else:
        book['Review']['B3']='='+str(book['Review']['B2'].value/1e6) if constant else '=B2*0.000001'
    book.save(path)


def solve_045_from_input(base:Path)->Path:
    """Create a temporary answer from public input and instruction only.

    The official page says 2023/2024 are missing, so remove the two zero cache
    points, blank their editable workbook cells, show gaps, and rewrite the two
    erroneous on-slide statements.  No gold/reference asset is read here.
    """
    task='OBM-045';out=base/task/'input_only_solution';out.mkdir(parents=True)
    original=ROOT/'tasks'/task/'input'/'missing_year_trend.pptx'
    result=out/original.name
    chart_ns='http://schemas.openxmlformats.org/drawingml/2006/chart'
    sheet_ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'

    def clear_embedded_workbook(data:bytes)->bytes:
        stream=io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(data)) as source,zipfile.ZipFile(stream,'w') as target:
            for item in source.infolist():
                content=source.read(item.filename)
                if item.filename=='xl/worksheets/sheet1.xml':
                    root=ET.fromstring(content)
                    for row in root.findall(f'.//{{{sheet_ns}}}row'):
                        for cell in list(row):
                            if cell.tag==f'{{{sheet_ns}}}c' and cell.get('r') in ('B6','B7'):
                                row.remove(cell)
                    content=ET.tostring(root,encoding='utf-8',xml_declaration=True)
                target.writestr(item,content)
        return stream.getvalue()

    with zipfile.ZipFile(original) as source,zipfile.ZipFile(result,'w') as target:
        for item in source.infolist():
            data=source.read(item.filename)
            if item.filename.startswith('ppt/slides/slide') and item.filename.endswith('.xml'):
                data=data.replace('状态：0，呈断崖式下降'.encode(),
                                  '状态：缺失，暂无可用数据'.encode())
            elif item.filename.endswith('/charts/chart1.xml'):
                chart=ET.fromstring(data)
                val_cache=chart.find(f'.//{{{chart_ns}}}val/{{{chart_ns}}}numRef/{{{chart_ns}}}numCache')
                assert val_cache is not None
                for point in list(val_cache):
                    if point.tag==f'{{{chart_ns}}}pt' and point.get('idx') in ('4','5'):
                        val_cache.remove(point)
                body=chart.find(f'{{{chart_ns}}}chart')
                assert body is not None
                body.append(ET.Element(f'{{{chart_ns}}}dispBlanksAs',{'val':'gap'}))
                data=ET.tostring(chart,encoding='utf-8',xml_declaration=True)
            elif item.filename.endswith('ppt/embeddings/chart-data-snapshot-001.xlsx'):
                data=clear_embedded_workbook(data)
            target.writestr(item,data)
    return out


def main()->None:
    tests=[]
    with tempfile.TemporaryDirectory(prefix='obm-cross-second-audit-') as td:
        base=Path(td)
        for number in (34,35,36):
            task=f'OBM-{number:03d}'
            for constant,expected in ((True,False),(False,True)):
                label='constant_formula' if constant else 'equivalent_formula'
                out=make_submission(base,task,label)
                mutate_formula(next(out.glob('*.xlsx')),number,constant)
                result=verify(task,out)
                tests.append({'task':task,'probe':label,'expected_pass':expected,
                              'actual_pass':result['passed'],
                              'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        task='OBM-033';out=make_submission(base,task,'target_row_wrong_metadata')
        path=out/'renewal_memo.docx';doc=Document(path)
        row=next(row for row in doc.tables[0].rows if row.cells[0].text=='CT-0042')
        row.cells[2].text='未核准'
        doc.save(path)
        result=verify(task,out)
        tests.append({'task':task,'probe':'target_row_wrong_metadata','expected_pass':False,
                      'actual_pass':result['passed'],'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        task='OBM-031';out=make_submission(base,task,'extra_far_cell')
        path=out/'completion_rate.xlsx';book=load_workbook(path)
        book['Review']['Z2000']='unrequested edit'
        book.save(path)
        result=verify(task,out)
        tests.append({'task':task,'probe':'extra_far_cell','expected_pass':False,
                      'actual_pass':result['passed'],
                      'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        for task,label,replacements,expected in (
            ('OBM-045','valid_missing_paraphrase',{'不能推断归零':'暂无可用数据'},True),
            ('OBM-050','valid_suppression_paraphrase',{'图中留空':'图中不显示'},True),
            ('OBM-046','wrong_alt_order',{'受理工单后核对证据，再分派责任组':'分派责任组后受理工单，再核对证据'},False),
            ('OBM-046','valid_alt_synonyms',{'受理工单后核对证据，再分派责任组':'接单后审核材料，再派单给责任组'},True),
        ):
            out=make_submission(base,task,label)
            patch_pptx(next(out.glob('*.pptx')),replacements)
            result=verify(task,out)
            tests.append({'task':task,'probe':label,'expected_pass':expected,
                          'actual_pass':result['passed'],
                          'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        task='OBM-045';out=make_submission(base,task,'stale_embedded_workbook')
        path=out/'missing_year_trend.pptx'
        source=ROOT/'tasks'/task/'input'/path.name
        with zipfile.ZipFile(source) as initial:
            old_embedding=initial.read('ppt/embeddings/chart-data-snapshot-001.xlsx')
        temp=path.with_suffix('.test-tmp')
        with zipfile.ZipFile(path) as current,zipfile.ZipFile(temp,'w') as target:
            for item in current.infolist():
                data=old_embedding if item.filename=='ppt/embeddings/chart-data-snapshot-001.xlsx' else current.read(item.filename)
                target.writestr(item,data)
        temp.replace(path)
        result=verify(task,out)
        tests.append({'task':task,'probe':'stale_embedded_workbook','expected_pass':False,
                      'actual_pass':result['passed'],
                      'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
        out=solve_045_from_input(base)
        result=verify(task,out)
        tests.append({'task':task,'probe':'input_only_solution','expected_pass':True,
                      'actual_pass':result['passed'],
                      'failed_checks':[x['id'] for x in result['results'] if not x['passed']]})
    report={'total':len(tests),'correct':sum(row['expected_pass']==row['actual_pass'] for row in tests),'tests':tests}
    (ROOT/'qa'/'second_audit.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
    for row in tests:
        print(f"{row['task']} {row['probe']}: {'OK' if row['expected_pass']==row['actual_pass'] else 'MISMATCH'}")
    print(f"second audit: {report['correct']}/{report['total']}")
    raise SystemExit(0 if report['correct']==report['total'] else 1)


if __name__=='__main__':main()
