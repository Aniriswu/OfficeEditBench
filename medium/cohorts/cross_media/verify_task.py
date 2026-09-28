#!/usr/bin/env python3
"""Deterministic, source-aware verifier for medium OBM-031..050 tasks."""
from __future__ import annotations

import argparse
import io
import json
import math
import os
import posixpath
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from pptx import Presentation

ROOT=Path(__file__).resolve().parent


class Score:
    def __init__(self,task): self.task=task;self.results=[]
    def add(self,key,passed,message,category='semantic',weight=1):
        self.results.append({'id':key,'passed':bool(passed),'message':message,'category':category,'weight':weight})
    def build(self):
        def part(name):
            rows=[x for x in self.results if x['category']==name]
            return 100*sum(x['weight'] for x in rows if x['passed'])/sum(x['weight'] for x in rows) if rows else 100.
        semantic=part('semantic');preservation=part('preservation')
        return {'task_id':self.task,'passed':bool(self.results) and all(x['passed'] for x in self.results),
                'score':round(.75*semantic+.25*preservation,2),'semantic_score':round(semantic,2),
                'preservation_score':round(preservation,2),'results':self.results}


def same(a,b):
    if isinstance(a,(float,int)) and isinstance(b,(float,int)) and not isinstance(a,bool) and not isinstance(b,bool):
        return math.isclose(a,b,rel_tol=1e-8,abs_tol=1e-7)
    return a==b


def workbook_diff(a,b):
    changed=set()
    for sheet in a.sheetnames:
        if sheet not in b: continue
        x,y=a[sheet],b[sheet]
        # Include cells introduced beyond the source used range as well as
        # existing cells.  Iterating the sparse coordinate union avoids a
        # pathological scan if an output adds a far-away populated cell.
        for key in x._cells.keys() | y._cells.keys():
            left=x._cells.get(key);right=y._cells.get(key)
            if not same(left.value if left is not None else None,
                        right.value if right is not None else None):
                from openpyxl.utils.cell import get_column_letter
                changed.add((sheet,f'{get_column_letter(key[1])}{key[0]}'))
    return changed


def office_recalc(path):
    explicit=os.environ.get('OFFICEEDITBENCH_SOFFICE')
    soffice=explicit if explicit and Path(explicit).is_file() else shutil.which(explicit) if explicit else None
    soffice=soffice or shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice: return None
    with tempfile.TemporaryDirectory(prefix='obm-cross-recalc-') as tmp:
        base=Path(tmp); src=base/'source'/path.name;out=base/'out';src.parent.mkdir();out.mkdir()
        shutil.copy2(path,src)
        run=subprocess.run([soffice,'--headless',f'-env:UserInstallation={(base/"profile").as_uri()}',
                            '--convert-to','xlsx','--outdir',str(out),str(src)],capture_output=True,text=True,timeout=90)
        if run.returncode or not (out/src.name).exists(): return None
        return load_workbook(out/src.name,data_only=True)


def check_formula_sensitivity(task,output_path,baseline,gold):
    """Recalculate a private copy after a controlled upstream input change.

    A formula such as ``=123`` can match the frozen answer while not actually
    depending on the source data.  This probe accepts any working formula
    structure, rather than requiring the author's exact formula text.
    """
    num=task[-3:]
    with tempfile.TemporaryDirectory(prefix='obm-cross-probe-') as tmp:
        probe=Path(tmp)/output_path.name
        shutil.copy2(output_path,probe)
        book=load_workbook(probe)
        if num=='034':
            code=gold['metrics']['selected'][0]
            touched=[]
            for row in range(2,book['CountryGDP'].max_row+1):
                year=book['CountryGDP'].cell(row,3).value
                if book['CountryGDP'].cell(row,1).value==code and year in (2022,2023):
                    book['CountryGDP'].cell(row,4).value+=3_000_000_000
                    touched.append(year)
            if sorted(touched)!=[2022,2023]:return False
        elif num=='035':
            flights=book['Flights']
            row=next((r for r in range(2,flights.max_row+1)
                      if flights.cell(r,7).value==1 and flights.cell(r,8).value==0
                      and flights.cell(r,9).value==0),None)
            if row is None:return False
            flights.cell(row,7).value=0
            flights.cell(row,8).value=1
        elif num=='036':
            book['Review']['B2'].value+=1_000_000
            book['Facts']['I2'].value+=1_000_000
        else:return False
        book.save(probe)
        changed=office_recalc(probe)
        if changed is None:return False
        if num=='034':
            return (same(changed['RegionalSummary']['B2'].value-baseline['RegionalSummary']['B2'].value,1)
                    and same(changed['RegionalSummary']['B3'].value-baseline['RegionalSummary']['B3'].value,1))
        if num=='035':
            before=baseline['Review'];after=changed['Review']
            return (same(after['B2'].value,before['B2'].value)
                    and same(after['B3'].value-before['B3'].value,1)
                    and same(after['B4'].value,after['B2'].value/after['B3'].value))
        before=baseline['Review'];after=changed['Review']
        return (same(after['B3'].value-before['B3'].value,1)
                and same(after['B5'].value,after['B3'].value/after['B4'].value-1))


def check_workbook(task,source_path,ref_path,output_path,score,gold):
    source=load_workbook(source_path);ref=load_workbook(ref_path);out=load_workbook(output_path)
    score.add('sheet_structure',out.sheetnames==source.sheetnames,'工作表名称和顺序保留','preservation',2)
    if out.sheetnames!=source.sheetnames:return
    scope=workbook_diff(source,ref)
    actual=workbook_diff(source,out)
    unexpected=actual-scope
    score.add('other_cells',not unexpected,
              '非目标单元格的值与公式保留' if not unexpected else f'越权修改 {sorted(unexpected)[:5]}',
              'preservation',3)
    score.add('target_cells',all((sheet,cell) in scope and
              (out[sheet][cell].data_type=='f' if ref[sheet][cell].data_type=='f' else same(out[sheet][cell].value,ref[sheet][cell].value))
              for sheet,cell in scope),f'{len(scope)} 个目标单元格的类型/批准值正确',weight=3)
    num=task[-3:]
    if num=='033':
        rows={str(out['Contracts'].cell(r,1).value):r for r in range(2,out['Contracts'].max_row+1)}
        expected=gold['metrics']['changes']
        score.add('contract_keys',all(out['Contracts'].cell(rows[k],4).value==v for k,v in expected.items()),
                  '两份续期按合同编号匹配',weight=2)
    if num in {'034','035','036'}:
        formulas=[(s,c) for s,c in scope if ref[s][c].data_type=='f']
        score.add('editable_formulas',all(out[s][c].data_type=='f' for s,c in formulas),'目标计算仍为公式',weight=2)
        calc=office_recalc(output_path)
        score.add('recalculation_available',calc is not None,'可执行独立公式重算',weight=1)
        if calc:
            m=gold['metrics']
            if num=='034':
                records={(source['CountryGDP'].cell(r,1).value,source['CountryGDP'].cell(r,3).value):
                         source['CountryGDP'].cell(r,4).value for r in range(2,source['CountryGDP'].max_row+1)}
                expected_2022=sum(records[(code,2022)] for code in m['selected'])/len(m['selected'])/1e9
                score.add('recalculated_averages',same(calc['RegionalSummary']['B2'].value,expected_2022) and
                          same(calc['RegionalSummary']['B3'].value,m['average2023']),'2022/2023 年平均值正确',weight=3)
                members=[calc['Members'].cell(r,1).value for r in range(2,5)]
                score.add('approved_members',members==m['selected'],'成员列表与批准名单一致',weight=2)
            elif num=='035':
                ok=same(calc['Review']['B2'].value,m['ontime']) and same(calc['Review']['B3'].value,m['active']) and same(calc['Review']['B4'].value,m['correct'])
                score.add('recalculated_rate',ok,'分子、分母、准点率重算正确',weight=3)
            else:
                ok=same(calc['Review']['B3'].value,m['correct']) and same(calc['Review']['B5'].value,m['yoy'])
                score.add('recalculated_millions_yoy',ok,'百万美元及同比重算正确',weight=3)
            score.add('formula_reacts_to_source',check_formula_sensitivity(task,output_path,calc,gold),
                      '计算公式随相关源数据变化而更新',weight=3)


def paragraphs(doc): return [p.text for p in doc.paragraphs]
def tables(doc): return [[[cell.text for cell in row.cells] for row in t.rows] for t in doc.tables]


def check_doc(task,source_path,ref_path,out_path,score,gold):
    src,ref,out=Document(source_path),Document(ref_path),Document(out_path)
    a,b,c=paragraphs(src),paragraphs(ref),paragraphs(out)
    score.add('paragraph_structure',len(a)==len(b)==len(c),'段落数量保留','preservation',1)
    if len(a)!=len(c): return
    scope={i for i,(x,y) in enumerate(zip(a,b)) if x!=y}
    unexpected=[i for i in range(len(a)) if i not in scope and a[i]!=c[i]]
    score.add('other_paragraphs',not unexpected,'未涉及章节文字保留' if not unexpected else f'非目标段落变化 {unexpected[:5]}','preservation',3)
    num=task[-3:];m=gold['metrics']
    if num=='031':
        rate=f"{m['correct']*100:.2f}%"
        summary=next((c[i] for i in scope if '本说明与完成率工作簿' in a[i]),'')
        definition=next((c[i] for i in scope if '本次简报使用 C150_4' in a[i]),'')
        score.add('summary_rate',rate in summary and f"{m['old']*100:.2f}%" not in summary,'摘要使用 C150_4 比率',weight=3)
        score.add('cohort_definition',all(x in definition for x in ['首次入学','全日制','150%','群组']) and '所有录取学生' not in definition,
                  '分母和时间窗口定义正确',weight=3)
    elif num=='033':
        old,new=tables(src),tables(out)
        score.add('list_structure',len(old)==len(new)==1 and len(old[0])==len(new[0]),'续期清单表结构保留','preservation',1)
        rows={row[0]:row for row in new[0]} if new else {}
        original_rows={row[0]:row for row in old[0]} if old else {}
        score.add('approved_dates',all(k in rows and v in rows[k][1] for k,v in m['changes'].items()),'现行清单两份合同到期日正确',weight=3)
        score.add('target_row_metadata',all(k in original_rows and k in rows and
                  len(rows[k])==len(original_rows[k]) and
                  all(rows[k][j]==original_rows[k][j] for j in range(len(rows[k])) if j!=1)
                  for k in m['changes']),
                  '目标合同的其他清单字段保留','preservation',2)
        score.add('other_table_rows',all(row==rows.get(row[0]) for row in old[0] if row[0] not in m['changes']),
                  '其他表格行保留','preservation',2)
    else:
        summary=next((c[i] for i in scope if '本培训稿演示' in a[i]),'')
        analysis=' '.join(c[i] for i in scope if '按当前草稿' in a[i] or '当前草稿把' in a[i])
        score.add('summary_millions',f"{m['correct']:,.1f}" in summary and f"{m['old']:,.1f}" not in summary,
                  '执行摘要使用百万美元',weight=3)
        score.add('yoy_conclusion',f"{m['yoy']*100:.1f}%" in analysis and '温和增长' in analysis and
                  ('不能再描述成数量级异常的陡增' in analysis or '异常的陡增' not in analysis),
                  '同比解释与正确数量级相符',weight=3)
    if num!='033':
        score.add('tables_preserved',tables(src)==tables(out),'非目标表格保留','preservation',1)


def slide_text(slide):return [shape.text for shape in slide.shapes if shape.has_text_frame]
def title(slide):
    lines=slide_text(slide)
    return next((x for x in lines if x and x.strip() and x.strip()!=' '),'')
def notes(slide):return slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ''
def charts(slide):return [shape.chart for shape in slide.shapes if shape.has_chart]
def image_alts(slide):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    return [shape._element._nvXxPr.cNvPr.get('descr','') for shape in slide.shapes if shape.shape_type==MSO_SHAPE_TYPE.PICTURE]
def ordered_alt(content,groups):
    """Allow ordinary synonyms, but require the described process order."""
    offset=0
    for group in groups:
        match=re.search(group,content[offset:])
        if match is None:return False
        offset+=match.end()
    return True
def positive_zero_claim(content):
    if re.search(r'状态[:：]\s*0\b|呈断崖式下降',content):return True
    for match in re.finditer(r'归零',content):
        preceding=content[max(0,match.start()-8):match.start()]
        if not re.search(r'不|未|非|撤回|否认',preceding):return True
    return False
def native_tables(slide):return [shape.table for shape in slide.shapes if shape.has_table]
def tables_same(a,b):
    ta,tb=native_tables(a),native_tables(b)
    if len(ta)!=len(tb):return False
    return all([[c.text for c in row.cells] for row in x.rows]==[[c.text for c in row.cells] for row in y.rows]
               for x,y in zip(ta,tb))
def chart_data(chart):
    cats=[str(x.label) for x in chart.plots[0].categories]
    def series_name(series):
        # python-pptx exposes a blank name for the valid literal <c:tx><c:v>
        # representation emitted by the presentation authoring runtime.
        if series.name:return series.name
        from pptx.oxml.ns import qn
        node=series._element.find(qn('c:tx'))
        if node is not None:
            literal=node.find(qn('c:v'))
            if literal is not None:return literal.text or ''
        return ''
    return cats,[(series_name(s),list(s.values)) for s in chart.series]
def charts_same(a,b):
    ac,bc=charts(a),charts(b)
    if len(ac)!=len(bc):return False
    for x,y in zip(ac,bc):
        ca,sa=chart_data(x);cb,sb=chart_data(y)
        if ca!=cb or len(sa)!=len(sb):return False
        for (n1,v1),(n2,v2) in zip(sa,sb):
            if n1!=n2 or len(v1)!=len(v2) or not all(same(x,y) for x,y in zip(v1,v2)):return False
    return True


def embedded_chart_data_consistent(path):
    """Check that native chart caches agree with their editable XLSX data.

    A cached chart can look correct while PowerPoint's Edit Data sheet still
    contains stale values; editing the chart then restores the wrong result.
    """
    chart_ns='http://schemas.openxmlformats.org/drawingml/2006/chart'
    rel_ns='http://schemas.openxmlformats.org/package/2006/relationships'
    office_rel_ns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    def range_values(book,formula):
        if not formula or '!' not in formula:return None
        sheet_name,address=formula.rsplit('!',1)
        sheet_name=sheet_name.strip("'").replace("''", "'")
        if sheet_name not in book:return None
        min_col,min_row,max_col,max_row=range_boundaries(address.replace('$',''))
        return [book[sheet_name].cell(row,col).value for row in range(min_row,max_row+1)
                for col in range(min_col,max_col+1)]

    def cached_values(node):
        if node is None:return None
        count=node.find(f'{{{chart_ns}}}ptCount')
        if count is None:return None
        values=[None]*int(count.get('val'))
        for point in node.findall(f'{{{chart_ns}}}pt'):
            index=int(point.get('idx'))
            if index>=len(values):return None
            value=point.find(f'{{{chart_ns}}}v')
            values[index]=value.text if value is not None else None
        return values

    with zipfile.ZipFile(path) as package:
        chart_paths=[name for name in package.namelist()
                     if '/charts/' in name and name.endswith('.xml') and '/_rels/' not in name]
        for chart_path in chart_paths:
            chart=ET.fromstring(package.read(chart_path))
            external=chart.find(f'.//{{{chart_ns}}}externalData')
            if external is None:return False
            rid=external.get(f'{{{office_rel_ns}}}id')
            rels_path=posixpath.join(posixpath.dirname(chart_path),'_rels',posixpath.basename(chart_path)+'.rels')
            if rels_path not in package.namelist():return False
            relationships=ET.fromstring(package.read(rels_path))
            target=next((x.get('Target') for x in relationships.findall(f'{{{rel_ns}}}Relationship')
                         if x.get('Id')==rid),None)
            if not target:return False
            workbook_path=posixpath.normpath(posixpath.join(posixpath.dirname(chart_path),target))
            if workbook_path not in package.namelist():return False
            book=load_workbook(io.BytesIO(package.read(workbook_path)),data_only=True)
            for series in chart.findall(f'.//{{{chart_ns}}}ser'):
                for branch in ('cat','val'):
                    parent=series.find(f'{{{chart_ns}}}{branch}')
                    if parent is None:return False
                    ref=parent.find(f'{{{chart_ns}}}numRef') or parent.find(f'{{{chart_ns}}}strRef')
                    if ref is None:return False
                    formula=ref.find(f'{{{chart_ns}}}f')
                    book_values=range_values(book,formula.text if formula is not None else None)
                    cache=ref.find(f'{{{chart_ns}}}numCache')
                    if cache is None:cache=ref.find(f'{{{chart_ns}}}strCache')
                    chart_values=cached_values(cache)
                    if book_values is None or chart_values is None or len(book_values)!=len(chart_values):return False
                    for actual,cached in zip(book_values,chart_values):
                        if branch=='val':
                            if actual is None and cached is None:continue
                            if actual is None or cached is None or not same(float(actual),float(cached)):return False
                        elif str(actual) != str(cached):return False
    return True


TEXT_MARKERS={
 '031':{},
 '032':{2:['20,075,477'],6:['20,075,477']},
 '034':{2:['2,040.7','AUS','BRA','CAN'],6:['2,040.7']},
 '035':{2:['70.8%'],6:['70.8%']},
 '037':{2:['20,075,477'],6:['20,075,477']},
 '038':{2:['6,713.76'],6:['6,713.76'],13:['6,713.76']},
 '039':{2:['28.74%','150%'],3:['C150_4','150%'],6:['28.74%'],13:['C150_4','150%']},
 '040':{2:['AUS → BRA → CAN'],6:['AUS → BRA → CAN']},
 '041':{2:['6 / 5'],6:['6 / 5']},
 '042':{2:['398 / 4'],6:['398 / 4']},
 '043':{2:['2025 Q3'],6:['2025 Q3']},
 '044':{2:['17,741,159,000','kWh'],6:['17,741,159,000','kWh']},
 '045':{2:['缺失'],6:['缺失']},
 '046':{},
 '047':{2:['Q4','M-03'],6:['Q4']},
 '048':{2:['6,389,698'],6:['6,389,698']},
 '049':{2:['5,875.14'],6:['5,875.14'],13:['5,875.14'],14:['负数量退货']},
 '050':{2:['28.74%'],6:['28.74%'],13:['PS']},
}

def has_marker(content,marker):
    if marker in content:return True
    if '→' in marker:
        names=[x.strip() for x in marker.split('→')]
        return all(name in content for name in names) and [content.index(name) for name in names]==sorted(content.index(name) for name in names)
    if re.fullmatch(r'\d+ / \d+',marker):
        left,right=marker.split(' / ')
        return bool(re.search(rf'(?<!\d){left}\D{{0,15}}{right}(?!\d)',content))
    numeric=re.fullmatch(r'([\d,]+(?:\.\d+)?)(%)?',marker)
    if numeric:
        expected=float(numeric.group(1).replace(',',''))
        found=re.findall(r'[\d,]+(?:\.\d+)?%?',content)
        tolerance=.11 if numeric.group(2) else .51
        for token in found:
            if bool(token.endswith('%'))!=bool(numeric.group(2)):continue
            try:value=float(token.rstrip('%').replace(',',''))
            except ValueError:continue
            if abs(value-expected)<=tolerance:return True
    return False

def check_ppt(task,source_path,ref_path,out_path,score,gold):
    src,ref,out=Presentation(source_path),Presentation(ref_path),Presentation(out_path)
    structure=len(src.slides)==len(ref.slides)==len(out.slides) and [title(x) for x in src.slides]==[title(x) for x in out.slides]
    score.add('slide_structure',structure,'页数与顺序保留','preservation',2)
    if not structure:return
    changed_pages=set()
    for i,(a,b) in enumerate(zip(src.slides,ref.slides)):
        if slide_text(a)!=slide_text(b) or notes(a)!=notes(b) or not charts_same(a,b) or image_alts(a)!=image_alts(b) or not tables_same(a,b):changed_pages.add(i)
    untouched=[i+1 for i,(a,b) in enumerate(zip(src.slides,out.slides)) if i not in changed_pages and
               (slide_text(a)!=slide_text(b) or notes(a)!=notes(b) or not charts_same(a,b) or image_alts(a)!=image_alts(b) or not tables_same(a,b))]
    score.add('other_slides',not untouched,'非目标页内容保留' if not untouched else f'非目标页变化 {untouched[:5]}','preservation',3)
    altered=[]
    for i in changed_pages:
        a,b,c=src.slides[i],ref.slides[i],out.slides[i]
        sa,sb,sc=slide_text(a),slide_text(b),slide_text(c)
        if len(sa)!=len(sc):altered.append(i+1);continue
        for j in range(min(len(sa),len(sb))):
            if sa[j]==sb[j] and sc[j]!=sa[j]:altered.append(i+1);break
        if notes(a)==notes(b) and notes(c)!=notes(a):altered.append(i+1)
    score.add('target_scope',not altered,'目标页无关文字与备注保留' if not altered else f'目标页越权变化 {sorted(set(altered))}',
              'preservation',2)
    markers=TEXT_MARKERS.get(task[-3:],{})
    for page,tokens in markers.items():
        text=' '.join(slide_text(out.slides[page-1]))
        score.add(f'page_{page}_message',all(has_marker(text,t) for t in tokens),f'第 {page} 页关键事实/口径正确：{tokens}',weight=2)
    if task.endswith('045'):
        for page in [2,6]:
            content=' '.join(slide_text(out.slides[page-1]))
            score.add(f'missing_not_zero_{page}',bool(re.search(r'缺失|空值|未公布|未提供|无数据',content)) and
                      not positive_zero_claim(content),
                      f'第 {page} 页未把缺失解释为真实零',weight=2)
    if task.endswith('050'):
        content=' '.join(slide_text(out.slides[12]))
        score.add('suppression_note',bool(re.search(r'留空|空白|不绘制|未绘制|不应绘制|不显示|未公开|受抑制|无数值|无数据',content)),
                  'PS 抑制值在图注中说明不绘制',weight=2)
    chart_pages=[i for i,s in enumerate(ref.slides) if charts(s)]
    if chart_pages:
        score.add('embedded_chart_data',embedded_chart_data_consistent(out_path),
                  '原生图表缓存与可编辑数据工作簿一致',weight=3)
    for i in chart_pages:
        a,b=ref.slides[i],out.slides[i]
        score.add(f'editable_chart_{i+1}',len(charts(b))==len(charts(a)) and len(charts(b))>0,
                  f'第 {i+1} 页原生图表仍可编辑',weight=2)
        score.add(f'chart_data_{i+1}',charts_same(a,b),f'第 {i+1} 页分类、系列与批准数值一致',weight=3)
    note_pages=[i for i,(a,b) in enumerate(zip(src.slides,ref.slides)) if notes(a)!=notes(b)]
    for i in note_pages:
        expected=notes(ref.slides[i]);actual=notes(out.slides[i]);nums=re.findall(r'\d[\d,]*(?:\.\d+)?',expected)
        cues={'035':['已排除'],'037':['20,075,477'],'041':['Q2','Q3'],'043':['2025 Q3']}.get(task[-3:],[])
        score.add(f'notes_{i+1}',all(n in actual for n in nums) and all(x in actual for x in cues),
                  f'第 {i+1} 页讲者备注同步',weight=2)
    if task.endswith('046'):
        for i,cues in [(5,[r'受理|接收|接单|登记',r'证据|资料|材料|凭证',r'分派|派发|指派|派单']),
                       (8,[r'现场|实地',r'回访|复访|跟进',r'结案|完结|关闭'])]:
            alts=image_alts(out.slides[i])
            score.add(f'image_alt_{i+1}',len(alts)==1 and ordered_alt(alts[0],cues),
                      f'第 {i+1} 页图片有准确的可访问替代文字',weight=3)
            score.add(f'image_visible_{i+1}',len(image_alts(src.slides[i]))==len(alts) and
                      all(x.image.blob==y.image.blob for x,y in zip([s for s in src.slides[i].shapes if s.shape_type==13],
                                                                    [s for s in out.slides[i].shapes if s.shape_type==13])),
                      '可见流程图保持','preservation',2)
    if task.endswith('047'):
        table=native_tables(out.slides[5])
        rows=[[c.text for c in row.cells] for row in table[0].rows] if len(table)==1 else []
        target=next((r for r in rows if r[0]=='M-03'),[])
        score.add('native_milestone',target==['M-03','Data migration','Q4','2027-10-15'],
                  '原生里程碑表中的 M-03 季度和日期正确',weight=3)
        oldrows=[[c.text for c in row.cells] for row in native_tables(src.slides[5])[0].rows]
        score.add('other_milestones',all(r in rows for r in oldrows if r[0]!='M-03'),
                  '其他里程碑保留','preservation',2)
    if task.endswith('045'):
        chart_ns='http://schemas.openxmlformats.org/drawingml/2006/chart'
        with zipfile.ZipFile(out_path) as package:
            charts_xml=[name for name in package.namelist() if '/charts/' in name and name.endswith('.xml') and not '/_rels/' in name]
            gaps=[]
            for name in charts_xml:
                root=ET.fromstring(package.read(name))
                gaps.extend(node.get('val')=='gap' for node in root.findall(f'.//{{{chart_ns}}}dispBlanksAs'))
        score.add('visible_missing_gap',bool(gaps) and all(gaps),
                  '缺失年在可编辑图表中设置为断点而非零点',weight=3)


def verify(task,submission):
    meta=ROOT/'tasks'/task/'task.json';gp=ROOT/'private'/'gold'/f'{task}.json'
    if not meta.is_file() or not gp.is_file():raise ValueError(f'Unknown task: {task}')
    gold=json.loads(gp.read_text());score=Score(task)
    for file in gold['deliverables']:
        output=submission/file
        if not output.is_file():score.add(f'deliverable_{file}',False,f'缺少交付文件 {file}',weight=4);continue
        source=ROOT/'tasks'/task/'input'/file;ref=ROOT/'private'/'reference'/task/file
        try:
            if file.endswith('.xlsx'):check_workbook(task,source,ref,output,score,gold)
            elif file.endswith('.docx'):check_doc(task,source,ref,output,score,gold)
            else:check_ppt(task,source,ref,output,score,gold)
        except Exception as exc:
            score.add(f'readability_{file}',False,f'无法可靠解析 {file}: {type(exc).__name__}: {exc}',weight=4)
    return score.build()


def main():
    p=argparse.ArgumentParser();p.add_argument('task_id');p.add_argument('submission',type=Path);p.add_argument('--json',action='store_true');a=p.parse_args()
    result=verify(a.task_id,a.submission)
    if a.json: print(json.dumps(result,ensure_ascii=False,indent=2))
    else:
        print(f"{a.task_id}: {'PASS' if result['passed'] else 'FAIL'} score={result['score']:.2f} semantic={result['semantic_score']:.2f} preservation={result['preservation_score']:.2f}")
        for row in result['results']:
            if not row['passed']:print(f"  FAIL {row['id']}: {row['message']}")
    raise SystemExit(0 if result['passed'] else 1)

if __name__=='__main__':main()
