#!/usr/bin/env python3
"""Score a medium-pilot submission without exposing the reference file to the agent."""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

ROOT = Path(__file__).resolve().parent


def _value(value):
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value


class Score:
    def __init__(self, task_id: str):
        self.task_id = task_id
        self.results: list[dict] = []
        self.warnings: list[str] = []

    def add(self, check_id: str, passed: bool, message: str, category: str = 'semantic', weight: int = 1):
        self.results.append({'id': check_id, 'passed': bool(passed), 'category': category,
                             'weight': weight, 'message': message})

    def build(self):
        def part(category):
            items = [r for r in self.results if r['category'] == category]
            total = sum(r['weight'] for r in items)
            return round(sum(r['weight'] for r in items if r['passed']) / total, 4) if total else 1.0
        semantic = part('semantic')
        preservation = part('preservation')
        score = round(0.75 * semantic + 0.25 * preservation, 4)
        return {'task_id': self.task_id, 'passed': all(r['passed'] for r in self.results),
                'score': score, 'semantic_score': semantic, 'preservation_score': preservation,
                'results': self.results, 'warnings': self.warnings}


def _same(a, b):
    if isinstance(a, (date, datetime)) and isinstance(b, (date, datetime)):
        return a.date() == b.date() if isinstance(a, datetime) and isinstance(b, datetime) else _value(a) == _value(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-9)
    return a == b


def _source_linked_formula(cell):
    if cell.data_type != 'f' or not isinstance(cell.value, str):
        return False
    formula = re.sub(r'"(?:[^"]|"")*"', '', cell.value.upper())
    return bool(re.search(r'(?<![A-Z0-9_.])\$?[A-Z]{1,3}\$?\d+\b', formula))


def xlsx_preservation(source, output, allowed: set[tuple[str, int, int]], score: Score,
                      allowed_formats: set[tuple[str, int, int]] | None = None):
    allowed_formats = allowed_formats or set()
    names_ok = source.sheetnames == output.sheetnames
    score.add('workbook_sheets', names_ok, '工作表名称和顺序保留' if names_ok else '工作表名称或顺序改变', 'preservation', 2)
    if not names_ok:
        return
    changed = []
    for name in source.sheetnames:
        old, new = source[name], output[name]
        if (old.freeze_panes != new.freeze_panes or
                set(map(str, old.merged_cells.ranges)) != set(map(str, new.merged_cells.ranges))):
            changed.append(f'{name}: panes/merges')
        if (old.max_row, old.max_column) != (new.max_row, new.max_column):
            changed.append(f'{name}: dimensions')
            continue
        for row in old:
            for cell in row:
                after = new.cell(cell.row, cell.column)
                if (name, cell.row, cell.column) not in allowed_formats and cell.number_format != after.number_format:
                    changed.append(f'{name}!{cell.coordinate}: number format')
                    if len(changed) >= 8:
                        break
                if (name, cell.row, cell.column) in allowed:
                    continue
                if not _same(cell.value, after.value):
                    changed.append(f'{name}!{cell.coordinate}')
                    if len(changed) >= 8:
                        break
            if len(changed) >= 8:
                break
        if len(changed) >= 8:
            break
    score.add('untouched_cells', not changed,
              '非目标单元格内容、数字格式和工作表结构保留' if not changed else f'非目标内容变化：{", ".join(changed)}',
              'preservation', 3)


def _soffice_path():
    explicit = os.environ.get('OFFICEEDITBENCH_SOFFICE')
    if explicit:
        resolved = explicit if Path(explicit).is_file() else shutil.which(explicit)
        if resolved:
            return resolved
    return shutil.which('soffice') or shutil.which('libreoffice')


def recalc(path: Path, score: Score, mutate=None):
    soffice = _soffice_path()
    if not soffice:
        score.add('recalculation_available',False,
                  '未找到 LibreOffice，无法可靠验证公式重算',weight=1)
        score.warnings.append('LibreOffice unavailable; saved formula caches are not accepted as a complete verification')
        return load_workbook(path, data_only=True)
    with tempfile.TemporaryDirectory(prefix='obm-recalc-') as tmp:
        base = Path(tmp)
        source = base / 'source' / path.name
        outdir = base / 'out'
        profile = base / 'profile'
        source.parent.mkdir()
        outdir.mkdir()
        shutil.copy2(path, source)
        if mutate:
            wb = load_workbook(source)
            mutate(wb)
            wb.save(source)
        command = [soffice, '--headless', f'-env:UserInstallation={profile.as_uri()}',
                   '--convert-to', 'xlsx', '--outdir', str(outdir), str(source)]
        try:
            p = subprocess.run(command, capture_output=True, text=True, timeout=50)
            dest = outdir / source.name
            if p.returncode == 0 and dest.exists():
                return load_workbook(dest, data_only=True)
            score.add('recalculation_available',False,
                      'LibreOffice 重算失败，无法可靠验证公式结果',weight=1)
            score.warnings.append(f'LibreOffice recalc failed; using saved caches: {p.stderr[:120]}')
        except (OSError, subprocess.TimeoutExpired) as exc:
            score.add('recalculation_available',False,
                      'LibreOffice 重算失败，无法可靠验证公式结果',weight=1)
            score.warnings.append(f'LibreOffice recalc unavailable; using saved caches: {exc}')
    return load_workbook(path, data_only=True)


def excel_001(gold, source, output, path, score):
    allowed = {(gold['sheet'], r, 2) for r in range(gold['first_row'], gold['last_row'] + 1)}
    xlsx_preservation(source, output, allowed, score, allowed_formats=allowed)
    start = date.fromisoformat(gold['first_date'])
    values_ok, formats_ok = [], []
    for r in range(gold['first_row'], gold['last_row'] + 1):
        cell = output[gold['sheet']].cell(r, 2)
        expected = start + timedelta(days=r - gold['first_row'])
        actual = cell.value.date() if isinstance(cell.value, datetime) else cell.value
        values_ok.append(isinstance(actual, date) and actual == expected)
        formats_ok.append(cell.number_format.lower() == gold['number_format'])
    score.add('typed_dates', all(values_ok), f'{sum(values_ok)}/{len(values_ok)} 个日期为正确的 Excel 日期', weight=3)
    score.add('date_format', all(formats_ok), f'{sum(formats_ok)}/{len(formats_ok)} 个日期显示格式正确')


def _expected_status(row, report_date):
    due, completed = row[3], row[4]
    if completed is not None:
        return 'Closed on time' if completed <= due else 'Closed late'
    return 'Overdue' if due < report_date else 'Open'


def excel_002(gold, source, output, path, score):
    allowed = {('Inspections', r, 7) for r in range(2, 602)}
    xlsx_preservation(source, output, allowed, score)
    formula_ok = all(_source_linked_formula(output['Inspections'].cell(r, 7)) for r in range(2, 602))
    score.add('status_formulas', formula_ok, f'{sum(_source_linked_formula(output["Inspections"].cell(r,7)) for r in range(2,602))}/600 行为引用工作簿数据的公式', weight=2)
    if not formula_ok:
        return
    calculated = recalc(path, score)
    report = source['Settings']['B2'].value
    expected = [_expected_status([source['Inspections'].cell(r, c).value for c in range(1, 10)], report) for r in range(2, 602)]
    actual = [calculated['Inspections'].cell(r, 7).value for r in range(2, 602)]
    matches = sum(a == b for a, b in zip(actual, expected))
    score.add('status_results', matches == 600, f'{matches}/600 行状态计算正确', weight=3)
    counts = {status: expected.count(status) for status in gold['statuses']}
    summary = calculated['Summary']
    got = {summary.cell(r,1).value: summary.cell(r,2).value for r in range(2,6)}
    score.add('summary_counts', all(got.get(k) == v for k,v in counts.items()), f'状态汇总 {got}', weight=2)
    if _soffice_path() and matches == 600:
        def mutate(wb):
            wb['Inspections']['E2'] = None
            wb['Inspections']['D2'] = date(2026, 10, 15)
        changed = recalc(path, score, mutate)
        score.add('status_dynamic', changed['Inspections']['G2'].value == 'Open',
                  '修改日期后状态公式仍随之更新', weight=2)


def excel_003(gold, source, output, path, score):
    allowed = {('Rates', 2, 2), ('Summary', 4, 2)}
    xlsx_preservation(source, output, allowed, score)
    rate = output['Rates']['B2'].value
    score.add('approved_rate', isinstance(rate,(int,float)) and math.isclose(rate,gold['rate'],abs_tol=1e-9),
              f'常规税率为 {_value(rate)}', weight=3)
    note = str(output['Summary']['B4'].value or '')
    score.add('summary_note', '6%' in note and '例外' in note and '7%' not in note,
              '税率说明同步且说明例外')
    formula_ok = all(output['Purchases'].cell(r,6).data_type == 'f' and
                     output['Purchases'].cell(r,7).data_type == 'f' and
                     output['Purchases'].cell(r,8).data_type == 'f' for r in range(2,702))
    score.add('formula_chain', formula_ok, '明细税率、税额和总额保持公式', weight=2)
    calculated = recalc(path, score)
    invoice_ids = {output['Purchases'].cell(r,1).value:r for r in range(2,702)}
    valid = True
    for inv in gold['exception_ids']:
        row = invoice_ids.get(inv)
        if not row or not math.isclose(calculated['Purchases'].cell(row,6).value or -1,
                                      gold['exception_rate'],abs_tol=1e-9):
            valid = False
    ordinary = next(r for r in range(2,702) if output['Purchases'].cell(r,1).value not in gold['exception_ids'])
    valid = valid and math.isclose(calculated['Purchases'].cell(ordinary,6).value or -1,gold['rate'],abs_tol=1e-9)
    score.add('exceptions_and_regular', valid, '批准例外税率与常规税率均正确', weight=2)


def excel_004(gold, source, output, path, score):
    allowed = {('MonthlySummary', r, c) for r in range(2,50) for c in (3,4,5)}
    rate_formats = {('MonthlySummary', r, 5) for r in range(2,50)}
    xlsx_preservation(source, output, allowed, score, allowed_formats=rate_formats)
    formulas = [output['MonthlySummary'].cell(r,c) for r in range(2,50) for c in (3,4,5)]
    formula_ok = all(_source_linked_formula(c) for c in formulas)
    score.add('summary_formulas', formula_ok, f'{sum(_source_linked_formula(c) for c in formulas)}/144 个汇总格为引用明细的公式', weight=2)
    if not formula_ok:
        return
    counts = {}
    for r in range(2,502):
        sh=source['Attendance']
        key=(sh.cell(r,2).value,sh.cell(r,3).value)
        n,a=counts.get(key,(0,0))
        counts[key]=(n+1,a+(sh.cell(r,6).value or 0))
    calculated = recalc(path, score)
    mismatches=[]
    for r in range(2,50):
        src=output['MonthlySummary']
        key=(src.cell(r,1).value,src.cell(r,2).value)
        count,attended=counts.get(key,(0,0))
        actual=[calculated['MonthlySummary'].cell(r,c).value for c in (3,4,5)]
        expected_rate=attended/count if count else None
        if actual[0] != count or actual[1] != attended or (expected_rate is None and actual[2] not in (None,'')) or (expected_rate is not None and not isinstance(actual[2],(int,float))) or (expected_rate is not None and not math.isclose(actual[2],expected_rate,abs_tol=1e-9)):
            mismatches.append(r)
    score.add('monthly_results', not mismatches, f'{48-len(mismatches)}/48 个站点月份结果正确', weight=3)
    if _soffice_path() and not mismatches:
        first=source['Attendance']['F2'].value
        def mutate(wb):
            wb['Attendance']['F2'] = 1-first
        updated=recalc(path,score,mutate)
        row=next(r for r in range(2,50) if
                 output['MonthlySummary'].cell(r,1).value==source['Attendance']['B2'].value and
                 output['MonthlySummary'].cell(r,2).value==source['Attendance']['C2'].value)
        new=updated['MonthlySummary'].cell(row,4).value
        old=calculated['MonthlySummary'].cell(row,4).value
        score.add('monthly_dynamic', new==old+(1 if first==0 else -1),
                  '更正出勤明细后汇总公式更新', weight=2)


def ppt_title(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text.strip():
            return shape.text.strip()
    return ''


def ppt_text(slide):
    return [shape.text for shape in slide.shapes if shape.has_text_frame and shape.text.strip()]


def ppt_notes(slide):
    return slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ''


def ppt_preservation(source, output, allowed: set[str], score, reorder=False):
    old_titles=[ppt_title(s) for s in source.slides]
    new_titles=[ppt_title(s) for s in output.slides]
    if reorder:
        structure=sorted(old_titles)==sorted(new_titles)
    else:
        structure=old_titles==new_titles
    score.add('slide_structure', structure, '幻灯片集合和页数保留' if structure else '幻灯片缺失、重命名或意外换序', 'preservation', 2)
    if not structure:
        return
    old={ppt_title(s):s for s in source.slides}
    new={ppt_title(s):s for s in output.slides}
    changed=[]
    for title in old:
        if title in allowed:
            continue
        a,b=ppt_text(old[title]),ppt_text(new[title])
        # Page-number text boxes can change legitimately when slides move.
        if reorder:
            a=[t for t in a if not re.fullmatch(r'\d+ / \d+',t.strip())]
            b=[t for t in b if not re.fullmatch(r'\d+ / \d+',t.strip())]
        if a != b:
            changed.append(title)
    score.add('untouched_slides',not changed,'未涉及页面文字保留' if not changed else f'非目标页文字变化：{changed[:4]}','preservation',3)
    notes_ok=all(ppt_notes(old[t])==ppt_notes(new[t]) for t in old)
    score.add('speaker_notes',notes_ok,'备注仍与原内容页关联' if notes_ok else '讲者备注丢失或跟错内容页','preservation',2)


def ppt_005(gold, source, output, score):
    ppt_preservation(source,output,{gold['metric_slide'],gold['chart_slide']},score)
    slides={ppt_title(s):s for s in output.slides}
    originals={ppt_title(s):s for s in source.slides}
    metric='\n'.join(ppt_text(slides[gold['metric_slide']]))
    score.add('metric_text','38 小时' in metric and '42 小时' not in metric,
              '关键服务指标页同步为 38 小时',weight=3)
    expected_text=[x.replace('42 小时','38 小时') for x in ppt_text(originals[gold['metric_slide']])]
    local_ok=ppt_text(slides[gold['metric_slide']])==expected_text and ppt_text(slides[gold['chart_slide']])==ppt_text(originals[gold['chart_slide']])
    score.add('target_slide_scope',local_ok,'目标页除指定指标外的文字保留','preservation',2)
    charts=[shape.chart for shape in slides[gold['chart_slide']].shapes if shape.has_chart]
    chart_ok=False
    other_points=False
    if len(charts)==1 and charts[0].series:
        cats=[x.label for x in charts[0].plots[0].categories]
        vals=list(charts[0].series[0].values)
        chart_ok=gold['category'] in cats and math.isclose(vals[cats.index(gold['category'])],gold['approved_value'],abs_tol=1e-9)
        other_points=cats==['Q1','Q2','Q3'] and len(vals)==3 and vals[0]==47 and vals[1]==44
    score.add('native_chart',len(charts)==1 and chart_ok,'第三季度数据点在可编辑原生图表中为 38',weight=3)
    score.add('other_chart_data',other_points,'其他季度图表数据保留','preservation',2)


def ppt_006(gold,source,output,score):
    ppt_preservation(source,output,{gold['agenda_slide']},score,reorder=True)
    titles=[ppt_title(s) for s in output.slides]
    expected=[ppt_title(s) for s in source.slides]
    a,b=expected.index(gold['first']),expected.index(gold['second'])
    expected[a],expected[b]=expected[b],expected[a]
    score.add('process_order',titles==expected and titles.index(gold['before'])+1==titles.index(gold['first']),
              'Follow-up 位于 On-site work 与 Resolution 之间',weight=3)
    slides={ppt_title(s):s for s in output.slides}
    agenda=' '.join(ppt_text(slides[gold['agenda_slide']]))
    ordered=agenda.find('On-site work')<agenda.find('Follow-up')<agenda.find('Resolution')
    score.add('agenda_order',ordered,'Agenda 顺序同步',weight=2)
    page_labels=[]
    for index,slide in enumerate(output.slides,1):
        labels=[text.strip() for text in ppt_text(slide) if re.fullmatch(r'\d+ / \d+',text.strip())]
        page_labels.append(labels==[f'{index} / {len(output.slides)}'])
    score.add('visible_page_numbers',all(page_labels),
              f'{sum(page_labels)}/{len(page_labels)} 页右下角页码与新顺序一致',weight=1)


def ppt_007(gold,source,output,score):
    ppt_preservation(source,output,set(gold['target_slides']),score)
    slides={ppt_title(s):s for s in output.slides}
    originals={ppt_title(s):s for s in source.slides}
    changed=[]
    for title in gold['target_slides']:
        content=' '.join(ppt_text(slides[title]))
        if gold['approved_version'] not in content or gold['old_version'] in content:
            changed.append(title)
    score.add('active_versions',not changed,'四处现行版本号均改为 2026.9' if not changed else f'未正确更新：{changed}',weight=3)
    scoped=all(ppt_text(slides[t])==[x.replace(gold['old_version'],gold['approved_version']) for x in ppt_text(originals[t])]
               for t in gold['target_slides'])
    score.add('target_slide_scope',scoped,'目标页除版本号外的文字保留','preservation',2)
    history=' '.join(ppt_text(slides[gold['history_slide']]))
    score.add('history_version',gold['old_version'] in history,'历史比较仍保留旧版号','preservation',2)


def doc_paragraphs(doc):
    return [p.text for p in doc.paragraphs]


def doc_tables(doc):
    return [[[c.text for c in row.cells] for row in table.rows] for table in doc.tables]


def doc_008(gold,source,output,score):
    old,new=doc_paragraphs(source),doc_paragraphs(output)
    score.add('paragraph_structure',len(old)==len(new),'段落数量保留','preservation',1)
    summary_index=next((i for i,t in enumerate(old) if '本年度项目共完成' in t),None)
    if summary_index is None or summary_index>=len(new):
        score.add('summary_count',False,'找不到执行摘要完成量',weight=3)
        return
    wanted=old[summary_index].replace(gold['summary_old'],gold['summary_new'])
    score.add('summary_count',new[summary_index]==wanted,'执行摘要人次正确，句义保留',weight=3)
    other_ok=len(old)==len(new) and all(a==b for i,(a,b) in enumerate(zip(old,new)) if i!=summary_index)
    score.add('untouched_paragraphs',other_ok,'非目标段落保留' if other_ok else '非目标段落被改写','preservation',3)
    src,got=doc_tables(source),doc_tables(output)
    structure=len(src)==len(got)==1 and len(src[0])==len(got[0]) and all(len(a)==len(b) for a,b in zip(src[0],got[0]))
    score.add('table_structure',structure,'年度统计表结构保留','preservation',1)
    if not structure:
        return
    q4=next((row for row in got[0] if row[0]=='第四季度'),None)
    total=next((row for row in got[0] if row[0]=='年度合计'),None)
    score.add('quarter_count',q4 is not None and q4[1]==gold['q4_new'],'第四季度为 317 人次',weight=2)
    score.add('annual_total',total is not None and total[1]==gold['summary_new'],'年度合计为 1,204 人次',weight=2)
    old_rows={row[0]:row for row in src[0]}
    unchanged=all(row==old_rows.get(row[0]) for row in got[0] if row[0] not in ('第四季度','年度合计'))
    score.add('other_table_rows',unchanged,'其他统计表行保留','preservation',2)


def _sections(doc):
    result={}
    heading=''
    for p in doc.paragraphs:
        if p.style.name.startswith('Heading'):
            heading=p.text
            result.setdefault(heading,[])
        elif heading:
            result[heading].append(p.text)
    return result


def doc_009(gold,source,output,score):
    old,new=_sections(source),_sections(output)
    score.add('section_structure',list(old)==list(new),'章节标题和顺序保留','preservation',2)
    for heading in gold['active_headings']:
        text=' '.join(new.get(heading,[]))
        ok=gold['new_email'] in text and gold['new_phone'] in text and gold['old_email'] not in text and gold['old_phone'] not in text
        score.add('active_'+heading,ok,f'{heading} 使用批准的新邮箱和电话',weight=2)
    scoped=all(new.get(h)==[p.replace(gold['old_email'],gold['new_email']).replace(gold['old_phone'],gold['new_phone']) for p in old.get(h,[])]
               for h in gold['active_headings'])
    score.add('active_section_scope',scoped,'现行章节除联系方式外的文字保留','preservation',2)
    archive=gold['archive_heading']
    archive_ok=new.get(archive)==old.get(archive)
    score.add('historical_appendix',archive_ok,'2025 年历史附录原文保留','preservation',3)
    untouched=[h for h in old if h not in gold['active_headings']]
    other_ok=all(old[h]==new.get(h) for h in untouched)
    score.add('other_sections',other_ok,'未涉及章节保留','preservation',2)


def doc_010(gold,source,output,score):
    score.add('paragraphs_preserved',doc_paragraphs(source)==doc_paragraphs(output),
              '原正文和附录保留','preservation',3)
    old,new=doc_tables(source),doc_tables(output)
    structure=len(old)==len(new)==1 and len(new[0])==len(old[0])+1
    score.add('action_table_structure',structure,'行动项写入原决议表且新增一行',weight=2)
    if not structure:
        return
    score.add('old_actions',old[0]==new[0][:-1],'原八项决议和表头保留','preservation',3)
    final=new[0][-1]
    score.add('new_action',final==[gold['new_id'],gold['content'],gold['owner'],gold['due']],
              'ACT-09 的编号、内容、责任人和期限正确',weight=3)
    ids=[row[0] for row in new[0][1:]]
    score.add('continuous_ids',ids==[f'ACT-{i:02d}' for i in range(1,10)],'行动项编号连续',weight=2)


def verify(task_id: str, submission: Path):
    task_dir=ROOT/'tasks'/task_id
    gold_path=ROOT/'private'/'gold'/f'{task_id}.json'
    if not task_dir.is_dir() or not gold_path.is_file():
        raise ValueError(f'Unknown task: {task_id}')
    gold=json.loads(gold_path.read_text(encoding='utf-8'))
    path=submission/gold['file']
    score=Score(task_id)
    if not path.is_file():
        score.add('deliverable',False,f'缺少交付文件 {gold["file"]}',weight=4)
        return score.build()
    source_path=task_dir/'input'/gold['file']
    try:
        if gold['type'].startswith('xlsx'):
            source=load_workbook(source_path)
            output=load_workbook(path)
            {'OBM-001':excel_001,'OBM-002':excel_002,'OBM-003':excel_003,'OBM-004':excel_004}[task_id](gold,source,output,path,score)
        elif gold['type'].startswith('ppt'):
            source=Presentation(source_path)
            output=Presentation(path)
            {'OBM-005':ppt_005,'OBM-006':ppt_006,'OBM-007':ppt_007}[task_id](gold,source,output,score)
        elif gold['type'].startswith('doc'):
            source=Document(source_path)
            output=Document(path)
            {'OBM-008':doc_008,'OBM-009':doc_009,'OBM-010':doc_010}[task_id](gold,source,output,score)
    except Exception as exc:
        score.add('readability',False,f'无法可靠读取或评分交付文件：{type(exc).__name__}: {exc}',weight=4)
    return score.build()


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('task_id')
    parser.add_argument('submission',type=Path)
    parser.add_argument('--json',action='store_true')
    args=parser.parse_args()
    result=verify(args.task_id,args.submission)
    if args.json:
        print(json.dumps(result,ensure_ascii=False,indent=2))
    else:
        print(f"{args.task_id}: {'PASS' if result['passed'] else 'FAIL'}  score={result['score']:.3f}  semantic={result['semantic_score']:.3f}  preservation={result['preservation_score']:.3f}")
        for check in result['results']:
            if not check['passed']:
                print(f"  FAIL {check['id']}: {check['message']}")
    raise SystemExit(0 if result['passed'] else 1)


if __name__=='__main__':
    main()
