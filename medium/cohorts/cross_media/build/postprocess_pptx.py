#!/usr/bin/env python3
"""Repair two OOXML export gaps: image alt and genuinely blank chart cells."""
from __future__ import annotations

import io
import os
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
P='http://schemas.openxmlformats.org/presentationml/2006/main'
C='http://schemas.openxmlformats.org/drawingml/2006/chart'


def blank_chart(xml: bytes, missing_indexes: set[int], *, gap: bool = False) -> bytes:
    document=ET.fromstring(xml)
    value_cache=document.find(f'.//{{{C}}}ser/{{{C}}}val/{{{C}}}numRef/{{{C}}}numCache')
    if value_cache is None:raise ValueError('numeric chart cache missing')
    for point in list(value_cache):
        if point.tag==f'{{{C}}}pt' and int(point.get('idx','-1')) in missing_indexes:
            value_cache.remove(point)
    if gap:
        chart=document.find(f'{{{C}}}chart')
        if chart is None:raise ValueError('chart element missing')
        display=chart.find(f'{{{C}}}dispBlanksAs')
        if display is None:display=ET.SubElement(chart,f'{{{C}}}dispBlanksAs')
        display.set('val','gap')
    return ET.tostring(document,encoding='utf-8',xml_declaration=True)


def blank_workbook(data: bytes, indexes: set[int]) -> bytes:
    workbook=load_workbook(io.BytesIO(data))
    sheet=workbook.active
    for index in indexes:sheet.cell(index+2,2).value=None
    output=io.BytesIO();workbook.save(output)
    return output.getvalue()


def alt_on_slide(xml: bytes, description: str) -> bytes:
    document=ET.fromstring(xml)
    images=document.findall(f'.//{{{P}}}pic/{{{P}}}nvPicPr/{{{P}}}cNvPr')
    if len(images)!=1:raise ValueError(f'expected exactly one image, got {len(images)}')
    images[0].set('descr',description)
    return ET.tostring(document,encoding='utf-8',xml_declaration=True)


def rewrite(file: Path, mutations: dict[str,bytes]):
    with tempfile.NamedTemporaryFile(prefix='obm-ppt-patch-',suffix='.pptx',dir=file.parent,delete=False) as tmp:
        temporary=Path(tmp.name)
    try:
        with zipfile.ZipFile(file) as source, zipfile.ZipFile(temporary,'w') as target:
            for item in source.infolist():
                target.writestr(item,mutations.get(item.filename,source.read(item.filename)))
        with zipfile.ZipFile(temporary) as check:
            if check.testzip() is not None:raise ValueError('OOXML ZIP check failed')
        os.replace(temporary,file)
    finally:
        temporary.unlink(missing_ok=True)


def chart_repair(task: str,file_name: str,chart_num: int,missing: set[int],*,gap=False):
    file=ROOT/'private'/'reference'/task/file_name
    chart=f'ppt/slides/charts/chart{chart_num}.xml'
    embedded=f'ppt/embeddings/chart-data-snapshot-{chart_num:03d}.xlsx'
    with zipfile.ZipFile(file) as original:
        changes={chart:blank_chart(original.read(chart),missing,gap=gap),
                 embedded:blank_workbook(original.read(embedded),missing)}
    rewrite(file,changes)
    print(f'{task}: blanked chart indexes {sorted(missing)} in cache and editable data workbook')


chart_repair('OBM-045','missing_year_trend.pptx',1,{4,5},gap=True)
chart_repair('OBM-050','institution_brief.pptx',2,{1})

file=ROOT/'private'/'reference'/'OBM-046'/'training_accessible.pptx'
descriptions={
    'ppt/slides/slide6.xml':'流程图：受理工单后核对证据，再分派责任组。',
    'ppt/slides/slide9.xml':'流程图：现场处理后回访请求人，确认结果再结案。',
}
with zipfile.ZipFile(file) as original:
    changes={name:alt_on_slide(original.read(name),description)
             for name,description in descriptions.items()}
rewrite(file,changes)
print('OBM-046: set two PowerPoint image descriptions for screen readers')
