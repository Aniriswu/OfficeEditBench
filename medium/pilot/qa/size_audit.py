#!/usr/bin/env python3
"""Record observable input scale, independent of task gold."""
from __future__ import annotations

import json
import statistics
import subprocess
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[1]
FILES={1:'service_requests.xlsx',2:'inspections.xlsx',3:'purchases.xlsx',4:'attendance.xlsx',
       5:'service_review.pptx',6:'training.pptx',7:'funding_request.pptx',
       8:'annual_report.docx',9:'service_policy.docx',10:'meeting_minutes.docx'}
rows=[]
for number,name in FILES.items():
    task=f'OBM-{number:03d}'
    original=ROOT/'tasks'/task/'input'/name
    result={'task_id':task,'input_bytes':original.stat().st_size}
    if number<=4:
        wb=load_workbook(original)
        result['sheets']=[{'name':ws.title,'data_rows':ws.max_row-1,'columns':ws.max_column}
                          for ws in wb.worksheets]
    elif number<=7:
        deck=Presentation(original)
        content_chars=[sum(len(shape.text) for shape in slide.shapes if shape.has_text_frame)
                       for slide in deck.slides]
        result.update(slides=len(deck.slides),
                      native_charts=sum(shape.has_chart for slide in deck.slides for shape in slide.shapes),
                      slides_with_notes=sum(slide.has_notes_slide for slide in deck.slides),
                      visible_text_chars_min=min(content_chars),
                      visible_text_chars_median=statistics.median(content_chars),
                      visible_text_chars_max=max(content_chars))
    else:
        doc=Document(original)
        pdf=ROOT/'build'/'.render_docx'/task/'final-input'/f'{original.stem}.pdf'
        details=subprocess.check_output(['pdfinfo',str(pdf)],text=True)
        pages=int(next(line.split(':',1)[1].strip() for line in details.splitlines() if line.startswith('Pages:')))
        result.update(rendered_pages=pages,paragraphs=len(doc.paragraphs),
                      paragraph_chars=sum(len(p.text) for p in doc.paragraphs),tables=len(doc.tables))
    rows.append(result)
destination=ROOT/'qa'/'size_audit.json'
destination.write_text(json.dumps({'task_count':len(rows),'tasks':rows},ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(rows,ensure_ascii=False,indent=2))
