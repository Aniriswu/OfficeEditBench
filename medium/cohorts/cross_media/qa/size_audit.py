#!/usr/bin/env python3
"""Measure actual input scope, including rendered document page counts."""
from __future__ import annotations
import json
import statistics
import subprocess
from pathlib import Path
from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[1]
rows=[]
for n in range(31,51):
    task=f'OBM-{n:03d}'
    result={'task_id':task,'inputs':[]}
    for file in sorted((ROOT/'tasks'/task/'input').iterdir()):
        if file.suffix not in {'.xlsx','.pptx','.docx'}:continue
        entry={'file':file.name,'bytes':file.stat().st_size}
        if file.suffix=='.xlsx':
            # Some workbooks omit optional worksheet dimension metadata;
            # normal mode computes the actual extent from the cell records.
            book=load_workbook(file,read_only=False)
            entry['sheets']=[{'name':s.title,'rows':s.max_row-1,'columns':s.max_column} for s in book.worksheets]
            book.close()
        elif file.suffix=='.pptx':
            deck=Presentation(file);densities=[sum(len(shape.text) for shape in slide.shapes if shape.has_text_frame) for slide in deck.slides]
            entry.update(slides=len(deck.slides),native_charts=sum(shape.has_chart for slide in deck.slides for shape in slide.shapes),
                         native_tables=sum(shape.has_table for slide in deck.slides for shape in slide.shapes),
                         pictures=sum(shape.shape_type==13 for slide in deck.slides for shape in slide.shapes),
                         slides_with_notes=sum(slide.has_notes_slide for slide in deck.slides),
                         text_chars_min=min(densities),text_chars_median=statistics.median(densities),text_chars_max=max(densities))
        else:
            doc=Document(file);pdf=ROOT/'build'/'.visual'/'docx'/task/'input'/f'{file.stem}.pdf'
            pages=None
            if pdf.exists():
                details=subprocess.check_output(['pdfinfo',str(pdf)],text=True)
                pages=int(next(x.split(':',1)[1].strip() for x in details.splitlines() if x.startswith('Pages:')))
            entry.update(rendered_pages=pages,paragraphs=len(doc.paragraphs),paragraph_chars=sum(len(p.text) for p in doc.paragraphs),tables=len(doc.tables))
        result['inputs'].append(entry)
    rows.append(result)
report={'task_count':len(rows),'tasks':rows}
(ROOT/'qa'/'size_audit.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
for row in rows:print(row['task_id'],[(x['file'],x.get('slides',x.get('rendered_pages',x.get('sheets')))) for x in row['inputs']])
