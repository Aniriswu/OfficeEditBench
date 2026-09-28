#!/usr/bin/env python3
"""Surgical OOXML patch helpers used to materialize reference outputs."""

from __future__ import annotations

import os
import re
import zipfile
from copy import deepcopy
from pathlib import Path, PurePosixPath
from xml.sax.saxutils import escape

from lxml import etree


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKGREL = "http://schemas.openxmlformats.org/package/2006/relationships"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"p":P,"a":A,"c":C,"r":NS_DOCREL,"w":W}


def _rewrite_zip(path: Path, replacements: dict[str, bytes]) -> None:
    tmp = path.with_suffix(path.suffix + ".patching")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
        for info in zin.infolist():
            data = replacements.get(info.filename)
            if data is None:
                data = zin.read(info.filename)
            zout.writestr(info, data)
    os.replace(tmp, path)


def _xlsx_sheet_paths(zf: zipfile.ZipFile) -> dict[str,str]:
    wb=etree.fromstring(zf.read("xl/workbook.xml")); rels=etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    relmap={r.get("Id"):r.get("Target") for r in rels.xpath("//*[local-name()='Relationship']")}
    out={}
    for sh in wb.xpath("//*[local-name()='sheet']"):
        rid=sh.get(f"{{{NS_DOCREL}}}id"); target=relmap[rid].lstrip("/")
        out[sh.get("name")]=target if target.startswith("xl/") else "xl/"+target
    return out


def _xlsx_cell_xml(ref: str, value=None, formula: str|None=None, prefix: str="", style: str|None=None) -> str:
    style_attr=f' s="{style}"' if style else ""
    if formula is not None:
        f=formula[1:] if formula.startswith("=") else formula
        return f'<{prefix}c r="{ref}"{style_attr}><{prefix}f>{escape(f)}</{prefix}f></{prefix}c>'
    if isinstance(value,bool):
        return f'<{prefix}c r="{ref}"{style_attr} t="b"><{prefix}v>{1 if value else 0}</{prefix}v></{prefix}c>'
    if isinstance(value,(int,float)):
        return f'<{prefix}c r="{ref}"{style_attr}><{prefix}v>{value}</{prefix}v></{prefix}c>'
    text="" if value is None else str(value)
    return f'<{prefix}c r="{ref}"{style_attr} t="inlineStr"><{prefix}is><{prefix}t>{escape(text)}</{prefix}t></{prefix}is></{prefix}c>'


def _patch_xlsx_cell(xml: str, op: dict) -> str:
    ref=op["cell"]
    pattern=re.compile(rf'<(?P<prefix>[A-Za-z_][\w.-]*:)?c\b(?P<attrs>[^>]*\br="{re.escape(ref)}"[^>]*)>.*?</(?P=prefix)c>',re.S)
    match=pattern.search(xml)
    prefix=(match.group("prefix") or "") if match else ("x:" if "<x:worksheet" in xml else "")
    style=None
    if match:
        sm=re.search(r'\bs="(\d+)"',match.group("attrs")); style=sm.group(1) if sm else None
    replacement=_xlsx_cell_xml(ref,value=op.get("value"),formula=op.get("formula"),prefix=prefix,style=style)
    if match:
        return xml[:match.start()]+replacement+xml[match.end():]
    row_num=re.search(r"\d+",ref).group(0)
    rowpat=re.compile(rf'(<(?:[A-Za-z_][\w.-]*:)?row\b[^>]*\br="{row_num}"[^>]*>)(.*?)(</(?:[A-Za-z_][\w.-]*:)?row>)',re.S)
    rm=rowpat.search(xml)
    if not rm: raise ValueError(f"Row {row_num} not found for cell {ref}")
    return xml[:rm.start(2)]+rm.group(2)+replacement+xml[rm.end(2):]


def _append_xlsx_log_row(xml: str, ops: list[dict]) -> str:
    """Append one auditable record without overwriting historical log rows."""
    row_matches=list(re.finditer(r'<(?P<prefix>[A-Za-z_][\w.-]*:)?row\b(?P<attrs>[^>]*)\br="(?P<row>\d+)"[^>]*>(?P<body>.*?)</(?P=prefix)row>',xml,re.S))
    if not row_matches: raise ValueError("No rows found in log worksheet")
    last=max(row_matches,key=lambda m:int(m.group("row"))); next_row=int(last.group("row"))+1
    prefix=last.group("prefix") or ("x:" if "<x:worksheet" in xml else "")
    styles={}
    for cm in re.finditer(r'<(?:[A-Za-z_][\w.-]*:)?c\b(?P<attrs>[^>]*\br="(?P<col>[A-Z]+)\d+"[^>]*)>',last.group("body")):
        sm=re.search(r'\bs="(\d+)"',cm.group("attrs")); styles[cm.group("col")]=sm.group(1) if sm else None
    key_prefix=ops[0].get("key_prefix","CHG")
    values={"A":f"{key_prefix}-{next_row-1:04d}"}
    for op in ops: values[op["column"]]=op["value"]
    cells="".join(_xlsx_cell_xml(f"{col}{next_row}",value=value,prefix=prefix,style=styles.get(col)) for col,value in sorted(values.items()))
    new_row=f'<{prefix}row r="{next_row}">{cells}</{prefix}row>'
    closing=f'</{prefix}sheetData>'
    pos=xml.rfind(closing)
    if pos<0: raise ValueError("sheetData closing tag not found")
    return xml[:pos]+new_row+xml[pos:]


def patch_xlsx(path: Path, ops: list[dict]) -> None:
    edits=[op for op in ops if op["type"] in {"xlsx_cell","xlsx_formula"}]
    append_ops=[op for op in ops if op["type"]=="xlsx_append_log_field"]
    if not edits and not append_ops: return
    with zipfile.ZipFile(path) as zf:
        mapping=_xlsx_sheet_paths(zf); work={}
        for op in edits:
            part=mapping[op["sheet"]]
            if part not in work: work[part]=zf.read(part).decode("utf-8")
            work[part]=_patch_xlsx_cell(work[part],op)
        groups={}
        for op in append_ops:groups.setdefault((op["sheet"],op.get("record_group","change")),[]).append(op)
        for (sheet,group),group_ops in groups.items():
            part=mapping[sheet]
            if part not in work: work[part]=zf.read(part).decode("utf-8")
            work[part]=_append_xlsx_log_row(work[part],group_ops)
    _rewrite_zip(path,{k:v.encode("utf-8") for k,v in work.items()})


def _ppt_shape(root, name: str):
    for node in root.xpath(".//p:sp | .//p:graphicFrame",namespaces=NS):
        nv=node.xpath("./p:nvSpPr/p:cNvPr | ./p:nvGraphicFramePr/p:cNvPr",namespaces=NS)
        if nv and nv[0].get("name")==name: return node
    return None


def _set_text(node, text: str) -> None:
    ts=node.xpath(".//a:t",namespaces=NS)
    if not ts: raise ValueError("Target has no text run")
    ts[0].text=text
    for t in ts[1:]: t.text=""


def _rels_map(xml: bytes) -> dict[str,str]:
    root=etree.fromstring(xml)
    return {r.get("Id"):r.get("Target") for r in root.xpath("//*[local-name()='Relationship']")}


def _resolve_part(base_part: str, target: str) -> str:
    if target.startswith("/"): return target[1:]
    return str(PurePosixPath(base_part).parent.joinpath(target))


def patch_pptx(path: Path, ops: list[dict]) -> None:
    edits=[op for op in ops if op["type"].startswith("ppt_")]
    if not edits: return
    with zipfile.ZipFile(path) as zf:
        names=set(zf.namelist()); work:dict[str,bytes]={}
        def read(part: str) -> bytes: return work.get(part,zf.read(part))
        def update_shape(slide_no:int,shape:str,text:str):
            part=f"ppt/slides/slide{slide_no}.xml"; root=etree.fromstring(read(part)); node=_ppt_shape(root,shape)
            if node is None: raise ValueError(f"Shape {shape} not found on slide {slide_no}")
            _set_text(node,text); work[part]=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
        def chart_part(slide_no:int,shape:str)->str:
            slide=f"ppt/slides/slide{slide_no}.xml"; root=etree.fromstring(read(slide)); node=_ppt_shape(root,shape)
            if node is None: raise ValueError(f"Chart shape {shape} not found")
            charts=node.xpath(".//c:chart",namespaces=NS)
            if not charts: raise ValueError(f"Shape {shape} is not a chart")
            rid=charts[0].get(f"{{{NS_DOCREL}}}id"); relpart=f"ppt/slides/_rels/slide{slide_no}.xml.rels"
            return _resolve_part(slide,_rels_map(read(relpart))[rid])
        for op in edits:
            typ=op["type"]
            if typ=="ppt_shape_text": update_shape(op["slide"],op["shape"],op["text"])
            elif typ=="ppt_global_shape_text":
                slide_count=len([n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)])
                for n in range(1,slide_count+1): update_shape(n,op["shape"],op["text"])
            elif typ=="ppt_table_cell":
                part=f"ppt/slides/slide{op['slide']}.xml"; root=etree.fromstring(read(part)); node=_ppt_shape(root,op["shape"])
                rows=node.xpath(".//a:tbl/a:tr",namespaces=NS); cell=rows[op["row"]-1].xpath("./a:tc",namespaces=NS)[op["col"]-1]
                _set_text(cell,op["text"]); work[part]=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
            elif typ in {"ppt_chart_point","ppt_chart_title","ppt_chart_category"}:
                part=chart_part(op["slide"],op["shape"]); root=etree.fromstring(read(part))
                if typ=="ppt_chart_title":
                    ts=root.xpath(".//c:title//a:t",namespaces=NS)
                    if not ts: raise ValueError("Chart title not found")
                    ts[0].text=op["text"]
                elif typ=="ppt_chart_category":
                    # Literal native-chart categories are duplicated in each series.
                    # Keep every copy aligned so PowerPoint does not show mixed keys.
                    categories=root.xpath(f'.//c:ser/c:cat//c:pt[@idx="{op["point"]}"]/c:v',namespaces=NS)
                    if not categories: raise ValueError("Chart category not found")
                    for category in categories: category.text=op["text"]
                else:
                    series=root.xpath(".//c:ser",namespaces=NS)[op["series"]]
                    pts=series.xpath(f'.//c:val/*/c:pt[@idx="{op["point"]}"]',namespaces=NS)
                    if not pts: raise ValueError("Chart point not found")
                    pts[0].xpath("./c:v",namespaces=NS)[0].text=str(op["value"])
                work[part]=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
            elif typ=="ppt_notes_append":
                part=f"ppt/notesSlides/notesSlide{op['slide']}.xml"; root=etree.fromstring(read(part)); ts=root.xpath(".//a:t",namespaces=NS)
                if not ts: raise ValueError("Notes text not found")
                ts[-1].text=(ts[-1].text or "")+" "+op["text"]; work[part]=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
        _rewrite_zip(path,work)


def patch_docx(path: Path, ops: list[dict]) -> None:
    edits=[op for op in ops if op["type"] in {"docx_replace","docx_control_field"}]
    if not edits: return
    with zipfile.ZipFile(path) as zf:
        root=etree.fromstring(zf.read("word/document.xml"))
    for op in edits:
        if op["type"]=="docx_control_field":
            matches=[]
            for row in root.xpath(".//w:tbl/w:tr",namespaces=NS):
                cells=row.xpath("./w:tc",namespaces=NS)
                if len(cells)<2:continue
                label="".join(cells[0].xpath(".//w:t/text()",namespaces=NS)).strip().casefold()
                if label==op["field"].strip().casefold():matches.append(cells[1])
            if len(matches)!=1:raise ValueError(f"DOCX control field is not unique: {op['field']}")
            text_nodes=matches[0].xpath(".//w:t",namespaces=NS)
            if not text_nodes:raise ValueError(f"DOCX control field has no text: {op['field']}")
            prior="".join(t.text or "" for t in text_nodes)
            if "old" in op and prior!=op["old"]:
                raise ValueError(f"DOCX control field prior value differs: {op['field']}")
            text_nodes[0].text=op["value"]
            for t in text_nodes[1:]:t.text=""
            continue
        remaining=op.get("count",1)
        for t in root.xpath(".//w:t | .//w:delText",namespaces=NS):
            if remaining<=0: break
            if t.text and op["old"] in t.text:
                t.text=t.text.replace(op["old"],op["new"],1); remaining-=1
        if remaining: raise ValueError(f"DOCX text not found: {op['old']}")
    _rewrite_zip(path,{"word/document.xml":etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)})


def patch_files(root: Path, task: dict) -> None:
    ops=task["checks"]
    for name in task.get("deliverables",task["input_files"]):
        path=root/name
        if name.endswith(".xlsx"): patch_xlsx(path,ops)
        elif name.endswith(".pptx"): patch_pptx(path,ops)
        elif name.endswith(".docx"): patch_docx(path,ops)
