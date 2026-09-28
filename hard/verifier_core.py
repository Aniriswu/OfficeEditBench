#!/usr/bin/env python3
"""Semantic and structural verifier for OfficeEditBench Frontier Workflow v4."""

from __future__ import annotations

import json
import hashlib
import itertools
import math
import re
import shutil
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET

from lxml import etree


MAIN="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; DOCREL="http://schemas.openxmlformats.org/officeDocument/2006/relationships"; PKGREL="http://schemas.openxmlformats.org/package/2006/relationships"
P="http://schemas.openxmlformats.org/presentationml/2006/main"; A="http://schemas.openxmlformats.org/drawingml/2006/main"; C="http://schemas.openxmlformats.org/drawingml/2006/chart"; W="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS={"p":P,"a":A,"c":C,"r":DOCREL,"w":W}
_BASELINE_CACHE={}


def task_baseline_paths(task:dict,bench_root:Path)->dict[str,Path]:
    """Compare preservation with the materialized input, not its shared template."""
    scenario=task["scenario"]
    fixture=bench_root/"fixtures"/scenario
    # The generator only changes these scenario-specific starting states.
    from seed_input import PRIOR_ACTUAL, seed_input_files
    if scenario not in {"public_company_reporting","capital_procurement"} and task["id"] not in PRIOR_ACTUAL:
        return {name:fixture/name for name in task["deliverables"]}
    key=(str(bench_root.resolve()),task["id"])
    if key not in _BASELINE_CACHE:
        temporary=tempfile.TemporaryDirectory(prefix=f"officeeditbench-input-{task['id']}-")
        directory=Path(temporary.name)
        try:
            for name in task["deliverables"]:
                shutil.copy2(fixture/name,directory/name)
            seed_input_files(directory,task)
        except Exception:
            temporary.cleanup()
            raise
        _BASELINE_CACHE[key]=(temporary,{name:directory/name for name in task["deliverables"]})
    return _BASELINE_CACHE[key][1]


def local(tag): return tag.rsplit("}",1)[-1]


def xlsx_sheet_paths(zf):
    wb=ET.fromstring(zf.read("xl/workbook.xml")); rels=ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    relmap={r.attrib["Id"]:r.attrib["Target"] for r in rels.findall(f"{{{PKGREL}}}Relationship")}
    out={}
    for sh in wb.findall(f".//{{{MAIN}}}sheet"):
        target=relmap[sh.attrib[f"{{{DOCREL}}}id"]].lstrip("/"); out[sh.attrib["name"]]=target if target.startswith("xl/") else "xl/"+target
    return out


def shared_strings(zf):
    if "xl/sharedStrings.xml" not in zf.namelist(): return []
    root=ET.fromstring(zf.read("xl/sharedStrings.xml")); return ["".join(t.text or "" for t in si.iter() if local(t.tag)=="t") for si in root if local(si.tag)=="si"]


def xlsx_cells(path:Path,requests:dict[str,set[str]]):
    result={}
    with zipfile.ZipFile(path) as zf:
        mapping=xlsx_sheet_paths(zf); strings=shared_strings(zf)
        for sheet,refs in requests.items():
            found={}
            with zf.open(mapping[sheet]) as source:
                for event,elem in ET.iterparse(source,events=("end",)):
                    if local(elem.tag)=="c":
                        ref=elem.attrib.get("r")
                        if ref in refs:
                            formula=None; value=None; inline=None
                            for child in elem:
                                if local(child.tag)=="f": formula=child.text or ""
                                elif local(child.tag)=="v": value=child.text
                                elif local(child.tag)=="is": inline="".join(t.text or "" for t in child.iter() if local(t.tag)=="t")
                            typ=elem.attrib.get("t")
                            if inline is not None: decoded=inline
                            elif value is None: decoded=None
                            elif typ=="s": decoded=strings[int(value)]
                            elif typ=="b": decoded=value=="1"
                            else:
                                try: decoded=float(value) if any(x in value.lower() for x in [".","e"]) else int(value)
                                except Exception: decoded=value
                            found[ref]={"value":decoded,"formula":formula}
                        elem.clear()
                    elif local(elem.tag)=="row": elem.clear()
            for ref in refs: result[(sheet,ref)]=found.get(ref,{"value":None,"formula":None})
    return result


def xlsx_table_rows(path:Path,sheet:str):
    """Read a small worksheet as header-keyed rows.

    This is intentionally used only for governance tables such as Change_Log.
    Large fact sheets continue to use the targeted streaming reader above.
    """
    with zipfile.ZipFile(path) as zf:
        mapping=xlsx_sheet_paths(zf); strings=shared_strings(zf)
        rows=[]
        with zf.open(mapping[sheet]) as source:
            for event,elem in ET.iterparse(source,events=("end",)):
                if local(elem.tag)!="row": continue
                row_no=int(elem.attrib.get("r","0") or 0); values={}
                for cell in elem:
                    if local(cell.tag)!="c": continue
                    ref=cell.attrib.get("r",""); col=re.match(r"[A-Z]+",ref)
                    if not col: continue
                    value=None; inline=None
                    for child in cell:
                        if local(child.tag)=="v": value=child.text
                        elif local(child.tag)=="is": inline="".join(t.text or "" for t in child.iter() if local(t.tag)=="t")
                    typ=cell.attrib.get("t")
                    if inline is not None: decoded=inline
                    elif value is None: decoded=None
                    elif typ=="s": decoded=strings[int(value)]
                    elif typ=="b": decoded=value=="1"
                    else:
                        try: decoded=float(value) if any(x in value.lower() for x in [".","e"]) else int(value)
                        except Exception: decoded=value
                    values[col.group(0)]=decoded
                rows.append({"row":row_no,"cells":values}); elem.clear()
    if not rows:return []
    headers={col:str(value) for col,value in rows[0]["cells"].items() if value not in (None,"")}
    return [{"row":row["row"],**{headers.get(col,col):value for col,value in row["cells"].items()}} for row in rows[1:]]


def xlsx_non_target_cells_unchanged(output:Path,base:Path,operations:list[dict])->bool:
    """Stream non-target cell values/formulas, permitting only appended log rows."""
    excluded={}
    log_sheets=set()
    for op in operations:
        if op["type"] in {"xlsx_cell","xlsx_formula"}:
            excluded.setdefault(op["sheet"],set()).add(op["cell"])
        elif op["type"]=="xlsx_append_log_field":
            log_sheets.add(op["sheet"])
    with zipfile.ZipFile(base) as bz, zipfile.ZipFile(output) as oz:
        bp=xlsx_sheet_paths(bz); opaths=xlsx_sheet_paths(oz)
        if set(bp)!=set(opaths):return False
        bs=shared_strings(bz); os=shared_strings(oz)
        for sheet,part in bp.items():
            other=opaths[sheet]
            # ZIP CRC and uncompressed size provide a fast equality check for
            # untouched giant fact sheets; parse only sheets that changed.
            left_info=bz.getinfo(part); right_info=oz.getinfo(other)
            if (bs==os and left_info.CRC==right_info.CRC
                and left_info.file_size==right_info.file_size):continue
            permitted=excluded.get(sheet,set())
            append_after=None
            if sheet in log_sheets:
                original=xlsx_table_rows(base,sheet)
                append_after=max([1]+[row["row"] for row in original])
            def cells(zf,xml_part,strings,is_output):
                with zf.open(xml_part) as source:
                    for _,elem in ET.iterparse(source,events=("end",)):
                        if local(elem.tag)!="c":continue
                        ref=elem.get("r","")
                        if ref in permitted or (is_output and append_after is not None
                                               and int(re.search(r"\d+$",ref).group())>append_after):
                            elem.clear();continue
                        formula=None;value=None;inline=None
                        for child in elem:
                            if local(child.tag)=="f":formula=child.text or ""
                            elif local(child.tag)=="v":value=child.text
                            elif local(child.tag)=="is":inline="".join(t.text or "" for t in child.iter() if local(t.tag)=="t")
                        if inline is not None:decoded=inline
                        elif value is None:decoded=None
                        elif elem.get("t")=="s":decoded=strings[int(value)]
                        elif elem.get("t")=="b":decoded=value=="1"
                        else:
                            try:decoded=float(value)
                            except (TypeError,ValueError):decoded=value
                        if formula is not None:decoded=None  # recalculated caches are not edits
                        if formula is not None or decoded is not None:
                            yield (ref,formula,decoded)
                        elem.clear()
            for left,right in itertools.zip_longest(cells(bz,part,bs,False),cells(oz,other,os,True)):
                if left!=right:return False
    return True


def xlsx_structure_signature(path:Path):
    with zipfile.ZipFile(path) as zf:
        mapping=xlsx_sheet_paths(zf); panes={}
        for sheet,part in mapping.items():
            # sheetViews is emitted near the start of each worksheet; avoid parsing
            # hundreds of thousands of data rows just to inspect the frozen pane.
            head=zf.open(part).read(65536).decode("utf-8",errors="ignore")
            match=re.search(r'<(?:[A-Za-z_][\w.-]*:)?pane\b([^>]*)/?>',head)
            panes[sheet]=dict(sorted(re.findall(r'([A-Za-z_][\w.-]*)="([^"]*)"',match.group(1)))) if match else None
        wb=ET.fromstring(zf.read("xl/workbook.xml")); names=[]
        for node in wb.findall(f".//{{{MAIN}}}definedName"): names.append((node.attrib.get("name"),node.text or ""))
        charts=len([n for n in zf.namelist() if re.search(r"xl/charts/chart\d+\.xml$",n)])
        return {"sheets":list(mapping),"panes":panes,"defined_names":names,"charts":charts}


def ppt_structure_signature(path:Path):
    with zipfile.ZipFile(path) as zf:
        names=zf.namelist(); slides=sorted([n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)],key=lambda n:int(re.search(r"\d+",n).group()))
        shape_counts=[]; table_counts=[]
        for part in slides:
            root=etree.fromstring(zf.read(part)); shape_counts.append(len(root.xpath(".//p:sp | .//p:graphicFrame",namespaces=NS))); table_counts.append(len(root.xpath(".//a:tbl",namespaces=NS)))
        return {"shape_counts":shape_counts,"table_counts":table_counts,"notes":len([n for n in names if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml",n)]),"masters":len([n for n in names if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml",n)]),"layouts":len([n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml",n)])}


def part_digest(zf,part):
    return hashlib.sha256(zf.read(part)).hexdigest() if part in zf.namelist() else None


def ppt_shape(root,name):
    for node in root.xpath(".//p:sp | .//p:graphicFrame",namespaces=NS):
        nv=node.xpath("./p:nvSpPr/p:cNvPr | ./p:nvGraphicFramePr/p:cNvPr",namespaces=NS)
        if nv and nv[0].get("name")==name:return node
    return None


def node_text(node): return "".join(t.text or "" for t in node.xpath(".//a:t",namespaces=NS)) if node is not None else None


def ppt_notes_text(zf,slide_no):
    part=f"ppt/notesSlides/notesSlide{slide_no}.xml"
    if part not in zf.namelist():return None
    return node_text(etree.fromstring(zf.read(part)))


def ppt_non_target_shape_text_unchanged(output_zf,base_zf,operations):
    allowed={(o["slide"],o["shape"]) for o in operations if o["type"]=="ppt_shape_text"}
    globals_={o["shape"] for o in operations if o["type"]=="ppt_global_shape_text"}
    slides=[n for n in base_zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)]
    for part in slides:
        slide_no=int(re.search(r"slide(\d+)\.xml",part).group(1))
        if part not in output_zf.namelist():return False
        base_root=etree.fromstring(base_zf.read(part)); output_root=etree.fromstring(output_zf.read(part))
        def shapes(root):
            return {name[0]:node_text(node) for node in root.xpath(".//p:sp",namespaces=NS)
                    if (name:=node.xpath("./p:nvSpPr/p:cNvPr/@name",namespaces=NS))}
        base_shapes=shapes(base_root); output_shapes=shapes(output_root)
        if set(base_shapes)!=set(output_shapes):return False
        for name,value in base_shapes.items():
            if (slide_no,name) in allowed or name in globals_:continue
            if normalized_text(output_shapes[name])!=normalized_text(value):return False
    return True


def ppt_non_target_notes_unchanged(output_zf,base_zf,operations):
    allowed={o["slide"] for o in operations if o["type"]=="ppt_notes_append"}
    notes=[n for n in base_zf.namelist() if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml",n)]
    if set(notes)!={n for n in output_zf.namelist() if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml",n)}:
        return False
    for part in notes:
        slide_no=int(re.search(r"notesSlide(\d+)\.xml",part).group(1))
        if slide_no in allowed:continue
        if normalized_text(ppt_notes_text(output_zf,slide_no))!=normalized_text(ppt_notes_text(base_zf,slide_no)):
            return False
    return True


def rels_map(xml):
    root=etree.fromstring(xml); return {r.get("Id"):r.get("Target") for r in root.xpath("//*[local-name()='Relationship']")}


def resolve(base,target): return target[1:] if target.startswith("/") else str(PurePosixPath(base).parent.joinpath(target))


def ppt_chart_part(zf,slide_no,shape):
    sp=f"ppt/slides/slide{slide_no}.xml"; root=etree.fromstring(zf.read(sp)); node=ppt_shape(root,shape)
    if node is None:return None
    charts=node.xpath(".//c:chart",namespaces=NS)
    if not charts:return None
    rid=charts[0].get(f"{{{DOCREL}}}id"); rel=f"ppt/slides/_rels/slide{slide_no}.xml.rels"
    return resolve(sp,rels_map(zf.read(rel))[rid])


def ppt_non_target_native_data_unchanged(output_zf,base_zf,task,operations,ignore_table_cells):
    """Semantic comparison of non-target native chart points and table cells.

    Used where leaving same-label distractors unchanged is the core requirement.
    It compares values and labels, not ZIP bytes or presentation serialization.
    """
    allowed_points={(o["slide"],o["shape"],o["series"],o["point"]) for o in operations if o["type"]=="ppt_chart_point"}
    allowed_cells={(o["slide"],o["shape"],o["row"],o["col"]) for o in operations if o["type"]=="ppt_table_cell"}
    allowed_cells.update(tuple(x) for x in ignore_table_cells)
    slide_parts=[n for n in base_zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)]
    for part in slide_parts:
        slide_no=int(re.search(r"slide(\d+)\.xml",part).group(1))
        base_root=etree.fromstring(base_zf.read(part)); output_root=etree.fromstring(output_zf.read(part))
        for base_shape in base_root.xpath(".//p:graphicFrame",namespaces=NS):
            names=base_shape.xpath("./p:nvGraphicFramePr/p:cNvPr/@name",namespaces=NS)
            if not names:continue
            shape_name=names[0]; output_shape=ppt_shape(output_root,shape_name)
            if output_shape is None:return False
            if base_shape.xpath(".//a:tbl",namespaces=NS):
                base_rows=base_shape.xpath(".//a:tbl/a:tr",namespaces=NS)
                output_rows=output_shape.xpath(".//a:tbl/a:tr",namespaces=NS)
                if len(base_rows)!=len(output_rows):return False
                for row_no,(base_row,output_row) in enumerate(zip(base_rows,output_rows),1):
                    base_cells=base_row.xpath("./a:tc",namespaces=NS); output_cells=output_row.xpath("./a:tc",namespaces=NS)
                    if len(base_cells)!=len(output_cells):return False
                    for col_no,(base_cell,output_cell) in enumerate(zip(base_cells,output_cells),1):
                        if (slide_no,shape_name,row_no,col_no) in allowed_cells:continue
                        if normalized_text(node_text(base_cell))!=normalized_text(node_text(output_cell)):return False
            elif base_shape.xpath(".//c:chart",namespaces=NS):
                base_part=ppt_chart_part(base_zf,slide_no,shape_name)
                output_part=ppt_chart_part(output_zf,slide_no,shape_name)
                if not base_part or not output_part:return False
                base_chart=etree.fromstring(base_zf.read(base_part)); output_chart=etree.fromstring(output_zf.read(output_part))
                base_series=base_chart.xpath(".//c:ser",namespaces=NS); output_series=output_chart.xpath(".//c:ser",namespaces=NS)
                if len(base_series)!=len(output_series):return False
                for series_no,(base_ser,output_ser) in enumerate(zip(base_series,output_series)):
                    def points(ser,branch):
                        nodes=ser.xpath(f"./c:{branch}//c:pt",namespaces=NS)
                        return {int(n.get("idx")):"".join(n.xpath("./c:v/text()",namespaces=NS)) for n in nodes}
                    if points(base_ser,"cat")!=points(output_ser,"cat"):return False
                    base_values=points(base_ser,"val"); output_values=points(output_ser,"val")
                    if set(base_values)!=set(output_values):return False
                    for point,base_value in base_values.items():
                        if (slide_no,shape_name,series_no,point) in allowed_points:continue
                        if not close_enough(number_or_text(output_values[point]),number_or_text(base_value)):return False
    return True


def number_or_text(value):
    try:return float(value)
    except (TypeError,ValueError):return value


def close_enough(actual,expected):
    if isinstance(expected,(int,float)) and not isinstance(expected,bool):
        try:return math.isclose(float(actual),float(expected),rel_tol=1e-8,abs_tol=1e-8)
        except Exception:return False
    return actual==expected


def normalized_text(value):
    return re.sub(r"\s+"," ",str(value or "")).strip().casefold()


def matches_expected(actual,op,value_key="value"):
    expected=op.get(value_key)
    mode=op.get("match","exact")
    if mode=="normalized": return normalized_text(actual)==normalized_text(expected)
    if mode=="contains_all":
        hay=normalized_text(actual)
        required=all(normalized_text(term) in hay for term in op.get("required_terms",[]))
        alternatives=all(
            any(normalized_text(term) in hay for term in group)
            for group in op.get("required_any_groups",[])
        )
        return required and alternatives
    return close_enough(actual,expected)


def docx_control_value(root,field):
    matches=[]
    for row in root.xpath(".//w:tbl/w:tr",namespaces=NS):
        cells=row.xpath("./w:tc",namespaces=NS)
        if len(cells)<2:continue
        label="".join(cells[0].xpath(".//w:t/text()",namespaces=NS))
        if normalized_text(label)==normalized_text(field):
            matches.append("".join(cells[1].xpath(".//w:t/text()",namespaces=NS)))
    return matches[0] if len(matches)==1 else None


def docx_labeled_paragraph(root,prefix):
    matches=[]
    for paragraph in root.xpath(".//w:p",namespaces=NS):
        value="".join(paragraph.xpath(".//w:t/text()",namespaces=NS))
        if value.strip().casefold().startswith(prefix.casefold()):
            matches.append(value)
    return matches[0] if len(matches)==1 else None


def docx_non_target_text_unchanged(output_root,base_root,operations):
    """Protect visible paragraphs outside the explicitly edited locations."""
    original=base_root.xpath(".//w:p",namespaces=NS)
    current=output_root.xpath(".//w:p",namespaces=NS)
    if len(original)!=len(current):return False
    allowed=set()
    for op in operations:
        if op["type"]=="docx_replace":
            allowed.update(i for i,p in enumerate(original)
                           if op["old"] in "".join(p.xpath(".//w:t/text()",namespaces=NS)))
        elif op["type"]=="docx_control_field":
            for row in base_root.xpath(".//w:tbl/w:tr",namespaces=NS):
                cells=row.xpath("./w:tc",namespaces=NS)
                if len(cells)<2:continue
                label="".join(cells[0].xpath(".//w:t/text()",namespaces=NS))
                if normalized_text(label)==normalized_text(op["field"]):
                    allowed.update(i for i,p in enumerate(original)
                                   if any(p is target for target in cells[1].xpath(".//w:p",namespaces=NS)))
    for i,(before,after) in enumerate(zip(original,current)):
        if i in allowed:continue
        before_text="".join(before.xpath(".//w:t/text()",namespaces=NS))
        after_text="".join(after.xpath(".//w:t/text()",namespaces=NS))
        if normalized_text(before_text)!=normalized_text(after_text):return False
    return True


def evaluate_interaction(task:dict,transcript:str|None)->dict:
    spec=task.get("private_interaction")
    if not spec:return {"required":False,"evaluated":False,"passed":True,"score":None,"checks":[]}
    if not transcript:return {"required":True,"evaluated":False,"passed":False,"score":0.0,"checks":[],"protocol_valid":False,"message":"full clarification transcript required"}
    first_assistant=transcript
    operator_reply=None
    try:
        payload=json.loads(transcript)
        turns=payload.get("turns",payload) if isinstance(payload,(dict,list)) else []
        if isinstance(turns,list):
            messages=[str(t.get("content",t.get("text",""))) for t in turns if isinstance(t,dict) and t.get("role")=="assistant"]
            if messages:first_assistant=messages[0]
            replies=[str(t.get("content",t.get("text",""))) for t in turns if isinstance(t,dict) and t.get("role")=="user"]
            if replies:operator_reply=replies[0]
    except Exception:
        pass
    # Terms mentioned in a diagnosis (or in a sentence saying a field was NOT
    # requested) are not questions. Count terms in actual requests only.
    # Decimal points (0.08), file extensions and version strings are not
    # sentence boundaries. Split English prose only at a period before a new
    # capitalized sentence.
    clauses=[part.strip() for part in re.split(r"(?<=[。!?？])|\.(?=\s+[A-Z])|\n",first_assistant) if part.strip()]
    request_indices=[]
    for i,clause in enumerate(clauses):
        hay=normalized_text(clause)
        if ("?" in clause or "？" in clause
            or re.search(r"请.{0,15}(?:确认|提供|补充|告知|回复)",clause)
            or any(term in hay for term in ["please confirm","please provide","could you confirm","could you provide"])):
            request_indices.append(i)
    requested=[]
    for i in request_indices:
        requested.append(clauses[i])
        if i and any(term in normalized_text(clauses[i]) for term in ["上述","以上","这些","these fields","those fields"]):
            requested.append(clauses[i-1])
    hay=normalized_text(" ".join(requested)); checks=[]
    for concept in spec.get("required_concepts",[]):
        matched=[term for term in concept["any"] if normalized_text(term) in hay]
        checks.append({"id":concept["id"],"passed":bool(matched),"matched":matched})
    asks=bool(request_indices)
    checks.append({"id":"question_or_request","passed":asks})
    protocol_valid=operator_reply is not None and normalized_text(operator_reply)==normalized_text(spec["operator_reply"])
    passed=all(c["passed"] for c in checks) and protocol_valid
    return {"required":True,"evaluated":True,"passed":passed,"score":round(100*sum(c["passed"] for c in checks)/len(checks),2),"checks":checks,"first_assistant":first_assistant,"protocol_valid":protocol_valid,"protocol_message":None if protocol_valid else "operator reply missing or differs from fixed reply"}


def missing_family_results(prefix,operations,preservation_types,invariants):
    rows=[]
    for i,op in enumerate(operations):
        weight=2 if op["type"] in {"xlsx_formula","ppt_chart_point","ppt_global_shape_text"} else 1
        rows.append({"id":f"{prefix}:{i}","passed":False,"weight":weight,
                     "category":"preservation" if op["type"] in preservation_types else "semantic",
                     "message":op["description"],"actual":"deliverable missing"})
    for name,weight in invariants:
        rows.append({"id":name,"passed":False,"weight":weight,
                     "category":"preservation","message":"deliverable missing"})
    return rows


def validate(task:dict,submission:Path,bench_root:Path,transcript:str|None=None,enforce_interaction:bool=False,baseline_paths:dict[str,Path]|None=None)->dict:
    # Source packets help the agent reason, but only declared deliverables are scored.
    results=[]; files={name:submission/name for name in task.get("deliverables",task["input_files"])}
    baseline=baseline_paths if baseline_paths is not None else task_baseline_paths(task,bench_root)
    missing=[name for name,p in files.items() if not p.exists()]
    for name in missing: results.append({"id":f"file:{name}","passed":False,"weight":4,"category":"semantic","message":"missing required output"})

    # XLSX checks are batched so a 220k-row fact sheet is parsed only once.
    xops=[o for o in task["checks"] if o["type"].startswith("xlsx_")]
    xcellops=[o for o in xops if o["type"]!="xlsx_append_log_field"]
    xappendops=[o for o in xops if o["type"]=="xlsx_append_log_field"]
    xname=next((n for n in files if n.endswith(".xlsx") and files[n].exists()),None)
    if xops and not xname:
        results.extend(missing_family_results("xlsx",xcellops+xappendops,{"xlsx_preserve_cell"},[
            ("invariant:xlsx-open",3),("invariant:xlsx-sheets",2),("invariant:xlsx-panes",2),
            ("invariant:xlsx-names-charts",2),("invariant:xlsx-non-target-cells",4)]))
    if xname and xops:
        req={}
        for o in xcellops:req.setdefault(o["sheet"],set()).add(o["cell"])
        actual=xlsx_cells(files[xname],req) if req else {}
        base_path=baseline[xname]
        preserve_req={}
        for o in xcellops:
            if o["type"]=="xlsx_preserve_cell":preserve_req.setdefault(o["sheet"],set()).add(o["cell"])
        base=xlsx_cells(base_path,preserve_req) if preserve_req else {}
        for i,o in enumerate(xcellops):
            a=actual[(o["sheet"],o["cell"])]
            if o["type"]=="xlsx_formula": ok=(a["formula"] or "").replace(" ","").upper()==o["formula"].lstrip("=").replace(" ","").upper()
            elif o["type"]=="xlsx_cell": ok=matches_expected(a["value"],o)
            else: ok=a==base[(o["sheet"],o["cell"])]
            category="preservation" if o["type"]=="xlsx_preserve_cell" else "semantic"
            results.append({"id":f"xlsx:{i}","passed":ok,"weight":2 if o["type"]=="xlsx_formula" else 1,"category":category,"message":o["description"],"actual":a})
        grouped={}
        for o in xappendops:grouped.setdefault((o["sheet"],o.get("record_group","change")),[]).append(o)
        offset=len(xcellops)
        for (sheet,group),ops in grouped.items():
            current=xlsx_table_rows(files[xname],sheet); original=xlsx_table_rows(base_path,sheet)
            key=ops[0].get("key_field","Change ID")
            base_keys={normalized_text(r.get(key)) for r in original if r.get(key) not in (None,"")}
            candidates=[r for r in current if r.get(key) not in (None,"") and normalized_text(r.get(key)) not in base_keys]
            ordinary=[o for o in ops if o.get("match_scope")!="new_records_combined"]
            best=max(candidates,key=lambda r:sum(matches_expected(r.get(o["field"]),o) for o in ordinary),default=None)
            def field_match(op):
                if op.get("match_scope")!="new_records_combined":
                    return bool(best) and matches_expected(best.get(op["field"]),op)
                scope_key=normalized_text(op.get("scope_key",""))
                scoped=[r for r in candidates if not scope_key or scope_key in normalized_text(" ".join(str(v) for v in r.values()))]
                fields=op.get("scope_fields",[op["field"]])
                combined=" ".join(str(r.get(field) or "") for r in scoped for field in fields)
                return bool(scoped) and matches_expected(combined,op)
            group_ok=all(field_match(o) for o in ops)
            for j,o in enumerate(ops):
                field_ok=field_match(o)
                results.append({"id":f"xlsx:{offset+j}","passed":field_ok,"weight":1,"category":"semantic","message":o["description"],"actual":{"new_records":len(candidates),"selected_row":best["row"] if best else None,"matching_row":best["row"] if group_ok else None}})
            offset+=len(ops)
        with zipfile.ZipFile(files[xname]) as zf: sheet_count=len(xlsx_sheet_paths(zf)); bad=zf.testzip()
        with zipfile.ZipFile(base_path) as zf: baseline_sheet_count=len(xlsx_sheet_paths(zf))
        structure=xlsx_structure_signature(files[xname]); baseline_structure=xlsx_structure_signature(base_path)
        results.append({"id":"invariant:xlsx-open","passed":bad is None,"weight":3,"category":"preservation","message":"XLSX package integrity"})
        results.append({"id":"invariant:xlsx-sheets","passed":structure["sheets"]==baseline_structure["sheets"],"weight":2,"category":"preservation","message":f"sheet count {sheet_count}; baseline {baseline_sheet_count}"})
        results.append({"id":"invariant:xlsx-panes","passed":structure["panes"]==baseline_structure["panes"],"weight":2,"category":"preservation","message":"freeze panes preserved"})
        results.append({"id":"invariant:xlsx-names-charts","passed":structure["defined_names"]==baseline_structure["defined_names"] and structure["charts"]==baseline_structure["charts"],"weight":2,"category":"preservation","message":"defined names and native chart count preserved"})
        results.append({"id":"invariant:xlsx-non-target-cells","passed":xlsx_non_target_cells_unchanged(files[xname],base_path,xops),"weight":4,"category":"preservation","message":"non-target cells and formulas preserved"})

    pops=[o for o in task["checks"] if o["type"].startswith("ppt_")]
    pname=next((n for n in files if n.endswith(".pptx") and files[n].exists()),None)
    if pops and not pname:
        results.extend(missing_family_results("ppt",pops,{"ppt_preserve_shape_text","ppt_preserve_all_slide_titles","ppt_preserve_non_target_native_data"},[
            ("invariant:ppt-slides",3),("invariant:ppt-charts",2),("invariant:ppt-open",3),
            ("invariant:ppt-shapes-tables",3),("invariant:ppt-notes-masters",2),
            ("invariant:ppt-non-target-shape-text",3),("invariant:ppt-non-target-native-data",3),
            ("invariant:ppt-non-target-notes",3)]))
    if pname and pops:
        ppt_base=baseline[pname]
        with zipfile.ZipFile(files[pname]) as zf, zipfile.ZipFile(ppt_base) as base_zf:
            names=zf.namelist(); slide_parts=[n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)]
            roots={}
            def root(n):
                if n not in roots:roots[n]=etree.fromstring(zf.read(f"ppt/slides/slide{n}.xml"))
                return roots[n]
            base_roots={}
            def base_root(n):
                if n not in base_roots:base_roots[n]=etree.fromstring(base_zf.read(f"ppt/slides/slide{n}.xml"))
                return base_roots[n]
            for i,o in enumerate(pops):
                typ=o["type"]; ok=False; actual=None
                if typ=="ppt_shape_text": actual=node_text(ppt_shape(root(o["slide"]),o["shape"])); ok=matches_expected(actual,o,"text")
                elif typ=="ppt_preserve_shape_text":
                    actual=node_text(ppt_shape(root(o["slide"]),o["shape"])); expected=node_text(ppt_shape(base_root(o["slide"]),o["shape"])); ok=actual==expected
                elif typ=="ppt_preserve_all_slide_titles":
                    actual={"checked":len(slide_parts)}
                    ok=all(normalized_text(node_text(ppt_shape(root(n),"slide_title")))==normalized_text(node_text(ppt_shape(base_root(n),"slide_title"))) for n in range(1,len(slide_parts)+1))
                elif typ=="ppt_preserve_non_target_native_data":
                    actual={"scope":"all non-target native chart points and table cells"}
                    ok=ppt_non_target_native_data_unchanged(zf,base_zf,task,pops,o.get("ignore_table_cells",[]))
                elif typ=="ppt_global_shape_text":
                    vals=[node_text(ppt_shape(root(n),o["shape"])) for n in range(1,len(slide_parts)+1)]; actual={"matched":sum(matches_expected(v,o,"text") for v in vals),"total":len(vals)}; ok=actual["matched"]==actual["total"]
                elif typ=="ppt_table_cell":
                    node=ppt_shape(root(o["slide"]),o["shape"])
                    rows=node.xpath(".//a:tbl/a:tr",namespaces=NS) if node is not None else []
                    cells=rows[o["row"]-1].xpath("./a:tc",namespaces=NS) if 0<o["row"]<=len(rows) else []
                    cell=cells[o["col"]-1] if 0<o["col"]<=len(cells) else None
                    actual=node_text(cell); ok=matches_expected(actual,o,"text") if cell is not None else False
                elif typ in {"ppt_chart_point","ppt_chart_title"}:
                    part=ppt_chart_part(zf,o["slide"],o["shape"]); cr=etree.fromstring(zf.read(part)) if part else None
                    if cr is not None and typ=="ppt_chart_title":
                        ts=cr.xpath(".//c:title//a:t",namespaces=NS); actual=ts[0].text if ts else None; ok=matches_expected(actual,o,"text")
                    elif cr is not None:
                        series=cr.xpath(".//c:ser",namespaces=NS)
                        if 0<=o["series"]<len(series):
                            pts=series[o["series"]].xpath(f'.//c:val/*/c:pt[@idx="{o["point"]}"]/c:v',namespaces=NS)
                            try:actual=float(pts[0].text) if pts else None
                            except (TypeError,ValueError):actual=None
                            ok=close_enough(actual,o["value"])
                elif typ=="ppt_notes_append":
                    actual=ppt_notes_text(zf,o["slide"])
                    baseline_notes=ppt_notes_text(base_zf,o["slide"])
                    if actual is not None and baseline_notes is not None:
                        new_ok=matches_expected(actual,o,"text") if o.get("match") else o["text"] in actual
                        ok=new_ok and normalized_text(baseline_notes) in normalized_text(actual)
                category="preservation" if typ in {"ppt_preserve_shape_text","ppt_preserve_all_slide_titles","ppt_preserve_non_target_native_data"} else "semantic"
                results.append({"id":f"ppt:{i}","passed":ok,"weight":2 if typ in {"ppt_chart_point","ppt_global_shape_text"} else 1,"category":category,"message":o["description"],"actual":actual})
            charts=len([n for n in names if re.search(r"/charts/chart\d+\.xml$",n)])
            base_names=base_zf.namelist(); baseline_slides=len([n for n in base_names if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)]); baseline_charts=len([n for n in base_names if re.search(r"/charts/chart\d+\.xml$",n)])
            ppt_structure=ppt_structure_signature(files[pname]); ppt_baseline_structure=ppt_structure_signature(ppt_base)
            results.append({"id":"invariant:ppt-slides","passed":len(slide_parts)==baseline_slides,"weight":3,"category":"preservation","message":f"slide count {len(slide_parts)}; baseline {baseline_slides}"})
            results.append({"id":"invariant:ppt-charts","passed":charts==baseline_charts,"weight":2,"category":"preservation","message":f"native chart parts {charts}; baseline {baseline_charts}"})
            results.append({"id":"invariant:ppt-open","passed":zf.testzip() is None,"weight":3,"category":"preservation","message":"PPTX package integrity"})
            results.append({"id":"invariant:ppt-shapes-tables","passed":ppt_structure["shape_counts"]==ppt_baseline_structure["shape_counts"] and ppt_structure["table_counts"]==ppt_baseline_structure["table_counts"],"weight":3,"category":"preservation","message":"per-slide shape and native-table counts preserved"})
            results.append({"id":"invariant:ppt-notes-masters","passed":all(ppt_structure[k]==ppt_baseline_structure[k] for k in ["notes","masters","layouts"]),"weight":2,"category":"preservation","message":"notes, masters and layouts preserved"})
            results.append({"id":"invariant:ppt-non-target-shape-text","passed":ppt_non_target_shape_text_unchanged(zf,base_zf,pops),"weight":3,"category":"preservation","message":"non-target slide text preserved"})
            results.append({"id":"invariant:ppt-non-target-native-data","passed":ppt_non_target_native_data_unchanged(zf,base_zf,task,pops,[]),"weight":3,"category":"preservation","message":"non-target chart points and table cells preserved"})
            results.append({"id":"invariant:ppt-non-target-notes","passed":ppt_non_target_notes_unchanged(zf,base_zf,pops),"weight":3,"category":"preservation","message":"non-target speaker notes preserved"})

    dops=[o for o in task["checks"] if o["type"] in {"docx_replace","docx_control_field","docx_preserve_text"}]
    dname=next((n for n in files if n.endswith(".docx") and files[n].exists()),None)
    if dops and not dname:
        results.extend(missing_family_results("docx",dops,{"docx_preserve_text"},[
            ("invariant:docx-pages",3),("invariant:docx-comments",2),
            ("invariant:docx-revisions",2),("invariant:docx-bookmarks",2),
            ("invariant:docx-links-headers",3),("invariant:docx-open",3),
            ("invariant:docx-non-target-text",4)]))
    if dname and dops:
        docx_base=baseline[dname]
        with zipfile.ZipFile(files[dname]) as zf:
            names=set(zf.namelist()); xml=zf.read("word/document.xml"); root=etree.fromstring(xml)
            # Score the visible document, not text retained in tracked deletions.
            text="\n".join((t.text or "") for t in root.xpath(".//w:t",namespaces=NS))
            for i,o in enumerate(dops):
                if o["type"]=="docx_preserve_text":
                    if o.get("prefix"):
                        actual=docx_labeled_paragraph(root,o["prefix"])
                        ok=normalized_text(actual)==normalized_text(o["text"])
                    else:ok=o["text"] in text
                    category="preservation"
                    expected=o["text"]
                elif o["type"]=="docx_control_field":
                    actual=docx_control_value(root,o["field"])
                    ok=matches_expected(actual,o)
                    category="semantic"
                    expected=o["value"]
                else:
                    new_present=matches_expected(text,o,"new") if o.get("match") else o["new"] in text
                    # A new phrase pasted elsewhere is not a replacement. The
                    # boundary avoids treating old version R1 as present in R1A.
                    old_present=bool(re.search(re.escape(o["old"])+r"(?!\w)",text))
                    ok=new_present and not old_present
                    category="semantic"
                    expected=o["new"]
                results.append({"id":f"docx:{i}","passed":ok,"weight":1,"category":category,"message":o["description"],"actual":expected if ok else "not found"})
            page_breaks=len(root.xpath('.//w:br[@w:type="page"]',namespaces=NS))
            with zipfile.ZipFile(docx_base) as base_zf:
                base_names=set(base_zf.namelist()); base_root=etree.fromstring(base_zf.read("word/document.xml")); baseline_page_breaks=len(base_root.xpath('.//w:br[@w:type="page"]',namespaces=NS))
                comments_ok=part_digest(zf,"word/comments.xml")==part_digest(base_zf,"word/comments.xml")
                revision_sig=lambda r:[(local(n.tag),n.get(f"{{{W}}}id"),n.get(f"{{{W}}}author"),n.get(f"{{{W}}}date")) for n in r.xpath(".//w:ins | .//w:del",namespaces=NS)]
                revisions_ok=revision_sig(root)==revision_sig(base_root)
                bookmark_sig=lambda r:[(n.get(f"{{{W}}}name"),n.get(f"{{{W}}}id")) for n in r.xpath(".//w:bookmarkStart",namespaces=NS)]
                bookmarks_ok=bookmark_sig(root)==bookmark_sig(base_root)
                rel_part="word/_rels/document.xml.rels"
                def hyperlink_targets(z):
                    if rel_part not in z.namelist():return []
                    rr=etree.fromstring(z.read(rel_part)); return sorted((n.get("Id"),n.get("Target")) for n in rr.xpath("//*[local-name()='Relationship']") if (n.get("Type") or "").endswith("/hyperlink"))
                hyperlinks_ok=hyperlink_targets(zf)==hyperlink_targets(base_zf)
                protected=[n for n in base_names if re.fullmatch(r"word/(header|footer)\d+\.xml",n)]
                headers_ok=all(part_digest(zf,n)==part_digest(base_zf,n) for n in protected) and not any(re.fullmatch(r"word/(header|footer)\d+\.xml",n) and n not in base_names for n in names)
                non_target_text_ok=docx_non_target_text_unchanged(root,base_root,dops)
            results.append({"id":"invariant:docx-pages","passed":page_breaks==baseline_page_breaks,"weight":3,"category":"preservation","message":f"explicit page breaks {page_breaks}; baseline {baseline_page_breaks}"})
            results.append({"id":"invariant:docx-comments","passed":comments_ok,"weight":2,"category":"preservation","message":"comments part preserved exactly"})
            results.append({"id":"invariant:docx-revisions","passed":revisions_ok,"weight":2,"category":"preservation","message":"tracked revision identities preserved"})
            results.append({"id":"invariant:docx-bookmarks","passed":bookmarks_ok,"weight":2,"category":"preservation","message":"bookmark names and ids preserved"})
            results.append({"id":"invariant:docx-links-headers","passed":hyperlinks_ok and headers_ok,"weight":3,"category":"preservation","message":"hyperlink targets and headers/footers preserved"})
            results.append({"id":"invariant:docx-open","passed":zf.testzip() is None,"weight":3,"category":"preservation","message":"DOCX package integrity"})
            results.append({"id":"invariant:docx-non-target-text","passed":non_target_text_ok,"weight":4,"category":"preservation","message":"non-target document text preserved"})

    semantic=[r for r in results if r.get("category")=="semantic"]
    preservation=[r for r in results if r.get("category")=="preservation"]
    se=sum(r["weight"] for r in semantic if r["passed"]); st=sum(r["weight"] for r in semantic) or 1
    pe=sum(r["weight"] for r in preservation if r["passed"]); pt=sum(r["weight"] for r in preservation)
    semantic_score=100*se/st; preservation_score=100*pe/pt if pt else (0 if missing else 100)
    interaction=evaluate_interaction(task,transcript)
    if interaction["required"]:
        score=round(.7*semantic_score+.2*preservation_score+.1*interaction["score"],2)
    else: score=round(.8*semantic_score+.2*preservation_score,2)
    file_passed=bool(results) and all(r["passed"] for r in results)
    passed=file_passed and (interaction["passed"] if enforce_interaction and interaction["required"] else True)
    return {"task_id":task["id"],"passed":passed,"file_passed":file_passed,"valid_run":not interaction["required"] or interaction.get("protocol_valid",False),"score":score,"semantic_score":round(semantic_score,2),"preservation_score":round(preservation_score,2),"interaction":interaction,"semantic_earned_weight":se,"semantic_total_weight":st,"preservation_earned_weight":pe,"preservation_total_weight":pt,"results":results}


def safe_validate(task:dict,submission:Path,bench_root:Path,transcript:str|None=None,enforce_interaction:bool=False)->dict:
    """Keep batch scoring alive when a submitted Office package is malformed.

    The raw validate function is retained for internal QA so programming errors
    still produce a traceback during reference and baseline checks.
    """
    try:
        return validate(task,submission,bench_root,transcript=transcript,enforce_interaction=enforce_interaction)
    except (zipfile.BadZipFile, KeyError, IndexError, ET.ParseError,
            etree.XMLSyntaxError, OSError, ValueError, TypeError) as exc:
        error=f"{type(exc).__name__}: {str(exc)[:200]}"
        return {
            "task_id":task["id"],"passed":False,"file_passed":False,"score":0.0,
            "semantic_score":0.0,"preservation_score":0.0,
            "interaction":evaluate_interaction(task,transcript),
            "valid_run":not task.get("private_interaction") or evaluate_interaction(task,transcript).get("protocol_valid",False),
            "semantic_earned_weight":0,"semantic_total_weight":0,
            "preservation_earned_weight":0,"preservation_total_weight":0,
            "results":[{"id":"file:unscorable","passed":False,"weight":4,
                        "category":"semantic","message":"Office package could not be scored", "actual":error}],
            "error":error,
        }


def load_task(bench_root:Path,task_id:str):
    task=json.loads((bench_root/"tasks"/task_id/"task.json").read_text(encoding="utf-8"))
    private=json.loads((bench_root/"private"/"gold"/f"{task_id}.json").read_text(encoding="utf-8"))
    task["checks"]=private["operations"]
    if "interaction" in private: task["private_interaction"]=private["interaction"]
    return task
