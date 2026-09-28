"""Lean semantic verifier for the OfficeEditBench easy tasks.

The verifier checks the requested edit, non-target Office content, and basic
file structure. It is deliberately not a pixel-perfect rendering oracle.
"""

from __future__ import annotations

import json
import zipfile
from datetime import date, datetime
from pathlib import Path

import openpyxl
from docx import Document
from pptx import Presentation


def _check(name: str, passed: bool, detail: str = "") -> dict:
    return {"name": name, "passed": bool(passed), "detail": detail}


def _safe_color(color):
    try:
        return (str(color.type), str(color.rgb) if color.type is not None and color.type == 1 else None)
    except Exception:
        return None


def _cell_signature(cell):
    # Some OOXML exporters normalize an empty error-typed cell to an ordinary
    # empty cell; neither has a visible value or formula.
    data_type = None if cell.value is None else cell.data_type
    return (cell.value, data_type, tuple(cell._style) if cell.has_style else None)


def _xlsx_structure(book):
    return [
        (
            sheet.title,
            sheet.sheet_state,
            str(sheet.freeze_panes),
            tuple(sorted(str(x) for x in sheet.merged_cells.ranges)),
            tuple(sorted((table.name, table.ref) for table in sheet.tables.values())),
            len(sheet._charts),
            len(sheet._images),
            tuple(sorted(k for k, v in sheet.row_dimensions.items() if v.hidden)),
            tuple(sorted(k for k, v in sheet.column_dimensions.items() if v.hidden)),
        )
        for sheet in book.worksheets
    ]


def _verify_xlsx(task: dict, source: Path, output: Path) -> list[dict]:
    src = openpyxl.load_workbook(source, data_only=False)
    dst = openpyxl.load_workbook(output, data_only=False)
    checks = []
    try:
        checks.append(_check("工作簿结构保持", _xlsx_structure(src) == _xlsx_structure(dst), "工作表、隐藏项、合并区域、冻结窗格及原生图表数量"))
        edits = {(e["sheet"], e["address"]): e for e in task["edits"]}
        target_errors = []
        for (sheet, address), edit in edits.items():
            if sheet not in dst.sheetnames:
                target_errors.append(f"缺少工作表 {sheet}")
                continue
            before = src[sheet][address]
            after = dst[sheet][address]
            expected = edit["value"]
            if edit["kind"] == "date":
                right = isinstance(after.value, (date, datetime)) and not isinstance(after.value, str) and after.value.date().isoformat() == expected if isinstance(after.value, datetime) else isinstance(after.value, date) and after.value.isoformat() == expected
                right = right and after.number_format == edit["number_format"] and after.data_type != "s"
            elif edit["kind"] == "formula":
                right = after.data_type == "f" and isinstance(after.value, str) and after.value.replace(" ", "").upper() == expected.replace(" ", "").upper()
            else:
                right = after.value == expected and after.data_type == before.data_type
            if not right:
                target_errors.append(f"{sheet}!{address}: 期望 {expected!r}，实际 {after.value!r}")
            if (before.has_style or after.has_style) and tuple(before._style) != tuple(after._style):
                target_errors.append(f"{sheet}!{address}: 原有格式发生变化")
        checks.append(_check("目标修改正确且类型适当", not target_errors, "; ".join(target_errors[:5])))
        collateral = []
        if src.sheetnames != dst.sheetnames:
            collateral.append("工作表名单/顺序改变")
        for sheet in src.worksheets:
            if sheet.title not in dst.sheetnames:
                continue
            other = dst[sheet.title]
            max_row = max(sheet.max_row, other.max_row)
            max_col = max(sheet.max_column, other.max_column)
            for row in sheet.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
                for cell in row:
                    if (sheet.title, cell.coordinate) in edits:
                        continue
                    if _cell_signature(cell) != _cell_signature(other[cell.coordinate]):
                        collateral.append(f"{sheet.title}!{cell.coordinate}")
                        if len(collateral) >= 5:
                            break
                if len(collateral) >= 5:
                    break
            if len(collateral) >= 5:
                break
        checks.append(_check("非目标单元格保持", not collateral, ", ".join(collateral)))
    finally:
        src.close()
        dst.close()
    return checks


def _shape_fill(shape):
    try:
        if shape.fill.type is None:
            return None
        return (str(shape.fill.type), _safe_color(shape.fill.fore_color))
    except Exception:
        return None


def _font_signature(font):
    return (font.name, font.size, font.bold, font.italic, font.underline, _safe_color(font.color))


def _shape_text_style(shape):
    if not shape.has_text_frame:
        return None
    out = []
    for paragraph in shape.text_frame.paragraphs:
        styles = []
        for run in paragraph.runs:
            signature = _font_signature(run.font)
            if not styles or styles[-1] != signature:
                styles.append(signature)
        out.append((paragraph.alignment, tuple(styles)))
    return tuple(out)


def _shape_geometry(shape):
    return (shape.shape_type, shape.left, shape.top, shape.width, shape.height, shape.rotation)


def _table_cells(shape):
    return [[cell.text for cell in row.cells] for row in shape.table.rows]


def _verify_pptx(task: dict, source: Path, output: Path) -> list[dict]:
    src = Presentation(source)
    dst = Presentation(output)
    checks = []
    edit = task["edits"][0]
    valid_structure = len(src.slides) == len(dst.slides) and all(len(a.shapes) == len(b.shapes) for a, b in zip(src.slides, dst.slides))
    checks.append(_check("幻灯片及对象结构保持", valid_structure, "页数、对象数及对象顺序"))
    if not valid_structure:
        checks.append(_check("目标修改正确", False, "对象结构已变化"))
        checks.append(_check("非目标内容保持", False, "对象结构已变化"))
        return checks
    target = None
    src_slide = src.slides[edit["slide"] - 1]
    for i, shape in enumerate(src_slide.shapes):
        if edit["kind"] == "text" and shape.has_text_frame and ((shape.text == edit["old"]) if edit.get("exact") else (edit["old"] in shape.text)):
            if target is not None:
                target = -1
                break
            target = i
        elif edit["kind"] in {"fill", "table"} and shape.name == edit["shape"]:
            target = i
            break
    if target is None or target == -1:
        checks.append(_check("目标修改正确", False, "源文件目标不唯一"))
        checks.append(_check("非目标内容保持", False, "无法定位目标"))
        return checks
    before = src_slide.shapes[target]
    after = dst.slides[edit["slide"] - 1].shapes[target]
    if edit["kind"] == "text":
        expected = before.text.replace(edit["old"], edit["new"], 1)
        target_ok = after.has_text_frame and after.text == expected and _shape_geometry(before) == _shape_geometry(after) and _shape_text_style(before) == _shape_text_style(after)
    elif edit["kind"] == "fill":
        target_ok = after.has_text_frame and after.text == before.text and _shape_geometry(before) == _shape_geometry(after) and (_shape_fill(after) or (None, (None, None)))[1] == ("RGB (1)", edit["color"].upper())
    else:
        target_ok = before.has_table and after.has_table and _shape_geometry(before) == _shape_geometry(after)
        if target_ok:
            src_cells = _table_cells(before)
            dst_cells = _table_cells(after)
            target_ok = src_cells[edit["row"]][edit["col"]] == edit["old"] and dst_cells[edit["row"]][edit["col"]] == edit["new"]
    checks.append(_check("目标修改正确", target_ok, f"{edit['kind']} @ 第{edit['slide']}页"))
    collateral = []
    for slide_i, (a_slide, b_slide) in enumerate(zip(src.slides, dst.slides), 1):
        for shape_i, (a, b) in enumerate(zip(a_slide.shapes, b_slide.shapes)):
            is_target = slide_i == edit["slide"] and shape_i == target
            if _shape_geometry(a) != _shape_geometry(b):
                collateral.append(f"第{slide_i}页对象{shape_i + 1}几何")
            if not is_target or edit["kind"] != "fill":
                if _shape_fill(a) != _shape_fill(b):
                    collateral.append(f"第{slide_i}页对象{shape_i + 1}填充")
            if a.has_text_frame != b.has_text_frame or (a.has_text_frame and not is_target and a.text != b.text):
                collateral.append(f"第{slide_i}页对象{shape_i + 1}文字")
            if a.has_text_frame and b.has_text_frame and _shape_text_style(a) != _shape_text_style(b):
                collateral.append(f"第{slide_i}页对象{shape_i + 1}文字格式")
            if a.has_table != b.has_table:
                collateral.append(f"第{slide_i}页对象{shape_i + 1}表格属性")
            elif a.has_table and b.has_table:
                ac, bc = _table_cells(a), _table_cells(b)
                if is_target and edit["kind"] == "table":
                    ac[edit["row"]][edit["col"]] = edit["new"]
                if ac != bc:
                    collateral.append(f"第{slide_i}页对象{shape_i + 1}表格内容")
            if len(collateral) >= 5:
                break
        if len(collateral) >= 5:
            break
    checks.append(_check("非目标内容保持", not collateral, ", ".join(collateral[:5])))
    return checks


def _doc_headers(doc):
    return [([p.text for p in section.header.paragraphs], [p.text for p in section.footer.paragraphs]) for section in doc.sections]


def _verify_docx(task: dict, source: Path, output: Path) -> list[dict]:
    src = Document(source)
    dst = Document(output)
    edit = task["edits"][0]
    same_structure = len(src.paragraphs) == len(dst.paragraphs) and len(src.tables) == len(dst.tables) and all((len(a.rows), len(a.columns)) == (len(b.rows), len(b.columns)) for a, b in zip(src.tables, dst.tables))
    checks = [_check("文档结构保持", same_structure, "段落、表格和行列数")]
    if not same_structure:
        checks += [_check("目标修改正确", False, "结构变化"), _check("非目标内容保持", False, "结构变化")]
        return checks
    if edit["kind"] == "paragraph":
        a, b = src.paragraphs[edit["index"]], dst.paragraphs[edit["index"]]
        target_ok = a.text == edit["old"] and b.text == edit["new"] and a.style.style_id == b.style.style_id
    else:
        a, b = src.tables[edit["table"]].cell(edit["row"], edit["col"]), dst.tables[edit["table"]].cell(edit["row"], edit["col"])
        target_ok = a.text == edit["old"] and b.text == edit["new"]
    checks.append(_check("目标修改正确", target_ok, edit["kind"]))
    collateral = []
    for i, (a, b) in enumerate(zip(src.paragraphs, dst.paragraphs)):
        if edit["kind"] == "paragraph" and i == edit["index"]:
            continue
        if a.text != b.text or a.style.style_id != b.style.style_id:
            collateral.append(f"正文段落{i + 1}")
    for ti, (ta, tb) in enumerate(zip(src.tables, dst.tables)):
        for ri, (ra, rb) in enumerate(zip(ta.rows, tb.rows)):
            for ci, (ca, cb) in enumerate(zip(ra.cells, rb.cells)):
                if edit["kind"] == "table" and (ti, ri, ci) == (edit["table"], edit["row"], edit["col"]):
                    continue
                if ca.text != cb.text:
                    collateral.append(f"表{ti + 1}行{ri + 1}列{ci + 1}")
    if _doc_headers(src) != _doc_headers(dst):
        collateral.append("页眉/页脚")
    checks.append(_check("非目标内容保持", not collateral, ", ".join(collateral[:5])))
    return checks


def verify_task(task_dir: Path, submission: Path) -> dict:
    task = json.loads((task_dir / "task.json").read_text(encoding="utf-8"))
    source = task_dir / "input" / task["input_file"]
    output = submission / task["output_file"] if submission.is_dir() else submission
    report = {"task_id": task["id"], "title": task["title"], "category": task["category"], "checks": []}
    if not output.is_file():
        report["checks"] = [_check("可读的交付文件", False, f"未找到 {output}")]
    else:
        try:
            if output.stat().st_size < 1000:
                raise ValueError("文件过小")
            with zipfile.ZipFile(output) as archive:
                bad = archive.testzip()
                if bad:
                    raise ValueError(f"ZIP CRC 失败: {bad}")
            report["checks"].append(_check("可读的交付文件", True, output.name))
            report["checks"] += {"xlsx": _verify_xlsx, "pptx": _verify_pptx, "docx": _verify_docx}[task["category"]](task, source, output)
        except Exception as exc:
            report["checks"].append(_check("可读的交付文件", False, f"{type(exc).__name__}: {exc}"))
    report["passed"] = all(check["passed"] for check in report["checks"])
    weights = {"可读的交付文件": 10, "工作簿结构保持": 10, "幻灯片及对象结构保持": 10, "文档结构保持": 10, "目标修改正确且类型适当": 70, "目标修改正确": 70, "非目标单元格保持": 10, "非目标内容保持": 10}
    report["score"] = sum(weights.get(check["name"], 0) for check in report["checks"] if check["passed"])
    return report
