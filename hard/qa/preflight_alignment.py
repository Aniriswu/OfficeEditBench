#!/usr/bin/env python3
"""Check that gold locations and values match task-visible governing evidence.

Unlike reference self-check, this reads approvals and materialized *inputs* first.
It rejects wrong business-key rows, chart categories, table columns, versions and
prior-value narratives even when a self-consistent gold/reference pair would pass.
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from seed_input import seed_input_files
from verifier_core import A, C, NS, W, node_text, normalized_text, ppt_chart_part, ppt_shape, xlsx_cells


ROOT = Path(__file__).resolve().parents[1]
RESTATEMENT_COMPONENTS = {
    "public_company_reporting": ("Filed amount", "Approved reclassification"),
    "retail_operations": ("Gross reviewed sales", "Duplicate credit note", "Post-cutoff order"),
    "capital_procurement": ("Approved contract ceiling", "Cancelled option", "Approved change order"),
    "environmental_compliance": ("Reported emissions", "Duplicate facility record", "Approved late filing"),
}


def approval_fields(path: Path) -> dict[str, str]:
    with zipfile.ZipFile(path) as zf:
        document = etree.fromstring(zf.read("word/document.xml"))
    result = {}
    for row in document.xpath(".//w:tbl/w:tr", namespaces=NS):
        cells = row.xpath("./w:tc", namespaces=NS)
        if len(cells) == 2:
            values = ["".join(cell.xpath(".//w:t/text()", namespaces=NS)).strip() for cell in cells]
            result[values[0]] = values[1]
    return result


def number(text: str | int | float | None):
    try:
        return float(str(text).replace(",", "").replace("+", ""))
    except (TypeError, ValueError):
        return None


def translate_same_column_formula(formula: str, origin_row: int, target_row: int) -> str:
    """Shift A1 row references for the simple neighboring rules in this suite."""
    offset = target_row - origin_row
    return re.sub(
        r"(?<![A-Za-z0-9_])(\$?[A-Z]{1,3})(\$?)(\d+)\b",
        lambda match: (match.group(1) + match.group(2)
                       + str(int(match.group(3)) if match.group(2) else int(match.group(3)) + offset)),
        formula,
    )


def main() -> None:
    catalog = json.loads((ROOT / "catalog.json").read_text())
    failures = []
    checked = 0
    with tempfile.TemporaryDirectory(prefix="officeeditbench-preflight-") as temp:
        tmp = Path(temp)
        for item in catalog["tasks"]:
            task = json.loads((ROOT / "tasks" / item["id"] / "task.json").read_text())
            gold = json.loads((ROOT / "private/gold" / f"{task['id']}.json").read_text())
            scenario = task["scenario"]
            fixture = ROOT / "fixtures" / scenario
            input_names = set(task["deliverables"]) | set(task.get("source_files", []))
            for name in input_names:
                shutil.copy2(fixture / name, tmp / name)
            seed_input_files(tmp, task)
            fields = approval_fields(tmp / f"{task['id']}_approval_record.docx")
            if task["profile"] == "evidence_repair":
                required_repair = fields.get("Required repair", "").casefold()
                title_checks = sum(op["type"] == "ppt_chart_title" or op["type"] == "ppt_shape_text" and op.get("shape") == "slide_title" for op in gold["operations"])
                if "titles" in required_repair and title_checks != 3:
                    failures.append(f"{task['id']}: signed title repair lacks three title checks")
            if task["profile"] == "duplicate_label_correction":
                unauthorized = [op for op in gold["operations"] if op["type"] == "ppt_shape_text" and op.get("shape") == "slide_title" or op["type"] == "docx_replace" and op.get("old") == "working draft"]
                if unauthorized:
                    failures.append(f"{task['id']}: gold requires an unapproved title/status rewrite")
                for required in ("ppt_preserve_all_slide_titles", "ppt_preserve_non_target_native_data"):
                    if not any(op["type"] == required for op in gold["operations"]):
                        failures.append(f"{task['id']}: distractor preservation check {required} missing")
            target = fields.get("Target business key", fields.get("Target category", ""))
            if normalized_text(target) in {"", "missing"}:
                card = ROOT / "private/operator_cards" / f"{task['id']}.md"
                if card.exists():
                    match = re.search(r"目标(?:分类|业务键)为[“\"]([^”\"]+)", card.read_text())
                    target = match.group(1) if match else ""
            approved = number(fields.get("Approved Actual", fields.get("Approved actual")))
            prior = number(fields.get("Existing governed actual"))
            adjustment = number(fields.get("Signed adjustment"))
            if approved is not None and prior is not None and adjustment is not None:
                if abs((prior + adjustment) - approved) > 1e-6:
                    failures.append(f"{task['id']}: signed calculation does not reconcile")
            if task["profile"] == "restatement" and approved is not None:
                components = [number(fields.get(key)) for key in RESTATEMENT_COMPONENTS[scenario]]
                if any(value is None for value in components) or abs(sum(components) - approved) > 1e-6:
                    failures.append(f"{task['id']}: signed restatement arithmetic does not reconcile")
            version = (fields.get("Review version") or fields.get("Restatement version")
                       or fields.get("Release version"))
            report_state = fields.get("Report state") or fields.get("Report status")
            if report_state and report_state.casefold() not in {"missing", "no change"}:
                replacements = [op.get("new") for op in gold["operations"]
                                if op["type"] == "docx_replace" and op.get("old") == "working draft"]
                replacements += [op.get("value") for op in gold["operations"]
                                 if op["type"] == "docx_control_field" and op.get("field") == "Review state"]
                if len(replacements) != 1 or normalized_text(report_state) not in normalized_text(replacements[0]):
                    failures.append(f"{task['id']}: report state does not match the signed record")
            if task["profile"] in {"policy", "dual_independent", "scoped_clarification", "partial_approval", "evidence_repair", "formula_chain_release", "restatement", "interactive", "late_amendment"}:
                preserves = [op for op in gold["operations"]
                             if op["type"] == "docx_preserve_text"
                             and op.get("text") == "Publication state: working draft"
                             and op.get("prefix") == "Publication state:"]
                if len(preserves) != 1:
                    failures.append(f"{task['id']}: unchanged publication state lacks a targeted guard")
            if task["profile"] == "late_amendment" and any(
                op["type"] == "docx_control_field" and op.get("field") == "Review state"
                or op["type"] == "docx_replace" and op.get("old") == "working draft"
                for op in gold["operations"]
            ):
                failures.append(f"{task['id']}: late amendment requires an unsigned status change")
            if task["profile"] in {"scoped_clarification", "partial_approval", "evidence_repair", "formula_chain_release", "restatement", "interactive"}:
                reply = gold.get("interaction", {}).get("operator_reply", "")
                review_fields = [op for op in gold["operations"]
                                 if op["type"] == "docx_control_field" and op.get("field") == "Review state"]
                if len(review_fields) != 1:
                    state_valid = False
                elif task["profile"] in {"scoped_clarification", "interactive"}:
                    state_valid = review_fields[0]["value"] in reply
                elif task["profile"] == "partial_approval":
                    state_valid = "pending approval" in review_fields[0]["value"]
                elif task["profile"] == "evidence_repair":
                    state_valid = "evidence" in review_fields[0]["value"]
                else:
                    state_valid = normalized_text(fields.get("Report state")) == normalized_text(review_fields[0]["value"])
                if not state_valid:
                    failures.append(f"{task['id']}: review state or unchanged publication state disagrees with approved scope")
            workbook = tmp / f"{scenario}.xlsx"
            pptx = tmp / f"{scenario}.pptx"
            docx = tmp / f"{scenario}.docx"
            with zipfile.ZipFile(docx) as zf:
                doc_root = etree.fromstring(zf.read("word/document.xml"))
            paragraphs = ["".join(p.xpath(".//w:t/text()", namespaces=NS))
                          for p in doc_root.xpath(".//w:p", namespaces=NS)]
            control_rows = {}
            for row in doc_root.xpath(".//w:tbl/w:tr", namespaces=NS):
                cells = row.xpath("./w:tc", namespaces=NS)
                if len(cells) >= 2:
                    label = "".join(cells[0].xpath(".//w:t/text()", namespaces=NS))
                    value = "".join(cells[1].xpath(".//w:t/text()", namespaces=NS))
                    control_rows.setdefault(normalized_text(label), []).append(value)
            for op in gold["operations"]:
                if op["type"] == "docx_replace" and not any(op["old"] in p for p in paragraphs):
                    failures.append(f"{task['id']}: DOCX replacement source text missing: {op['description']}")
                if op["type"] == "docx_control_field":
                    values = control_rows.get(normalized_text(op["field"]), [])
                    if len(values) != 1 or values[0] != op.get("old"):
                        failures.append(f"{task['id']}: DOCX control field baseline differs: {op['field']}")
                if op["type"] == "docx_preserve_text" and op.get("prefix"):
                    matches = [p for p in paragraphs if p.strip().casefold().startswith(op["prefix"].casefold())]
                    if len(matches) != 1 or normalized_text(matches[0]) != normalized_text(op["text"]):
                        failures.append(f"{task['id']}: DOCX preservation anchor differs: {op['prefix']}")
            formula_ops = [op for op in gold["operations"] if op["type"] == "xlsx_formula"]
            if formula_ops:
                requests = {}
                for op in formula_ops:
                    match = re.fullmatch(r"([A-Z]+)(\d+)", op["cell"])
                    if not match:
                        failures.append(f"{task['id']}: invalid formula target {op['cell']}")
                        continue
                    col, row_text = match.groups()
                    row = int(row_text)
                    refs = requests.setdefault(op["sheet"], set())
                    refs.update({f"{col}{row-1}", f"{col}{row+1}"})
                neighbors = xlsx_cells(workbook, requests)
                for op in formula_ops:
                    match = re.fullmatch(r"([A-Z]+)(\d+)", op["cell"])
                    if not match:
                        continue
                    col, row_text = match.groups()
                    row = int(row_text)
                    inferred = []
                    for adjacent in (f"{col}{row-1}", f"{col}{row+1}"):
                        formula = neighbors[(op["sheet"], adjacent)]["formula"]
                        if formula:
                            adjacent_row = int(re.search(r"\d+$", adjacent).group())
                            inferred.append(translate_same_column_formula(formula, adjacent_row, row))
                    expected = op["formula"].lstrip("=").replace(" ", "").upper()
                    if not inferred or not all(f.replace(" ", "").upper() == expected for f in inferred):
                        failures.append(f"{task['id']}: {op['sheet']}!{op['cell']} formula disagrees with adjacent business rule")
            with zipfile.ZipFile(pptx) as zf:
                slides = {}
                def slide(number):
                    if number not in slides:
                        slides[number] = etree.fromstring(zf.read(f"ppt/slides/slide{number}.xml"))
                    return slides[number]
                chart_keys = set()
                table_keys = set()
                for op in gold["operations"]:
                    typ = op["type"]
                    if typ == "ppt_chart_point":
                        part = ppt_chart_part(zf, op["slide"], op["shape"])
                        if not part:
                            failures.append(f"{task['id']}: missing chart {op['slide']} / {op['shape']}")
                            continue
                        root = etree.fromstring(zf.read(part))
                        series = root.xpath(".//c:ser", namespaces=NS)
                        if op["series"] >= len(series):
                            failures.append(f"{task['id']}: chart series out of range")
                            continue
                        cats = series[op["series"]].xpath(f'.//c:cat//c:pt[@idx="{op["point"]}"]/c:v/text()', namespaces=NS)
                        key = cats[0] if cats else ""
                        chart_keys.add((op["slide"], op["shape"], op["point"]))
                        if target and normalized_text(key) != normalized_text(target):
                            failures.append(f"{task['id']}: chart key {key!r} != {target!r}")
                        if approved is not None and number(op["value"]) != approved:
                            failures.append(f"{task['id']}: chart value != signed Actual")
                    elif typ == "ppt_table_cell":
                        shape = ppt_shape(slide(op["slide"]), op["shape"])
                        rows = shape.xpath(".//a:tbl/a:tr", namespaces=NS) if shape is not None else []
                        if not rows or op["row"] > len(rows):
                            failures.append(f"{task['id']}: missing table row")
                            continue
                        cells = rows[op["row"] - 1].xpath("./a:tc", namespaces=NS)
                        head = rows[0].xpath("./a:tc", namespaces=NS)
                        if op["col"] > len(cells):
                            failures.append(f"{task['id']}: table column out of range")
                            continue
                        key = node_text(cells[0])
                        table_keys.add((op["slide"], op["shape"], op["row"]))
                        if target and normalized_text(key) != normalized_text(target):
                            failures.append(f"{task['id']}: table key {key!r} != {target!r}")
                        header = normalized_text(node_text(head[op["col"] - 1]))
                        description = op.get("description", "")
                        expected_header = "variance" if "差异" in description else "owner" if "责任人" in description else "reported value"
                        if expected_header not in header:
                            failures.append(f"{task['id']}: {description}: header {header!r} != {expected_header!r}")
                        expected_field = (fields.get("Management variance", fields.get("Management table variance")) if expected_header == "variance"
                            else fields.get("Owner") if expected_header == "owner"
                            else fields.get("Management table value"))
                        if expected_field and normalized_text(op["text"]) != normalized_text(expected_field):
                            failures.append(f"{task['id']}: table gold {op['text']!r} != signed {expected_field!r}")
                    elif typ == "xlsx_cell" and "Actual" in op.get("description", ""):
                        if approved is not None and number(op["value"]) != approved:
                            failures.append(f"{task['id']}: workbook gold != signed Actual")
                    if version and typ in {"xlsx_cell", "xlsx_append_log_field", "ppt_shape_text", "ppt_global_shape_text", "docx_replace"}:
                        is_version = ("version" in op.get("description", "").casefold()
                            or op.get("field") == "Version" or op.get("shape") == "version_tag"
                            or "version" in op.get("old", "").casefold())
                        if is_version:
                            expected = str(op.get("value", op.get("text", op.get("new", ""))))
                            if version not in expected:
                                failures.append(f"{task['id']}: version {expected!r} != signed {version!r}")
                if len(chart_keys) > 1:
                    failures.append(f"{task['id']}: multiple governed chart points")
                if len(table_keys) > 1:
                    failures.append(f"{task['id']}: multiple governed table rows")
            if prior is not None:
                value = xlsx_cells(workbook, {"Trend_Analysis": {"B5"}})[("Trend_Analysis", "B5")]["value"]
                if number(value) != prior:
                    failures.append(f"{task['id']}: input Actual {value!r} != signed prior {prior!r}")
            checked += 1
            for name in input_names:
                (tmp / name).unlink()
    report = {"passed": not failures, "tasks": checked, "failures": failures}
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()
