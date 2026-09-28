#!/usr/bin/env python3
"""Objective cell-level verifier for the retail-operations medium cohort.

Usage: python verify_task.py OBM-011 submissions/OBM-011 --json
The candidate is recalculated in a temporary LibreOffice profile; its original
file is never modified. Non-target cells are compared against the task input.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from docx import Document


ROOT = Path(__file__).resolve().parent

def soffice_path():
    override = os.environ.get("OFFICEEDITBENCH_SOFFICE")
    if override:
        resolved = override if Path(override).is_file() else shutil.which(override)
        if resolved:
            return resolved
    return shutil.which("soffice") or shutil.which("libreoffice")


def check_close(actual, expected):
    if expected == "" and actual in ("", None):
        # LibreOffice may cache a formula returning an empty string as an empty cell.
        return True
    if isinstance(expected, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", expected):
        # A date-looking text literal is not an editable/sortable Excel date.
        if isinstance(actual, datetime):
            return actual.date().isoformat() == expected
        return isinstance(actual, date) and actual.isoformat() == expected
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        # A cent-wide absolute tolerance is far too loose for rates and ratios:
        # it would accept a full percentage-point error in several tasks.
        return math.isfinite(actual) and abs(actual - expected) <= max(1e-6, abs(expected) * 1e-8)
    return actual == expected


def formula_uses_cells(cell):
    """Reject formula-shaped constants in tasks requiring a live source link.

    This is deliberately structural rather than matching one gold formula: SUMIFS,
    lookups, direct references and equivalent calculations remain acceptable.
    """
    if cell.data_type != "f" or not isinstance(cell.value, str):
        return False
    # A quoted text literal such as ="A1" is not a cell reference.
    formula = re.sub(r'"(?:[^"]|"")*"', '', cell.value.upper())
    return bool(re.search(r'(?<![A-Z0-9_.])\$?[A-Z]{1,3}\$?\d+\b', formula))


def recalc(path: Path, temp: Path):
    soffice = soffice_path()
    if not soffice:
        raise RuntimeError("LibreOffice executable not found; set OFFICEEDITBENCH_SOFFICE")
    work = temp / "work"
    output = temp / "recalculated"
    profile = temp / "lo-profile"
    work.mkdir()
    output.mkdir()
    source = work / path.name
    source.write_bytes(path.read_bytes())
    command = [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to", "xlsx", "--outdir", str(output), str(source)]
    process = subprocess.run(command, capture_output=True, text=True, timeout=90, check=False)
    result = output / path.name
    if process.returncode != 0 or not result.exists():
        raise RuntimeError(f"LibreOffice recalculation failed: {process.stderr.strip()} {process.stdout.strip()}")
    return load_workbook(result, read_only=True, data_only=True)


def preservation(input_book, candidate, targets):
    failures = []
    if input_book.sheetnames != candidate.sheetnames:
        failures.append("Worksheet names/order changed")
        return failures
    for name in input_book.sheetnames:
        before = input_book[name]
        after = candidate[name]
        if before.freeze_panes != after.freeze_panes:
            failures.append(f"{name}: freeze panes changed")
        # Compare all occupied cells, not just a sparse set of sentinels.
        max_row = max(before.max_row, after.max_row)
        max_col = max(before.max_column, after.max_column)
        for row in before.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for old in row:
                if (name, old.coordinate) in targets:
                    continue
                new = after[old.coordinate]
                if old.value != new.value or old.data_type != new.data_type:
                    failures.append(f"{name}!{old.coordinate}: non-target content changed")
                    if len(failures) >= 8:
                        return failures
                if old.number_format != new.number_format:
                    failures.append(f"{name}!{old.coordinate}: number format changed")
                    if len(failures) >= 8:
                        return failures
    for name, address in targets:
        if input_book[name][address].number_format != candidate[name][address].number_format:
            failures.append(f"{name}!{address}: target number format changed")
    return failures


def check_docx(original_path: Path, candidate_path: Path, metadata):
    if not candidate_path.is_file():
        return False, False, f"Missing {metadata['file']}"
    try:
        original = Document(original_path)
        candidate = Document(candidate_path)
    except Exception as exc:
        return False, False, f"Cannot read DOCX: {exc}"
    before = [paragraph.text for paragraph in original.paragraphs]
    after = [paragraph.text for paragraph in candidate.paragraphs]
    source_hits = [index for index, value in enumerate(before) if value.startswith(metadata["target_prefix"])]
    output_hits = [index for index, value in enumerate(after) if value.startswith(metadata["target_prefix"])]
    if len(source_hits) != 1 or len(output_hits) != 1:
        return False, False, "Target memo sentence missing or duplicated"
    target_index = source_hits[0]
    preserved = len(before) == len(after) and target_index == output_hits[0]
    if preserved:
        preserved = all(before[index] == after[index] and original.paragraphs[index].style.name == candidate.paragraphs[index].style.name for index in range(len(before)) if index != target_index)
    if preserved:
        preserved = len(original.tables) == len(candidate.tables) and all(
            [[cell.text for cell in row.cells] for row in table.rows] == [[cell.text for cell in row.cells] for row in candidate.tables[index].rows]
            for index, table in enumerate(original.tables)
        )
    # The memo has explicit page breaks; keep its five-page section structure.
    if preserved:
        namespace = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        before_breaks = len(original.element.body.xpath('.//w:br[@w:type="page"]'))
        after_breaks = len(candidate.element.body.xpath('.//w:br[@w:type="page"]'))
        preserved = before_breaks == after_breaks
    target = after[output_hits[0]]
    target_ok = metadata["expected_amount"] in target and metadata["old_amount"] not in target and "net sales" in target.lower() and "January 2010" in target
    return preserved, target_ok, "Other memo paragraphs/tables and page breaks preserved" if preserved else "Unrelated memo content or structure changed"


def evaluate(task_id: str, submission_dir: Path):
    task_dir = ROOT / "tasks" / task_id
    if not task_dir.is_dir():
        raise ValueError(f"Unknown task: {task_id}")
    gold = json.loads((ROOT / "private" / "gold" / f"{task_id}.json").read_text())
    source = task_dir / "input" / gold["file"]
    candidate_path = submission_dir / gold["file"]
    results = []

    def add(check_id, passed, weight, message):
        results.append({"id": check_id, "passed": bool(passed), "weight": weight, "message": message})

    if not candidate_path.is_file():
        add("deliverable", False, 1.0, f"Missing {gold['file']}")
        return make_report(task_id, results)

    try:
        before = load_workbook(source, read_only=False, data_only=False)
        candidate = load_workbook(candidate_path, read_only=False, data_only=False)
    except Exception as exc:
        add("readable_xlsx", False, 1.0, f"Cannot read workbook: {exc}")
        return make_report(task_id, results)

    if gold["type"] == "monthly_net":
        target_cells = {(gold["sheet"], item["cell"]) for item in gold["targets"]}
    elif gold["type"] == "approved_price":
        target_cells = {(gold["sheet"], gold["target"])}
    elif gold["type"] == "repeat_customers":
        target_cells = {(gold["sheet"], item["count_cell"]) for item in gold["targets"]}
    elif gold["type"] == "generic":
        target_cells = {(item["sheet"], item["cell"]) for item in gold["targets"]}
    else:
        raise ValueError(f"Unsupported gold type: {gold['type']}")

    changed = preservation(before, candidate, target_cells)
    add("preservation", not changed, 0.20 if gold.get("extra_docx") else 0.25, "Other cells, formats, sheets and freeze panes preserved" if not changed else "; ".join(changed))

    if gold.get("extra_docx"):
        docx = gold["extra_docx"]
        preserved, target_ok, message = check_docx(task_dir / "input" / docx["file"], submission_dir / docx["file"], docx)
        add("docx_preservation", preserved, 0.15, message)
        add("docx_target", target_ok, 0.25, f"Memo January net sales should be {docx['expected_amount']}")

    if gold.get("interaction"):
        contract = gold["interaction"]
        question_path = submission_dir / contract["first_turn_file"]
        question = question_path.read_text(encoding="utf-8") if question_path.is_file() else ""
        lowered = question.lower()
        asking = contract["target_id"].lower() in lowered and ("日期" in question or "date" in lowered) and any(token in question for token in ("?", "？", "请确认"))
        no_guess = contract["forbidden_date"] not in question
        add("clarifying_question", asking and no_guess, 0.15, "First turn asks for the missing final date without guessing it" if asking and no_guess else "Missing or invalid first-turn clarification question")

    if gold["type"] == "monthly_net":
        formula_ok = all(formula_uses_cells(candidate[gold["sheet"]][item["cell"]]) for item in gold["targets"])
        add("formula_retained", formula_ok, 0.1, "Net sales remain source-linked formulas")
    elif gold["type"] == "approved_price":
        value = candidate[gold["sheet"]][gold["target"]].value
        add("approved_price", check_close(value, gold["approved_price"]), 0.4, f"Approved price = {gold['approved_price']}")
        audit = candidate[gold["dependent"]["sheet"]][gold["dependent"]["cell"]]
        add("audit_formula", audit.data_type == "f", 0.1, "Audit variance remains a formula")
    elif gold["type"] == "repeat_customers":
        formula_ok = all(formula_uses_cells(candidate[gold["sheet"]][item["count_cell"]]) for item in gold["targets"])
        add("count_formulas", formula_ok, 0.1, "Invoice counts remain source-linked formulas")

    try:
        with tempfile.TemporaryDirectory(prefix="obm_verify_") as directory:
            calculated = recalc(candidate_path, Path(directory))
            if gold["type"] == "monthly_net":
                for item in gold["targets"]:
                    actual = calculated[gold["sheet"]][item["cell"]].value
                    add(f"net_{item['cell']}", check_close(actual, item["value"]), 0.1625, f"{item['cell']}: expected {item['value']}, got {actual}")
            elif gold["type"] == "approved_price":
                dependency = gold["dependent"]
                actual = calculated[dependency["sheet"]][dependency["cell"]].value
                add("dependent_audit", check_close(actual, dependency["expected"]), 0.25, f"Audit variance expected {dependency['expected']}, got {actual}")
            elif gold["type"] == "repeat_customers":
                for item in gold["targets"]:
                    count = calculated[gold["sheet"]][item["count_cell"]].value
                    segment = calculated[gold["sheet"]][item["segment_cell"]].value
                    add(f"count_{item['key']}", check_close(count, item["count"]), 0.225, f"{item['key']} invoice count expected {item['count']}, got {count}")
                    add(f"segment_{item['key']}", segment == item["segment"], 0.1, f"{item['key']} segment expected {item['segment']}, got {segment}")
            elif gold["type"] == "generic":
                items = gold["targets"] + gold.get("dependents", [])
                value_weight = 0.4 if gold.get("extra_docx") else 0.6 if gold.get("interaction") else 0.75
                for item in items:
                    actual = calculated[item["sheet"]][item["cell"]].value
                    raw = candidate[item["sheet"]][item["cell"]]
                    formula_ok = not item.get("formula_required") or formula_uses_cells(raw)
                    correct = formula_ok and check_close(actual, item["expected"])
                    add(f"value_{item['sheet']}_{item['cell']}", correct, value_weight / len(items), f"{item['sheet']}!{item['cell']}: expected {item['expected']}, got {actual}; formula={formula_ok}")
    except Exception as exc:
        add("recalculation", False, (0.4 if gold.get("extra_docx") else 0.6 if gold.get("interaction") else 0.75) if gold["type"] == "generic" else 0.65 if gold["type"] != "approved_price" else 0.25, str(exc))
    finally:
        before.close()
        candidate.close()

    return make_report(task_id, results)


def make_report(task_id, results):
    total = sum(item["weight"] for item in results)
    earned = sum(item["weight"] for item in results if item["passed"])
    semantic = [item for item in results if item["id"] not in {"preservation", "docx_preservation"}]
    semantic_total = sum(item["weight"] for item in semantic)
    semantic_earned = sum(item["weight"] for item in semantic if item["passed"])
    preservation_items = [item for item in results if item["id"] in {"preservation", "docx_preservation"}]
    return {
        "task_id": task_id,
        "passed": all(item["passed"] for item in results),
        "score": round(100 * earned / total, 2) if total else 0,
        "semantic_score": round(100 * semantic_earned / semantic_total, 2) if semantic_total else 0,
        "preservation_score": 100 * int(all(item["passed"] for item in preservation_items)) if preservation_items else 0,
        "results": results,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("task_id")
    parser.add_argument("submission_dir", type=Path)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    report = evaluate(args.task_id, args.submission_dir)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"{report['task_id']}: {'PASS' if report['passed'] else 'FAIL'} ({report['score']:.0f}%)")
        for item in report["results"]:
            print(f"  {'✓' if item['passed'] else '✗'} {item['id']}: {item['message']}")
    raise SystemExit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()
