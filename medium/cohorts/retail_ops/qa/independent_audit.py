#!/usr/bin/env python3
"""Independently derive gold values from user-visible input workbooks only."""

import json
import re
from collections import Counter
from datetime import timedelta
from pathlib import Path

from openpyxl import load_workbook
from docx import Document


ROOT = Path(__file__).resolve().parents[1]


def same(actual, expected):
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return abs(actual - expected) < max(0.011, abs(expected) * 1e-8)
    return actual == expected


def audit(task_id):
    gold = json.loads((ROOT / "private/gold" / f"{task_id}.json").read_text())
    workbook = load_workbook(ROOT / "tasks" / task_id / "input" / gold["file"], data_only=False, read_only=False)
    checks = []
    if task_id == "OBM-011":
        sheet = workbook["Monthly_Summary"]
        checks = [(item["cell"], sheet[item["cell"]].offset(0, -2).value - sheet[item["cell"]].offset(0, -1).value, item["value"]) for item in gold["targets"]]
    elif task_id == "OBM-012":
        approved = workbook["Approval_Record"]["B7"].value
        recorded = workbook["Audit"]["C5"].value
        checks = [("approved", approved, gold["approved_price"]), ("audit difference", approved - recorded, gold["dependent"]["expected"])]
    elif task_id == "OBM-013":
        invoices = list(workbook["Invoice_Index"].values)[1:]
        counts = Counter(row[1] for row in invoices if row[2] == "Sale")
        checks = [(item["key"], counts[item["key"]], item["count"]) for item in gold["targets"]]
    elif task_id == "OBM-014":
        cutoff = workbook["Control"]["B5"].value
        end = workbook["Control"]["B6"].value
        sheet = workbook["Alerts"]
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            active = sheet[f"C{row}"].value == "Active"
            expiry = sheet[f"D{row}"].value
            checks.append((item["cell"], "Review" if active and cutoff <= expiry <= end else "", item["expected"]))
    elif task_id == "OBM-015":
        sheet = workbook["Comparison"]
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            checks.append((item["cell"], "Comparable" if sheet[f"C{row}"].value == sheet[f"D{row}"].value else "Exclude", item["expected"]))
        checks.append(("summary", sum(sheet[f"C{r}"].value == sheet[f"D{r}"].value for r in (5, 6)), gold["dependents"][0]["expected"]))
    elif task_id == "OBM-016":
        sheet = workbook["Comparison"]
        checks = [(item["cell"], sheet[f"C{sheet[item['cell']].row}"].value, item["expected"]) for item in gold["targets"]]
    elif task_id == "OBM-017":
        sheet = workbook["Comparison"]
        checks = [(item["cell"], "N/A" if sheet[f"C{sheet[item['cell']].row}"].value == "PS" else "unexpected", item["expected"]) for item in gold["targets"]]
    elif task_id == "OBM-018":
        sheet = workbook["Conversion"]
        checks = [(item["cell"], sheet[f"C{sheet[item['cell']].row}"].value * 1000, item["expected"]) for item in gold["targets"]]
    elif task_id == "OBM-019":
        raw = workbook["State_Monthly"]
        months = {row[1]: row[5] for row in list(raw.values)[1:] if row[0] == "CA"}
        expected = {"B10": months[6], "C10": sum(months[m] for m in (4, 5, 6)), "C11": sum(months[m] for m in (5, 6, 7)), "C12": sum(months[m] for m in (6, 7, 8))}
        checks = [(item["cell"], expected[item["cell"]], item["expected"]) for item in gold["targets"]]
    elif task_id == "OBM-020":
        xbrl = list(workbook["XBRL"].values)[1:]
        def expense(date):
            return sum(row[6] for row in xbrl if row[0] == "ADVANCED MICRO DEVICES INC" and row[3] == date and row[4] == "ResearchAndDevelopmentExpense" and row[5] == "1")
        checks = [("prior single quarter", expense("20240930"), gold["targets"][0]["expected"]), ("year-over-year", expense("20250930") / expense("20240930") - 1, gold["dependents"][0]["expected"])]
    elif task_id == "OBM-021":
        facts = list(workbook["XBRL"].values)[1:]
        def fact(tag):
            return sum(row[6] for row in facts if row[0] == "ADVANCED MICRO DEVICES INC" and row[3] == "20250930" and row[4] == tag and row[5] == "0")
        assets = fact("AssetsCurrent") / 1000
        receivables = fact("AccountsReceivableNetCurrent") / 1000
        checks = [("assets in thousands", assets, gold["targets"][0]["expected"]), ("receivables ratio", receivables / assets, gold["dependents"][0]["expected"])]
    elif task_id == "OBM-022":
        sheet = workbook["Flight_Review"]
        statuses = []
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            status = "Cancelled" if sheet[f"D{row}"].value == "Yes" else "Late" if sheet[f"C{row}"].value >= 15 else "On time"
            statuses.append(status)
            checks.append((item["cell"], status, item["expected"]))
        checks.append(("late count", statuses.count("Late"), gold["dependents"][0]["expected"]))
    elif task_id == "OBM-023":
        flights = list(workbook["Flights"].values)[1:]
        checks = [("UA flights", sum(row[3] == "UA" for row in flights), gold["targets"][0]["expected"]), ("UA late", sum(row[3] == "UA" and row[5] == "Late" for row in flights), gold["targets"][1]["expected"])]
    elif task_id == "OBM-024":
        sheet = workbook["Growth_Review"]
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            current, prior = sheet[f"C{row}"].value, sheet[f"D{row}"].value
            result = "N/A" if current is None or prior is None else current / prior - 1
            checks.append((item["cell"], result, item["expected"]))
    elif task_id == "OBM-025":
        years = {row[0]: row[1] for row in list(workbook["Available_Years"].values)[1:]}
        gdp = {(row[0], row[2]): row[3] for row in list(workbook["GDP_Source"].values)[1:]}
        sheet = workbook["Brief_Extract"]
        for item in gold["targets"]:
            code = sheet[f"A{sheet[item['cell']].row}"].value
            checks.append((item["cell"], years[code], item["expected"]))
        for item in gold["dependents"]:
            code = sheet[f"A{sheet[item['cell']].row}"].value
            checks.append((item["cell"], gdp[(code, years[code])], item["expected"]))
    elif task_id == "OBM-026":
        price = next(row[6] for row in list(workbook["State_Monthly"].values)[1:] if row[0] == "CA" and row[1] == 6)
        kwh = workbook["Cost_Estimate"]["B5"].value
        checks = [("price", price, gold["targets"][0]["expected"]), ("linked price", price, gold["dependents"][0]["expected"]), ("USD cost", kwh * price / 100, gold["dependents"][1]["expected"])]
    elif task_id == "OBM-027":
        sheet = workbook["Review_Calendar"]
        control = workbook["Control"]
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            result = (control["B5"].value + timedelta(days=60)).date().isoformat() if sheet[f"B{row}"].value == control["B6"].value and sheet[f"C{row}"].value > 0 else ""
            checks.append((item["cell"], result, item["expected"]))
    elif task_id == "OBM-028":
        refunds = list(workbook["RefundLines"].values)[1:]
        sheet = workbook["Monthly_Close"]
        for item in gold["targets"]:
            row = sheet[item["cell"]].row
            month = sheet[f"A{row}"].value
            deduction = -sum(line[2] for line in refunds if line[0] == month)
            checks.append((item["cell"], deduction, item["expected"]))
        for item in gold["dependents"]:
            row = sheet[item["cell"]].row
            month = sheet[f"A{row}"].value
            net = sheet[f"B{row}"].value + sum(line[2] for line in refunds if line[0] == month)
            checks.append((item["cell"], net, item["expected"]))
    elif task_id == "OBM-029":
        # The final date is deliberately absent from the initial file. Derive it
        # from the fixed user reply, the same way a participating agent must.
        reply = (ROOT / "private/followup/OBM-029.md").read_text()
        final_date = re.search(r"\b\d{4}-\d{2}-\d{2}\b", reply).group()
        checks = [("approved final date", final_date, gold["targets"][0]["expected"]), ("draft approval field", final_date, gold["targets"][1]["expected"])]
    elif task_id == "OBM-030":
        sheet = workbook["Monthly_Close"]
        net = sheet["B6"].value - sheet["C6"].value
        expected = gold["extra_docx"]["expected_amount"]
        original = Document(ROOT / "tasks/OBM-030/input/operating_memo.docx")
        old = [p.text for p in original.paragraphs if p.text.startswith("January 2010 net sales")]
        checks = [("January net", net, gold["targets"][0]["expected"]), ("memo corrected amount", f"£{net:,.2f}", expected), ("one original target sentence", len(old), 1), ("original amount present", gold["extra_docx"]["old_amount"] in old[0], True)]
    workbook.close()
    bad = [(label, actual, expected) for label, actual, expected in checks if not same(actual, expected)]
    if bad:
        raise AssertionError(f"{task_id} independent mismatches: {bad}")
    return len(checks)


if __name__ == "__main__":
    for number in range(11, 31):
        task_id = f"OBM-{number:03d}"
        print(task_id, f"{audit(task_id)} independent expected values matched")
