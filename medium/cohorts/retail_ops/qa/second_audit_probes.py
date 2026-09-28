"""Adversarial checker audit: formula-shaped constants must not pass dynamic tasks."""

from __future__ import annotations

import json
import posixpath
import shutil
import tempfile
import zipfile
from datetime import date
from pathlib import Path
import sys

from lxml import etree


COHORT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(COHORT))
from verify_task import evaluate  # noqa: E402


def constant_formula(value):
    if isinstance(value, (int, float)):
        return f"={value}"
    if isinstance(value, str) and len(value) == 10 and value[4] == "-" and value[7] == "-":
        try:
            y, m, d = (int(part) for part in value.split("-"))
            date(y, m, d)
            return f"=DATE({y},{m},{d})"
        except ValueError:
            pass
    escaped = str(value).replace('"', '""')
    return f'=\"{escaped}\"'


def replace_formulas_without_roundtrip(path, replacements):
    """Patch only worksheet formula XML; do not normalize unrelated source cells."""
    namespaces = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "office_rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "package_rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    }
    with zipfile.ZipFile(path) as original:
        workbook = etree.fromstring(original.read("xl/workbook.xml"))
        rels = etree.fromstring(original.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {}
        for rel in rels.findall("package_rel:Relationship", namespaces):
            target = rel.get("Target")
            rid_to_target[rel.get("Id")] = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
        sheets = {}
        for sheet in workbook.findall("main:sheets/main:sheet", namespaces):
            sheets[sheet.get("name")] = rid_to_target[sheet.get(f'{{{namespaces["office_rel"]}}}id')]
        changed = {}
        for sheet_name, cell, formula in replacements:
            member = sheets[sheet_name]
            if member not in changed:
                changed[member] = etree.fromstring(original.read(member))
            nodes = changed[member].xpath(f'.//main:c[@r="{cell}"]', namespaces=namespaces)
            assert len(nodes) == 1, (sheet_name, cell)
            element = nodes[0]
            f = element.find("main:f", namespaces)
            if f is None:
                f = etree.SubElement(element, f'{{{namespaces["main"]}}}f')
            f.text = formula.lstrip("=")
            v = element.find("main:v", namespaces)
            if v is not None:
                element.remove(v)
        payload = {name: etree.tostring(root, xml_declaration=True, encoding="UTF-8") for name, root in changed.items()}
        output = path.with_suffix(".mutated.xlsx")
        with zipfile.ZipFile(output, "w") as rewritten:
            for member in original.infolist():
                rewritten.writestr(member, payload.get(member.filename, original.read(member.filename)))
    output.replace(path)


def main():
    results = []
    with tempfile.TemporaryDirectory(prefix="obm_second_audit_") as tmp:
        root = Path(tmp)
        for number in range(11, 31):
            task_id = f"OBM-{number:03d}"
            gold = json.loads((COHORT / "private" / "gold" / f"{task_id}.json").read_text())
            if gold["type"] == "approved_price" or gold.get("interaction"):
                continue
            out_dir = root / task_id
            out_dir.mkdir()
            source = COHORT / "private" / "reference" / task_id
            for file in source.iterdir():
                if file.suffix.lower() in (".xlsx", ".docx", ".txt"):
                    shutil.copy2(file, out_dir / file.name)
            path = out_dir / gold["file"]
            replacements = []
            if gold["type"] in ("monthly_net", "repeat_customers"):
                entries = gold["targets"]
                for item in entries:
                    cell = item.get("cell", item.get("count_cell"))
                    value = item.get("value", item.get("count"))
                    replacements.append((gold["sheet"], cell, constant_formula(value)))
            else:
                for item in gold["targets"]:
                    if item.get("formula_required"):
                        replacements.append((item["sheet"], item["cell"], constant_formula(item["expected"])))
            replace_formulas_without_roundtrip(path, replacements)
            report = evaluate(task_id, out_dir)
            results.append({"id": task_id, "passed": report["passed"], "failed_checks": [
                {"id": item["id"], "message": item["message"]} for item in report["results"] if not item["passed"]
            ]})
    print(json.dumps(results, ensure_ascii=False, indent=2))
    assert len(results) == 18 and all(not item["passed"] for item in results)


if __name__ == "__main__":
    main()
