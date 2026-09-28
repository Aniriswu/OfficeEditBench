#!/usr/bin/env python3
"""Negative controls for verifier loopholes, independent of agent submissions.

These are not proof that a reference answer is business-correct. That is covered
separately by preflight_alignment.py and a manual solve from task-visible inputs.
"""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from patch_office import patch_docx, patch_files, patch_pptx, patch_xlsx
from seed_input import seed_input_files
from verifier_core import evaluate_interaction, load_task, safe_validate, validate


def reference(task_id: str, destination: Path):
    task = load_task(ROOT, task_id)
    destination.mkdir()
    for name in task["deliverables"]:
        shutil.copy2(ROOT / "fixtures" / task["scenario"] / name, destination / name)
    seed_input_files(destination, task)
    patch_files(destination, task)
    return task


def variant(source: Path, destination: Path, task: dict):
    destination.mkdir()
    for name in task["deliverables"]:
        shutil.copy2(source / name, destination / name)


def failed_ids(task: dict, path: Path) -> set[str]:
    report = validate(task, path, ROOT)
    return {row["id"] for row in report["results"] if not row["passed"]}


def main() -> None:
    cases = []
    with tempfile.TemporaryDirectory(prefix="officeeditbench-adversarial-") as temp:
        tmp = Path(temp)
        retail = reference("OBW4-050", tmp / "retail_reference")
        assert not failed_ids(retail, tmp / "retail_reference")
        dest = tmp / "missing_document_deliverable"
        dest.mkdir()
        for name in retail["deliverables"]:
            if not name.endswith(".docx"):
                shutil.copy2(tmp / "retail_reference" / name, dest / name)
        partial = validate(retail, dest, ROOT)
        cases.append({"case": dest.name,
                      "rejected": not partial["passed"] and partial["semantic_score"] < 100
                      and partial["preservation_score"] < 100,
                      "failed_checks": sorted(r["id"] for r in partial["results"] if not r["passed"])})
        assert cases[-1]["rejected"]
        for label, op, expected_prefix in [
            ("unauthorized_slide_title",
             {"type": "ppt_shape_text", "slide": 1, "shape": "slide_title", "text": "Unauthorized rewrite"},
             "ppt:"),
            ("wrong_same_label_distractor",
             {"type": "ppt_chart_point", "slide": 33, "shape": "trend_chart_33", "series": 0, "point": 0, "value": 999},
             "ppt:"),
            ("wrong_governed_chart_point",
             {"type": "ppt_chart_point", "slide": 33, "shape": "trend_chart_33", "series": 0, "point": 1, "value": 999},
             "ppt:"),
        ]:
            dest = tmp / label
            variant(tmp / "retail_reference", dest, retail)
            patch_pptx(dest / "retail_operations.pptx", [op])
            failures = failed_ids(retail, dest)
            cases.append({"case": label, "rejected": bool(failures), "failed_checks": sorted(failures)})
            assert any(check.startswith(expected_prefix) for check in failures), label

        dest = tmp / "off_target_workbook_cell"
        variant(tmp / "retail_reference", dest, retail)
        patch_xlsx(dest / "retail_operations.xlsx", [{
            "type":"xlsx_cell","sheet":"Trend_Analysis","cell":"B6","value":123456}])
        failures = failed_ids(retail, dest)
        cases.append({"case": dest.name,
                      "rejected": "invariant:xlsx-non-target-cells" in failures,
                      "failed_checks": sorted(failures)})
        assert "invariant:xlsx-non-target-cells" in failures

        public = reference("OBW4-002", tmp / "public_reference")
        assert not failed_ids(public, tmp / "public_reference")
        dest = tmp / "new_docx_phrase_without_removing_old"
        variant(tmp / "public_reference", dest, public)
        patch_docx(dest / "public_company_reporting.docx", [{
            "type": "docx_replace", "old": "Version 2026.09-R1A",
            "new": "Version 2026.09-R1A; legacy Version 2026.09-R1", "count": 1,
        }])
        failures = failed_ids(public, dest)
        cases.append({"case": dest.name, "rejected": bool(failures), "failed_checks": sorted(failures)})
        assert any(check.startswith("docx:") for check in failures)

        scoped = reference("OBW4-044", tmp / "scoped_reference")
        assert not failed_ids(scoped, tmp / "scoped_reference")
        dest = tmp / "review_state_in_wrong_location"
        variant(tmp / "scoped_reference", dest, scoped)
        patch_docx(dest / "environmental_compliance.docx", [
            {"type":"docx_control_field","field":"Review state",
             "old":"clarified adjustment incorporated; internal review","value":"Working draft"},
            {"type":"docx_replace","old":"Prepared for the monthly",
             "new":"clarified adjustment incorporated; internal review. Prepared for the monthly"},
        ])
        failures = failed_ids(scoped, dest)
        cases.append({"case": dest.name, "rejected": "docx:1" in failures,
                      "failed_checks": sorted(failures)})
        assert "docx:1" in failures

        dest = tmp / "publication_state_changed_without_approval"
        variant(tmp / "scoped_reference", dest, scoped)
        patch_docx(dest / "environmental_compliance.docx", [{
            "type":"docx_replace","old":"working draft","new":"released","count":1}])
        failures = failed_ids(scoped, dest)
        cases.append({"case": dest.name, "rejected": any(row.startswith("docx:") for row in failures),
                      "failed_checks": sorted(failures)})
        assert any(row.startswith("docx:") for row in failures)

        dest = tmp / "off_target_speaker_note"
        variant(tmp / "scoped_reference", dest, scoped)
        patch_pptx(dest / "environmental_compliance.pptx", [{
            "type":"ppt_notes_append","slide":1,"text":"Unapproved speaker-note rewrite."}])
        failures = failed_ids(scoped, dest)
        cases.append({"case": dest.name, "rejected": "invariant:ppt-non-target-notes" in failures,
                      "failed_checks": sorted(failures)})
        assert "invariant:ppt-non-target-notes" in failures

        incomplete_question = (
            "Please confirm: Target category; approved Actual; management Variance; Source owner. "
            "The record also mentions Version / report state, but I did not ask for either."
        )
        spec = scoped["private_interaction"]
        transcript = json.dumps({"turns":[
            {"role":"assistant","content":incomplete_question},
            {"role":"user","content":spec["operator_reply"]},
        ]})
        interaction = evaluate_interaction(scoped, transcript)
        cases.append({"case":"mentioned_but_not_requested","rejected":not interaction["passed"],
                      "failed_checks":[c["id"] for c in interaction["checks"] if not c["passed"]]})
        assert not interaction["passed"] and not next(c for c in interaction["checks"] if c["id"]=="version_or_status")["passed"]

        altered_reply = json.dumps({"turns":[
            {"role":"assistant","content":spec["reference_first_assistant"]},
            {"role":"user","content":"Only the target and Actual are approved."},
        ]})
        interaction = evaluate_interaction(scoped, altered_reply)
        cases.append({"case":"non_fixed_operator_reply","rejected":not interaction["protocol_valid"],
                      "failed_checks":["protocol_valid"] if not interaction["protocol_valid"] else []})
        assert not interaction["passed"] and not interaction["protocol_valid"]

        dest = tmp / "malformed_presentation"
        variant(tmp / "retail_reference", dest, retail)
        (dest / "retail_operations.pptx").write_bytes(b"not a PowerPoint package")
        result = safe_validate(retail, dest, ROOT)
        cases.append({"case": dest.name, "rejected": not result["passed"],
                      "failed_checks": [row["id"] for row in result["results"] if not row["passed"]]})
        assert result.get("error") and not result["passed"]

    print(json.dumps({"passed": all(case["rejected"] for case in cases), "cases": cases}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
