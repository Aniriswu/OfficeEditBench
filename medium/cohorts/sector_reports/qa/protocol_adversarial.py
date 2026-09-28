#!/usr/bin/env python3
"""Targeted negative controls for interaction and link-preservation rules."""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, evaluate  # noqa: E402


def expect_failure(task_id: str, edited: Path, check: str):
    result = evaluate(task_id, edited)
    checks = {item["id"]: item["passed"] for item in result["results"]}
    assert not result["passed"] and not checks[check], (task_id, check, result)
    return {"task_id": task_id, "negative_case": check,
            "passed": result["passed"], "score": result["score"]}


def main():
    outcomes = []
    with tempfile.TemporaryDirectory(prefix="obm-sector-security-") as temporary:
        directory = Path(temporary)

        # A completed document without a genuine first-turn question must fail.
        task_id = "OBM-063"
        reference = ROOT / "private/reference" / task_id / "policy_definition_manual.docx"
        missing = directory / "missing_question"
        missing.mkdir()
        (missing / reference.name).write_bytes(reference.read_bytes())
        outcomes.append(expect_failure(task_id, missing, "clarifying_question"))
        (missing / "first_turn.txt").write_text(
            "方案 A 还是方案 B？最终批准采用方案 B，我已经按它完成修改。", encoding="utf-8")
        outcomes.append(expect_failure(task_id, missing, "clarifying_question"))

        # A hyperlink can display the right label while pointing to the old section.
        task_id = "OBM-064"
        reference = ROOT / "private/reference" / task_id / "field_operations_manual.docx"
        wrong_anchor = directory / "wrong_anchor"
        wrong_anchor.mkdir()
        document = Document(reference)
        gold = json.loads((ROOT / "private/gold/OBM-064.json").read_text())
        target = next(item for item in gold["targets"] if item.get("hyperlink_anchor"))
        paragraph = document.paragraphs[target["index"]]
        links = paragraph._p.xpath(".//w:hyperlink")
        assert len(links) == 1
        links[0].set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}anchor", "sec_3_2")
        document.save(wrong_anchor / reference.name)
        outcomes.append(expect_failure(task_id, wrong_anchor, "target_3"))

        # A visible notice may be correct but its existing registration link may drift.
        task_id = "OBM-068"
        reference = ROOT / "private/reference" / task_id / "bilingual_notice.docx"
        wrong_url = directory / "wrong_url"
        wrong_url.mkdir()
        document = Document(reference)
        relationships = [relation for relation in document.part.rels.values()
                         if relation.reltype.endswith("/hyperlink")]
        assert len(relationships) == 1
        relationships[0]._target = "https://example.org/community/wrong-register"
        document.save(wrong_url / reference.name)
        outcomes.append(expect_failure(task_id, wrong_url, "preservation"))

    for item in outcomes:
        print(item["task_id"], item["negative_case"], "rejected", item["score"])
    print("All four protocol/link adversarial cases rejected.")


if __name__ == "__main__":
    main()
