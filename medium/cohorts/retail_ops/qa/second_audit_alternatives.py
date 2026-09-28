"""Check that equivalent source-linked formulas pass and subtle wrong values fail."""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

COHORT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(COHORT))
from verify_task import evaluate  # noqa: E402


def main():
    cases = [
        ("OBM-011", "equivalent", lambda w: [w["Monthly_Summary"].__setitem__(f"D{r}", f"=SUM(B{r},-C{r})") for r in range(5, 9)]),
        ("OBM-014", "equivalent", lambda w: [w["Alerts"].__setitem__(f"E{r}", f'=IF(OR(C{r}<>"Active",D{r}<Control!$B$5,D{r}>Control!$B$6),"","Review")') for r in range(5, 13)]),
        ("OBM-018", "equivalent", lambda w: [w["Conversion"].__setitem__(f"D{r}", f"=PRODUCT(C{r},1000)") for r in range(5, 8)]),
        ("OBM-024", "equivalent", lambda w: w["Growth_Review"].__setitem__("E5", "=(C5-D5)/D5")),
        ("OBM-016", "wrong_rate_0.5pp", lambda w: w["Comparison"].__setitem__("E5", "=C5+0.005")),
        ("OBM-029", "text_not_date", lambda w: w["Contracts"].__setitem__("D43", "2027-06-30")),
    ]
    rows = []
    with tempfile.TemporaryDirectory(prefix="obm_second_alternatives_") as tmp:
        for id, label, mutation in cases:
            gold = json.loads((COHORT / "private/gold" / f"{id}.json").read_text())
            out = Path(tmp) / id / label
            out.mkdir(parents=True)
            for source in (COHORT / "private/reference" / id).iterdir():
                if source.suffix.lower() in (".xlsx", ".docx", ".txt"):
                    shutil.copy2(source, out / source.name)
            workbook_path = out / gold["file"]
            book = load_workbook(workbook_path)
            mutation(book)
            book.save(workbook_path)
            report = evaluate(id, out)
            rows.append({"id": id, "case": label, "passed": report["passed"], "failed_checks": [
                item["id"] for item in report["results"] if not item["passed"]
            ]})
    print(json.dumps(rows, ensure_ascii=False, indent=2))
    assert all(row["passed"] == (row["case"] == "equivalent") for row in rows)


if __name__ == "__main__":
    main()
