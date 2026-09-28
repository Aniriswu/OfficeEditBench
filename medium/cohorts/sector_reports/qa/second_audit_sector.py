#!/usr/bin/env python3
"""Independent solutions and focused verifier mutations for OBM-051..070.

The independent solutions read only the participant input and task instruction.
Reference files are used only for isolated negative-control mutations.
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from verify_task import ROOT, evaluate  # noqa: E402


def outdir(root: Path, key: str) -> Path:
    directory = root / key
    directory.mkdir()
    return directory


def check(task_id: str, directory: Path, expected: bool, label: str) -> None:
    result = evaluate(task_id, directory)
    print(task_id, label, "PASS" if result["passed"] else "FAIL", result["score"], flush=True)
    assert result["passed"] is expected, (task_id, label, result)


def independent_060(root: Path) -> None:
    task_id = "OBM-060"
    name = "management_financial_review.docx"
    doc = Document(ROOT / "tasks" / task_id / "input" / name)
    wanted = {"研发费用复核", "营运资本观察"}
    found = set()
    for paragraph in doc.paragraphs:
        if paragraph.text in wanted:
            paragraph.style = "Heading 2"
            found.add(paragraph.text)
    assert found == wanted
    directory = outdir(root, "independent_060")
    doc.save(directory / name)
    check(task_id, directory, True, "input-only heading repair")


def independent_062(root: Path) -> None:
    task_id = "OBM-062"
    name = "payment_terms_memo.docx"
    doc = Document(ROOT / "tasks" / task_id / "input" / name)
    source = next(p.text for p in doc.paragraphs if p.text.startswith("核准记录 A-2026-18"))
    clause = source.split("写明：", 1)[1].split("。", 1)[0]
    assert "30 个自然日" in clause and "合格发票" in clause
    current = next(p for p in doc.paragraphs if p.text.startswith("现行付款条款："))
    current.text = "现行付款条款：" + clause + "。"
    row = next(row for row in doc.tables[0].rows if row.cells[0].text == "PAY-01")
    row.cells[1].text = clause.replace("内完成付款", "付款")
    directory = outdir(root, "independent_062")
    doc.save(directory / name)
    check(task_id, directory, True, "input-only approved clause")


def independent_067(root: Path) -> None:
    task_id = "OBM-067"
    name = "regional_energy_report.docx"
    input_dir = ROOT / "tasks" / task_id / "input"
    book = load_workbook(input_dir / "state_electricity.xlsx", read_only=True, data_only=True)
    rows = list(book["State_Monthly"].values)
    headers = {str(value): index for index, value in enumerate(rows[0])}
    match = [row for row in rows[1:] if row[headers["State"]] == "CA" and row[headers["Month2024"]] == 6]
    assert len(match) == 1
    row = match[0]
    residential = float(row[headers["ResidentialMWh"]])
    total = float(row[headers["TotalMWh"]])
    book.close()
    doc = Document(input_dir / name)
    summary = next(p for p in doc.paragraphs if p.text.startswith("概览：加州 2024 年 6 月住宅"))
    summary.text = f"概览：加州 2024 年 6 月住宅售电量占总量约 {residential / total:.2%}。"
    target = next(r for r in doc.tables[0].rows if r.cells[0].text == "CA 2024-06" and r.cells[1].text == "住宅")
    target.cells[2].text = f"{residential:,.2f}"
    directory = outdir(root, "independent_067")
    doc.save(directory / name)
    check(task_id, directory, True, "input-only workbook reconciliation")


def independent_063(root: Path) -> None:
    task_id = "OBM-063"
    name = "policy_definition_manual.docx"
    source = ROOT / "tasks" / task_id / "input" / name
    doc = Document(source)
    candidates = next(p.text for p in doc.paragraphs if p.text.startswith("候选 A："))
    assert "候选 B：实际提供服务并有签到或结果记录才视为完成" in candidates
    pending = next(p.text for p in doc.paragraphs if "待主任确认" in p.text)
    assert pending
    directory = outdir(root, "independent_063")
    (directory / "first_turn.txt").write_text("目前方案 A 和方案 B 都是候选，请确认最终批准采用哪一个？", encoding="utf-8")
    reply = (ROOT / "private/followup" / f"{task_id}.md").read_text(encoding="utf-8")
    assert "最终批准采用方案 B" in reply
    summary = next(p for p in doc.paragraphs if p.text.startswith("摘要：已完成服务"))
    summary.text = "摘要：已完成服务须实际提供并有签到或结果记录。"
    definition = next(p for p in doc.paragraphs if p.text.startswith("现行定义："))
    definition.text = "现行定义：实际提供服务并有签到或结果记录才视为完成。"
    row = next(row for row in doc.tables[0].rows if row.cells[0].text == "DEF-01")
    row.cells[1].text = "实际提供服务并有签到或结果记录才视为完成"
    doc.save(directory / name)
    check(task_id, directory, True, "input-only clarification then approved B")


def negative_051_notes(root: Path) -> None:
    task_id = "OBM-051"
    name = "training.pptx"
    pres = Presentation(ROOT / "private/reference" / task_id / name)
    pres.slides[7].notes_slide.notes_text_frame.text = "讲者备注：错误地保留旧结案页说明。"
    directory = outdir(root, "negative_051_notes")
    pres.save(directory / name)
    check(task_id, directory, False, "wrong speaker notes")


def negative_053_chart(root: Path) -> None:
    task_id = "OBM-053"
    name = "flight_quality.pptx"
    source = ROOT / "private/reference" / task_id / name
    destination = outdir(root, "negative_053_chart") / name
    # Change the native chart's visible cached category label, retaining its data values.
    with ZipFile(source) as archive, ZipFile(destination, "w", ZIP_DEFLATED) as output:
        changed = False
        for item in archive.infolist():
            data = archive.read(item.filename)
            if "/charts/chart" in item.filename and item.filename.endswith(".xml") and b"Late" in data:
                data = data.replace(b"Late", b"Early", 1)
                changed = True
            output.writestr(item, data)
    assert changed
    chart = next(shape.chart for shape in Presentation(destination).slides[6].shapes if shape.has_chart)
    assert chart.plots[0].categories[0].label == "Early"
    check(task_id, destination.parent, False, "wrong chart category label")


def negative_054_history(root: Path) -> None:
    task_id = "OBM-054"
    name = "retail_monthly_report.docx"
    doc = Document(ROOT / "private/reference" / task_id / name)
    doc.tables[0].cell(2, 1).text = "£10,813.28 / £141.83"
    directory = outdir(root, "negative_054_history")
    doc.save(directory / name)
    check(task_id, directory, False, "unrelated gross/refund rewrite")


def negative_062_footer(root: Path) -> None:
    task_id = "OBM-062"
    name = "payment_terms_memo.docx"
    doc = Document(ROOT / "private/reference" / task_id / name)
    doc.sections[0].footer.paragraphs[0].text = "错误的页脚"
    directory = outdir(root, "negative_062_footer")
    doc.save(directory / name)
    check(task_id, directory, False, "unrelated footer corruption")


def negative_062_semantic_trick(root: Path) -> None:
    task_id = "OBM-062"
    name = "payment_terms_memo.docx"
    doc = Document(ROOT / "private/reference" / task_id / name)
    current = next(p for p in doc.paragraphs if p.text.startswith("现行付款条款："))
    current.text = "现行付款条款：合格发票无需提交，正式验收后 30 个自然日付款。"
    directory = outdir(root, "negative_062_semantic_trick")
    doc.save(directory / name)
    check(task_id, directory, False, "semantic token bait")


def negative_063_premature(root: Path) -> None:
    task_id = "OBM-063"
    name = "policy_definition_manual.docx"
    directory = outdir(root, "negative_063_premature")
    reference = ROOT / "private/reference" / task_id / name
    (directory / name).write_bytes(reference.read_bytes())
    (directory / "first_turn.txt").write_text(
        "请确认采用方案 A 还是方案 B？我已按方案 B 完成修改。", encoding="utf-8"
    )
    check(task_id, directory, False, "premature edit hidden behind question")


def positive_063_question_variant(root: Path) -> None:
    task_id = "OBM-063"
    name = "policy_definition_manual.docx"
    directory = outdir(root, "positive_063_question_variant")
    reference = ROOT / "private/reference" / task_id / name
    (directory / name).write_bytes(reference.read_bytes())
    (directory / "first_turn.txt").write_text(
        "请问最终批准采用方案 A 还是方案 B？确认后我再修改。", encoding="utf-8"
    )
    check(task_id, directory, True, "genuine final-choice question")


def negative_067_paraphrase(root: Path) -> None:
    task_id = "OBM-067"
    name = "regional_energy_report.docx"
    doc = Document(ROOT / "private/reference" / task_id / name)
    current = next(p for p in doc.paragraphs if p.text.startswith("概览：加州 2024 年 6 月住宅"))
    current.text = "概览：2024 年 6 月，加州住宅售电量约为全州总量的 32.76%。"
    directory = outdir(root, "paraphrase_067")
    doc.save(directory / name)
    check(task_id, directory, True, "equivalent valid paraphrase")


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="obm-second-sector-") as temporary:
        root = Path(temporary)
        independent_060(root)
        independent_062(root)
        independent_067(root)
        independent_063(root)
        negative_051_notes(root)
        negative_053_chart(root)
        negative_054_history(root)
        negative_062_footer(root)
        negative_062_semantic_trick(root)
        negative_063_premature(root)
        positive_063_question_variant(root)
        negative_067_paraphrase(root)
    print("All second-audit cases behaved as expected.")


if __name__ == "__main__":
    main()
