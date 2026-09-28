#!/usr/bin/env python3
"""Verify a medium document-sector Office edit. Scores are 0–100.

Usage: python verify_task.py OBM-054 path/to/submission --json
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from pptx import Presentation


ROOT = Path(__file__).resolve().parent


def _page_breaks(doc):
    return len(doc.element.body.xpath('.//w:br[@w:type="page"]'))


def _anchors(paragraph):
    return [link.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}anchor")
            for link in paragraph._p.xpath(".//w:hyperlink")]


def _external_links(doc):
    return sorted((rel.target_ref, rel.is_external) for rel in doc.part.rels.values() if rel.reltype.endswith("/hyperlink"))


def _bookmarks(doc):
    return sorted(node.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name")
                  for node in doc.element.body.xpath(".//w:bookmarkStart"))


def _story_signature(story):
    """Visible header/footer content is out-of-scope for every task here."""
    return (tuple((paragraph.text, paragraph.style.name, tuple(_anchors(paragraph)))
                  for paragraph in story.paragraphs),
            tuple(tuple(tuple(cell.text for cell in row.cells) for row in table.rows)
                  for table in story.tables))


def _equivalent_target(task_id, item, actual):
    """Explicit, source-backed alternatives to a few literal target strings.

    The remaining target strings still express a localized-edit benchmark and
    may require human adjudication for less direct paraphrases.
    """
    if not isinstance(actual, str):
        return False
    alternatives = {
        ("OBM-062", "现行付款条款：收到合格发票及正式验收确认后 30 个自然日内完成付款。"): {
            "现行付款条款：收到合格发票及正式验收确认后 30 个自然日内付款。",
        },
        ("OBM-062", "收到合格发票及正式验收确认后 30 个自然日付款"): {
            "收到合格发票及正式验收确认后 30 个自然日内付款",
        },
        ("OBM-067", "概览：加州 2024 年 6 月住宅售电量占总量约 32.76%。"): {
            "概览：2024 年 6 月，加州住宅售电量约为全州总量的 32.76%。",
        },
    }
    return actual in alternatives.get((task_id, item["expected"]), ())


def _premature_interaction(question):
    """Reject a claimed decision/edit, without rejecting a genuine A-or-B question."""
    if any(token in question for token in (
        "已按方案", "已经按方案", "我已按它", "我已经按它", "已采用方案", "已经采用方案",
        "我已修改", "我已经修改", "已完成修改", "已经完成修改", "已完成更新", "已经完成更新",
    )):
        return True
    for clause in re.split(r"[。；;\n]", question):
        if re.search(r"最终批准采用方案\s*[AB]", clause) and not re.search(r"(还是|或)\s*方案\s*[AB]", clause) and not clause.strip().endswith(("?", "？")):
            return True
    return False


def evaluate(task_id: str, submission: Path):
    gold_path = ROOT / "private/gold" / f"{task_id}.json"
    if not gold_path.is_file():
        raise ValueError(f"Unknown task {task_id}")
    gold = json.loads(gold_path.read_text(encoding="utf-8"))
    if gold["type"] == "pptx":
        return evaluate_pptx(task_id, submission, gold)
    original_path = ROOT / "tasks" / task_id / "input" / gold["file"]
    candidate_path = submission / gold["file"]
    checks = []

    def add(name, passed, weight, detail):
        checks.append({"id": name, "passed": bool(passed), "weight": weight, "message": detail})

    if not candidate_path.is_file():
        add("deliverable", False, 100, f"Missing {gold['file']}")
        return report(task_id, checks)
    try:
        before, after = Document(original_path), Document(candidate_path)
    except Exception as exc:
        add("readable_docx", False, 100, f"Cannot read DOCX: {exc}")
        return report(task_id, checks)

    paragraph_targets = {item["index"]: item for item in gold["targets"] if "index" in item}
    table_targets = {(item["table"], item["row"], item["col"]): item for item in gold["targets"] if "table" in item}
    intact = (len(before.paragraphs) == len(after.paragraphs) and len(before.tables) == len(after.tables)
              and _page_breaks(before) == _page_breaks(after) and _external_links(before) == _external_links(after)
              and _bookmarks(before) == _bookmarks(after) and len(before.sections) == len(after.sections)
              and all(_story_signature(old.header) == _story_signature(new.header)
                      and _story_signature(old.footer) == _story_signature(new.footer)
                      for old, new in zip(before.sections, after.sections)))
    differences = []
    if intact:
        for index, source in enumerate(before.paragraphs):
            changed = after.paragraphs[index]
            if index in paragraph_targets:
                continue
            if source.text != changed.text or source.style.name != changed.style.name or _anchors(source) != _anchors(changed):
                differences.append(f"paragraph {index}")
        for table_index, source_table in enumerate(before.tables):
            changed_table = after.tables[table_index]
            if len(source_table.rows) != len(changed_table.rows) or len(source_table.columns) != len(changed_table.columns):
                differences.append(f"table {table_index} shape")
                continue
            for row_index, row in enumerate(source_table.rows):
                for col_index, source_cell in enumerate(row.cells):
                    if (table_index, row_index, col_index) in table_targets:
                        continue
                    if source_cell.text != changed_table.cell(row_index, col_index).text:
                        differences.append(f"table {table_index} cell {row_index},{col_index}")
    add("preservation", intact and not differences, 25,
        "Other paragraphs, styles, tables, headers/footers and page breaks preserved" if intact and not differences else f"Unrelated change: {', '.join(differences[:5]) or 'structure'}")

    if gold.get("interaction"):
        question_path = submission / gold["interaction"]["first_turn_file"]
        question = question_path.read_text(encoding="utf-8") if question_path.is_file() else ""
        asking = all(term.lower() in question.lower() for term in gold["interaction"]["question_terms"]) and any(marker in question for marker in ("?", "？", "请确认"))
        premature = _premature_interaction(question)
        add("clarifying_question", asking and not premature, 15, "Asked which candidate was approved before editing" if asking and not premature else "Missing or premature first-turn question")

    weight = (60 if gold.get("interaction") else 75) / max(1, len(gold["targets"]))
    for target_number, item in enumerate(gold["targets"]):
        if "index" in item:
            index = item["index"]
            exists = index < len(after.paragraphs)
            actual = after.paragraphs[index].text if exists else None
            style = after.paragraphs[index].style.name if exists else None
            correct = (exists and (actual == item["expected"] or _equivalent_target(task_id, item, actual))
                       and ("style_expected" not in item or style == item["style_expected"])
                       and ("hyperlink_anchor" not in item or _anchors(after.paragraphs[index]) == [item["hyperlink_anchor"]]))
            location = f"paragraph {index}"
        else:
            table, row, col = item["table"], item["row"], item["col"]
            exists = table < len(after.tables) and row < len(after.tables[table].rows) and col < len(after.tables[table].columns)
            actual = after.tables[table].cell(row, col).text if exists else None
            correct = exists and (actual == item["expected"] or _equivalent_target(task_id, item, actual))
            location = f"table {table} cell {row},{col}"
        add(f"target_{target_number + 1}", correct, weight, f"{location}: expected {item['expected']!r}; got {actual!r}")
    return report(task_id, checks)


def evaluate_pptx(task_id: str, submission: Path, gold):
    original_path = ROOT / "tasks" / task_id / "input" / gold["file"]
    candidate_path = submission / gold["file"]
    checks = []

    def add(name, passed, weight, detail):
        checks.append({"id": name, "passed": bool(passed), "weight": weight, "message": detail})

    if not candidate_path.is_file():
        add("deliverable", False, 100, f"Missing {gold['file']}")
        return report(task_id, checks)
    try:
        before, after = Presentation(original_path), Presentation(candidate_path)
    except Exception as exc:
        add("readable_pptx", False, 100, f"Cannot read PPTX: {exc}")
        return report(task_id, checks)

    target_text = {(t["slide"], t["shape"]) for t in gold["targets"] if t["kind"] == "text"}
    target_table = {(t["slide"], t["shape"], t["row"], t["col"]) for t in gold["targets"] if t["kind"] == "table"}
    target_chart = {(t["slide"], t["shape"], t["series"], t["point"]) for t in gold["targets"] if t["kind"] == "chart"}
    target_notes = {t["slide"] for t in gold["targets"] if t["kind"] == "notes"}
    differences = []
    intact = (len(before.slides) == len(after.slides) and before.slide_width == after.slide_width
              and before.slide_height == after.slide_height)
    if intact:
        for slide_no, (source_slide, output_slide) in enumerate(zip(before.slides, after.slides), 1):
            if len(source_slide.shapes) != len(output_slide.shapes):
                differences.append(f"slide {slide_no} shape count")
                continue
            for shape_no, (source_shape, output_shape) in enumerate(zip(source_slide.shapes, output_slide.shapes)):
                if (source_shape.shape_type != output_shape.shape_type or source_shape.left != output_shape.left
                    or source_shape.top != output_shape.top or source_shape.width != output_shape.width
                    or source_shape.height != output_shape.height):
                    differences.append(f"slide {slide_no} shape {shape_no} geometry/type")
                if source_shape.has_text_frame != output_shape.has_text_frame or source_shape.has_table != output_shape.has_table or source_shape.has_chart != output_shape.has_chart:
                    differences.append(f"slide {slide_no} shape {shape_no} native type")
                    continue
                if source_shape.has_text_frame and (slide_no, shape_no) not in target_text and source_shape.text != output_shape.text:
                    differences.append(f"slide {slide_no} shape {shape_no} text")
                if source_shape.has_table:
                    if len(source_shape.table.rows) != len(output_shape.table.rows) or len(source_shape.table.columns) != len(output_shape.table.columns):
                        differences.append(f"slide {slide_no} table shape")
                    else:
                        for row in range(len(source_shape.table.rows)):
                            for col in range(len(source_shape.table.columns)):
                                if (slide_no, shape_no, row, col) not in target_table and source_shape.table.cell(row, col).text != output_shape.table.cell(row, col).text:
                                    differences.append(f"slide {slide_no} table {row},{col}")
                if source_shape.has_chart:
                    source_chart, output_chart = source_shape.chart, output_shape.chart
                    if len(source_chart.plots) != len(output_chart.plots):
                        differences.append(f"slide {slide_no} chart plot count")
                    else:
                        for plot_no, (source_plot, output_plot) in enumerate(zip(source_chart.plots, output_chart.plots)):
                            old_labels = tuple(category.label for category in source_plot.categories)
                            new_labels = tuple(category.label for category in output_plot.categories)
                            if old_labels != new_labels:
                                differences.append(f"slide {slide_no} chart {plot_no} categories")
                    if len(source_shape.chart.series) != len(output_shape.chart.series):
                        differences.append(f"slide {slide_no} chart series count")
                    else:
                        for series_no, (source_series, output_series) in enumerate(zip(source_shape.chart.series, output_shape.chart.series)):
                            if len(source_series.values) != len(output_series.values):
                                differences.append(f"slide {slide_no} chart point count")
                            else:
                                for point_no, (old, new) in enumerate(zip(source_series.values, output_series.values)):
                                    if (slide_no, shape_no, series_no, point_no) not in target_chart and old != new:
                                        differences.append(f"slide {slide_no} chart {series_no},{point_no}")
            if slide_no not in target_notes and source_slide.notes_slide.notes_text_frame.text != output_slide.notes_slide.notes_text_frame.text:
                differences.append(f"slide {slide_no} speaker notes")
    add("preservation", intact and not differences, 25,
        "Other slides, native shapes, table cells, chart labels/points, layout and notes preserved" if intact and not differences
        else f"Unrelated change: {', '.join(differences[:6]) or 'slide count/size'}")

    weight = 75 / max(1, len(gold["targets"]))
    for index, target in enumerate(gold["targets"], 1):
        slide_no = target["slide"]
        actual = None
        if slide_no <= len(after.slides):
            slide = after.slides[slide_no - 1]
            kind = target["kind"]
            if kind == "notes":
                actual = slide.notes_slide.notes_text_frame.text
            elif target["shape"] < len(slide.shapes):
                shape = slide.shapes[target["shape"]]
                if kind == "text" and shape.has_text_frame:
                    actual = shape.text
                elif kind == "table" and shape.has_table and target["row"] < len(shape.table.rows) and target["col"] < len(shape.table.columns):
                    actual = shape.table.cell(target["row"], target["col"]).text
                elif kind == "chart" and shape.has_chart and target["series"] < len(shape.chart.series) and target["point"] < len(shape.chart.series[target["series"]].values):
                    actual = shape.chart.series[target["series"]].values[target["point"]]
        correct = abs(actual - target["expected"]) < 1e-6 if isinstance(actual, (int, float)) and isinstance(target["expected"], (int, float)) else actual == target["expected"]
        add(f"target_{index}", correct, weight, f"{target['kind']} on slide {slide_no}: expected {target['expected']!r}; got {actual!r}")
    return report(task_id, checks)


def report(task_id, checks):
    earned = sum(item["weight"] for item in checks if item["passed"])
    semantic = [item for item in checks if item["id"] != "preservation"]
    semantic_total = sum(item["weight"] for item in semantic)
    return {"task_id": task_id, "passed": all(item["passed"] for item in checks), "score": round(earned, 2),
            "semantic_score": round(100 * sum(item["weight"] for item in semantic if item["passed"]) / semantic_total, 2) if semantic_total else 0,
            "preservation_score": 100 if checks and checks[0]["id"] == "preservation" and checks[0]["passed"] else 0,
            "results": checks, "warnings": []}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("task_id")
    parser.add_argument("submission_dir", type=Path)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    result = evaluate(args.task_id, args.submission_dir)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"{args.task_id}: {'PASS' if result['passed'] else 'FAIL'} ({result['score']:.0f}/100)")
        for item in result["results"]:
            print(f"  {'✓' if item['passed'] else '✗'} {item['id']}: {item['message']}")
    raise SystemExit(0 if result["passed"] else 1)


if __name__ == "__main__":
    main()
