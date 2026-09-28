"""Declare the exact editable PPT slots, then derive their expected contents.

Any input/reference difference outside this allowlist aborts fixture generation.
"""

from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
SPECS = {
    51: {"file": "training.pptx", "source_doc": "training_manual.docx",
         "text": [(2, 5), (8, 3), (8, 5), (8, 7), (9, 3), (9, 5), (9, 7)], "notes": [8, 9], "table": [], "chart": []},
    52: {"file": "renewal_committee.pptx", "source_doc": "renewal_memo.docx",
         "text": [(2, 5)], "notes": [], "table": [(5, 8, 1, 1), (5, 8, 1, 2), (5, 8, 2, 1)], "chart": []},
    53: {"file": "flight_quality.pptx", "source_doc": "flight_quality_note.docx",
         "text": [(2, 5), (3, 5), (7, 4)], "notes": [], "table": [], "chart": [(7, 8, 0, 0)]},
}


def build(number, spec):
    task_id = f"OBM-{number:03d}"
    before = Presentation(ROOT / "tasks" / task_id / "input" / spec["file"])
    after = Presentation(ROOT / "private/reference" / task_id / spec["file"])
    if len(before.slides) != len(after.slides):
        raise AssertionError(f"{task_id}: slide count differs")
    targets = []
    actual_differences = set()
    for slide_index, (source_slide, target_slide) in enumerate(zip(before.slides, after.slides), 1):
        for shape_index, (source_shape, target_shape) in enumerate(zip(source_slide.shapes, target_slide.shapes)):
            if source_shape.has_text_frame and source_shape.text != target_shape.text:
                actual_differences.add(("text", slide_index, shape_index))
                targets.append({"kind": "text", "slide": slide_index, "shape": shape_index,
                                "old": source_shape.text, "expected": target_shape.text})
            if source_shape.has_table:
                for row in range(len(source_shape.table.rows)):
                    for col in range(len(source_shape.table.columns)):
                        a, b = source_shape.table.cell(row, col).text, target_shape.table.cell(row, col).text
                        if a != b:
                            actual_differences.add(("table", slide_index, shape_index, row, col))
                            targets.append({"kind": "table", "slide": slide_index, "shape": shape_index,
                                            "row": row, "col": col, "old": a, "expected": b})
            if source_shape.has_chart:
                for series in range(len(source_shape.chart.series)):
                    for point, (a, b) in enumerate(zip(source_shape.chart.series[series].values,
                                                        target_shape.chart.series[series].values)):
                        if a != b:
                            actual_differences.add(("chart", slide_index, shape_index, series, point))
                            targets.append({"kind": "chart", "slide": slide_index, "shape": shape_index,
                                            "series": series, "point": point, "old": a, "expected": b})
        a = source_slide.notes_slide.notes_text_frame.text
        b = target_slide.notes_slide.notes_text_frame.text
        if a != b:
            actual_differences.add(("notes", slide_index))
            targets.append({"kind": "notes", "slide": slide_index, "old": a, "expected": b})
    allowed = ({("text", *part) for part in spec["text"]} | {("notes", part) for part in spec["notes"]}
               | {("table", *part) for part in spec["table"]} | {("chart", *part) for part in spec["chart"]})
    if actual_differences != allowed:
        raise AssertionError(f"{task_id}: changed slots differ from allowlist: actual={actual_differences}, allowed={allowed}")
    destination = ROOT / "private/gold" / f"{task_id}.json"
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps({"id": task_id, "file": spec["file"], "source_doc": spec["source_doc"],
                                       "type": "pptx", "targets": targets}, ensure_ascii=False, indent=2) + "\n")
    print(task_id, len(targets), "editable slots")


if __name__ == "__main__":
    for number, spec in SPECS.items():
        build(number, spec)
