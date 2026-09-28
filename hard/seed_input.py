"""Apply small, task-specific starting-state patches to shared Office fixtures.

The shared public-data files are storage-efficient templates. A materialized task
must contain the governed business key and, where the approval cites a prior
approved Actual, that prior value in the corresponding workbook and native chart.
This module changes only those starting-state objects; it is not a reference answer.
"""

from __future__ import annotations

from pathlib import Path
import zipfile

from lxml import etree

from patch_office import patch_docx, patch_pptx, patch_xlsx


OWNERS = {
    "public_company_reporting": (25, "trend_chart_25", 0),
    "retail_operations": (33, "trend_chart_33", 1),
    "capital_procurement": (44, "trend_chart_44", 0),
    "environmental_compliance": (25, "trend_chart_25", 2),
}

# These are the signed records' "Existing governed actual" values. The tasks are
# independent snapshots, not a chain in which one task's output feeds another.
PRIOR_ACTUAL = {
    "OBW4-021": 2585, "OBW4-022": 2585, "OBW4-024": 2585,
    "OBW4-027": 42650, "OBW4-028": 42650, "OBW4-030": 42650,
    "OBW4-033": 27500, "OBW4-034": 27500, "OBW4-036": 27500,
    "OBW4-039": 182500, "OBW4-040": 182500, "OBW4-042": 182500,
    "OBW4-047": 42650, "OBW4-048": 27500,
    "OBW4-049": 2585, "OBW4-050": 42650,
}

CAPITAL_UNIT_REPAIRS = {
    "27,499,750": "27,499.75", "27,500,500": "27,500.5",
    "28,000,000": "28,000", "27,500,000": "27,500",
    "27,825,000": "27,825", "27,850,000": "27,850",
    "28,150,000": "28,150", "28,475,000": "28,475",
    "28,800,000": "28,800", "29,125,000": "29,125",
    "1,300,000": "1,300", "750,000": "750", "650,000": "650",
    "325,000": "325", "250,000": "250",
    "192,150": "1,921.5", "108,650": "1,086.5",
    "370,900": "3,709", "215,900": "2,159",
    "728,400": "7,284", "430,400": "4,304",
}


def _repair_capital_source_doc(path: Path) -> None:
    if not path.exists():
        return
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    texts = [node.text or "" for node in root.xpath("//*[local-name()='t']")]
    ops = []
    for old, new in CAPITAL_UNIT_REPAIRS.items():
        count = sum(text.count(old) for text in texts)
        if count:
            ops.append({"type": "docx_replace", "old": old, "new": new, "count": count})
    if ops:
        patch_docx(path, ops)


def seed_input_files(destination: Path, task: dict) -> None:
    """Patch copied task inputs in place; never call this on shared fixtures."""
    scenario = task["scenario"]
    workbook = destination / f"{scenario}.xlsx"
    presentation = destination / f"{scenario}.pptx"
    ppt_ops: list[dict] = []
    if scenario == "public_company_reporting":
        ppt_ops += [
            {"type": "ppt_table_cell", "slide": 45, "shape": "summary_table_45", "row": 2, "col": 1, "text": "RAYONIER INC"},
            {"type": "ppt_table_cell", "slide": 45, "shape": "summary_table_45", "row": 2, "col": 2, "text": "2,543"},
        ]
    elif scenario == "capital_procurement":
        ppt_ops += [
            {"type": "ppt_chart_category", "slide": 44, "shape": "trend_chart_44", "point": 0,
             "text": "CHICAGO DEPARTMENT OF PUBLIC HEALTH"},
            {"type": "ppt_chart_point", "slide": 44, "shape": "trend_chart_44", "series": 0, "point": 0, "value": 11792},
            {"type": "ppt_shape_text", "slide": 44, "shape": "slide_title", "text": "Performance: CHICAGO DEPARTMENT OF PUBLIC HEALTH"},
            {"type": "ppt_table_cell", "slide": 54, "shape": "summary_table_54", "row": 2, "col": 1,
             "text": "CHICAGO DEPARTMENT OF PUBLIC HEALTH"},
            {"type": "ppt_table_cell", "slide": 54, "shape": "summary_table_54", "row": 2, "col": 2, "text": "11,792"},
            {"type": "ppt_shape_text", "slide": 54, "shape": "slide_title", "text": "Segments: CHICAGO DEPARTMENT OF PUBLIC HEALTH"},
        ]
    prior = PRIOR_ACTUAL.get(task["id"])
    if prior is not None:
        patch_xlsx(workbook, [{"type": "xlsx_cell", "sheet": "Trend_Analysis", "cell": "B5", "value": prior}])
        slide, shape, point = OWNERS[scenario]
        ppt_ops.append({"type": "ppt_chart_point", "slide": slide, "shape": shape,
                        "series": 0, "point": point, "value": prior})
    if ppt_ops:
        patch_pptx(presentation, ppt_ops)
    if scenario == "capital_procurement":
        for name in task.get("source_files", []):
            _repair_capital_source_doc(destination / name)
