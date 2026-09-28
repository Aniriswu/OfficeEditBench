#!/usr/bin/env python3
"""Render input/reference DOCX pages for repeatable visual QA."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RENDER = os.environ.get("OFFICEEDITBENCH_DOCX_RENDERER")
SOURCE_DOCS = {"OBM-051": "training_manual.docx", "OBM-052": "renewal_memo.docx", "OBM-053": "flight_quality_note.docx"}


def render(case):
    if not RENDER:
        raise RuntimeError("Set OFFICEEDITBENCH_DOCX_RENDERER to a DOCX rendering script.")
    task_id, kind = case
    if kind == "source":
        source = ROOT / "tasks" / task_id / "input" / SOURCE_DOCS[task_id]
    else:
        gold = json.loads((ROOT / "private/gold" / f"{task_id}.json").read_text())
        source = ROOT / ("tasks" if kind == "input" else "private/reference") / task_id
        if kind == "input":
            source /= "input"
        source /= gold["file"]
    output = ROOT / "qa/previews" / task_id / kind
    command = [sys.executable, str(RENDER), str(source), "--output_dir", str(output), "--emit_pdf"]
    environment = os.environ.copy()
    fontconfig = os.environ.get("OFFICEEDITBENCH_FONTCONFIG") or os.environ.get("FONTCONFIG_FILE") or (
        str(ROOT.parent.parent / "pilot/build/fonts.conf") if sys.platform == "darwin" else None
    )
    if fontconfig:
        environment["FONTCONFIG_FILE"] = fontconfig
    result = subprocess.run(command, text=True, capture_output=True, timeout=120, env=environment)
    if result.returncode:
        raise RuntimeError(f"{task_id} {kind}: {result.stderr}\n{result.stdout}")
    pages = len(list(output.glob("page-*.png")))
    if kind == "source" and pages != 6 or kind != "source" and not 7 <= pages <= 9:
        raise AssertionError(f"{task_id} {kind}: unexpected page count {pages}")
    return f"{task_id} {kind}: {pages} pages"


if __name__ == "__main__":
    pairs = [(f"OBM-{number:03d}", "source") for number in range(51, 54)]
    pairs += [(f"OBM-{number:03d}", kind) for number in range(54, 71) for kind in ("input", "reference")]
    with ThreadPoolExecutor(max_workers=4) as pool:
        for result in pool.map(render, pairs):
            print(result, flush=True)
