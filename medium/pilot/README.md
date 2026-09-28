# Medium pilot (OBM-001–010)

This pilot contains ten single-file office editing tasks: four spreadsheets, three slide decks, and three Word documents. Each task has a self-contained `input/` directory, a user-facing `instruction.md`, and an evaluation-side reference file. The source workbooks, decks and documents are original, synthetic business records built to resemble ordinary service operations; no third-party rows, logos or text are embedded.

The pilot uses these directories:

```text
tasks/OBM-001/input/<file>   Send only this file and instruction.md to the agent.
tasks/OBM-001/instruction.md  Send its full text as the user's message.
tasks/OBM-001/task.json      Public task metadata; do not send to the agent.
private/reference/OBM-001/   Evaluation-side known-good output.
private/gold/OBM-001.json    Evaluation-side checks.
```

Run the verifier with `python verify_task.py OBM-001 submissions/OBM-001 --json`. `submissions/OBM-001/` must contain the edited file under the original filename. `python self_check.py` checks all ten references and all ten untouched baselines. The verifier uses `openpyxl`, `python-pptx`, and `python-docx`; see `requirements.txt`. Formula tasks OBM-002–004 also require LibreOffice (`soffice`) for trusted recalculation. Set `OFFICEEDITBENCH_SOFFICE=/absolute/path/to/soffice` if it is not on `PATH`; without successful recalculation those tasks cannot receive PASS.

Additional checks are in `qa/independent_audit.py` (derives expected outcomes from public instructions and input without reading gold), `qa/adversarial_check.py` (over-edit, wrong-value, and missing-file probes), and `qa/size_audit.py` (observable file scale). Results and visual-QA notes are in `qa/QA.md`. `build/.visual/`, `build/.render_docx/`, `build/.pptx-stage/`, and `build/.xlsx-inspect/` are local QA artifacts, excluded from the benchmark package. Do not upload them to an office agent.

This pilot is a QA gate for the planned 70-task medium tier. Its results should not be presented as a calibrated 50% pass-rate study. The difficulty target is realistic local edits over moderately sized files, with at most a few linked changes per task.
