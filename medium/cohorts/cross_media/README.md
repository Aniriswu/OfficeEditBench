# Cross-media medium cohort · OBM-031–050

Twenty executable office-edit tasks. The public `tasks/<id>/input/` directory contains only the attachment(s) a user would give an office agent. The user-facing request is `instruction.md`; `task.json` records input and deliverable filenames. `private/reference/` and `private/gold/` are evaluation-side assets and must **not** be uploaded to the agent.

These are medium tasks because a competent editor can locate the decision in the supplied material and make a bounded correction, but must maintain dependencies across a workbook and a document/deck, an editable chart, speaker notes, or a table. The cohort has six two-file editing tasks (031–036), eleven deck-only tasks (037–047), and three deck tasks with a read-only workbook source (048–050). Every task starts in a fresh agent conversation.

For example, upload both files in `tasks/OBM-032/input/`, paste the body of `tasks/OBM-032/instruction.md`, and save the agent's returned `state_sales.xlsx` and `energy_brief.pptx` together in one submission directory. For 048–050, upload both input attachments but the requested deliverable is only the edited `.pptx`.

```bash
python medium/cohorts/cross_media/verify_task.py OBM-032 /path/to/submission --json
python medium/cohorts/cross_media/self_check.py reference
python medium/cohorts/cross_media/self_check.py baseline
```

The verifier emits `passed`, overall `score`, `semantic_score`, `preservation_score` (all 0–100), and itemized `results`. It tests semantic requirements separately from out-of-scope changes; it does not demand byte-identical OOXML. Tasks 034–036 require LibreOffice for independent formula recalculation, and an unavailable recalc is reported as a failed check. The source workbook in 048–050 is not a deliverable.

All data snapshots are historical/frozen and all approval flows, internal conclusions, and names such as `CT-0042` are simulated. See [SOURCES.md](SOURCES.md) for exact provenance. See [qa/QA.md](qa/QA.md) for the author-side validation and known limits. The score is not a prediction of any agent's pass rate.
