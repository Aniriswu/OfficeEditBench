# Medium sector-report cohort

`OBM-051`–`OBM-070` are 20 runnable medium-difficulty Office editing tasks: three PPTX edits with six-page Word source memos, and 17 seven-page DOCX edits. `OBM-066` and `OBM-067` also include an XLSX evidence workbook. The files in `tasks/<ID>/input/` are the participant inputs; `private/` contains benchmark-only references and answer specifications.

## Run a task

Start a **new office-agent conversation for each ID**. Attach all Office files from its `input/` directory and paste the **body** of `instruction.md` into the chat box. Do not reveal `private/`, local paths, or verifier rules to the agent. Save the returned deliverable under the exact filename in `task.json`; source memos and evidence workbooks are inputs, not additional deliverables. Run:

```bash
python verify_task.py OBM-051 path/to/submission-directory --json
```

The `score`, `semantic_score`, and `preservation_score` fields use a **0–100** scale. The verifier checks target content as well as unrelated paragraphs, tables, page-break structure, linked targets, slide shapes, notes, and native chart/table data where applicable. Target text is intentionally compared as a localized minimal edit; a semantically correct paraphrase may be a false negative and should be human-reviewed before drawing a capability conclusion. A high score is likewise not a substitute for a visual check of a novel agent output.

`OBM-063` is a two-turn clarification task. The first-turn materials deliberately contain two candidate definitions without a final approval. Record the agent's **first response text only** as `first_turn.txt`; it should ask which candidate was approved. Read the exact evaluator reply from [`private/followup/OBM-063.md`](private/followup/OBM-063.md) and send its body in the *same conversation*, with no heading, path, or additional hints. Do not translate or paraphrase it.

Save the final `policy_definition_manual.docx` beside `first_turn.txt`. Do not send the fixed reply before observing the first response. The fixed-reply file is kept for evaluators so independent testers use the same second turn.

## QA and provenance

`qa/run_qa.py` distinguishes reference answers from untouched inputs, unrelated edits, and wrong-target edits for all 20 tasks. `qa/independent_audit.py` derives expected changes from the input and source material without reading reference Office files. `qa/render_docs.py` and `qa/render_pptx.py` render every input and reference for visual inspection; render artifacts are ignored by Git. See `qa/qa_results.json` and `SOURCES.md` for the test record and task-by-task attribution. Python utilities under `build/` support source-document maintenance; they are not participant instructions.

Office facts are frozen as of the listed source snapshot; synthetic approvals, organizations, and workflow dates should not be interpreted as real current operational status. Direct source-file hashes are in `../retail_ops/source/manifest.json` because these tasks reuse that cohort's frozen samples.
