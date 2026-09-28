# OfficeEditBench Hard — 50 tasks

The hard tier contains 50 multi-file Office maintenance tasks. Each task starts from an XLSX workbook, a PPTX deck, a DOCX document, and task-specific evidence. The required edit may involve dependent changes, partial approvals, source-authority decisions, or a fixed clarification exchange. Task IDs are `OBW4-001`–`OBW4-050`.

## Contents

- `fixtures/`: four shared source workspaces and supporting evidence.
- `tasks/<ID>/`: public task metadata and instructions.
- `private/gold/`: evaluator-side predicates; never provide them to the agent.
- `private/operator_cards/`: fixed human replies for clarification tasks; do not reveal them before the agent asks.
- `materialize_task.py`: prepare a task-specific starting state.
- `verify_task.py` and `verify_all.py`: score delivered Office files.
- `qa/`: construction, reference, baseline, and adversarial checks.

The files in `fixtures/` are source templates, **not** the attachments to upload. Materialize each task first; the verifier compares preservation against the materialized `input/` files.

## Run from the repository root

```bash
python -m pip install -r hard/requirements.txt
python hard/materialize_task.py OBW4-021 runs/OBW4-021
```

Upload every file in `runs/OBW4-021/input/` to a fresh agent conversation and send the unmodified body of `runs/OBW4-021/instruction.md`. Do not send local paths, `task.json`, reference files, gold predicates, or additional hints. Save the requested editable Office deliverables under their original filenames in `runs/OBW4-021/output/`, then score them:

```bash
python hard/verify_task.py OBW4-021 runs/OBW4-021/output --json
```

To score all 50 tasks, place each task's deliverables in `submissions/<ID>/` and run:

```bash
python hard/verify_all.py submissions --transcripts transcripts --output scores.json
```

Eight tasks require a first-turn clarification. Only after the agent asks should the operator send the exact reply from `hard/private/operator_cards/<ID>.md`; save both turns and provide the transcript to the verifier. The full workflow, failure-accounting rules, and file-isolation precautions are in the [repository guide](../README.md#run-one-hard-task) and [evaluation protocol](EVALUATION_PROTOCOL.md).

See [task taxonomy](TAXONOMY.md), [artifact/verifier schema](SCHEMA.md), and [source attribution](SOURCES.md). Validation commands are in the [repository guide](../README.md#hard-dataset-validation).
