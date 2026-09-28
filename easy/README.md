# OfficeEditBench Easy — 50 tasks

This is the 50-task easy tier. Browse the [`task catalogue`](tasks/index.md); its machine-readable counterpart is [`tasks/index.json`](tasks/index.json). There are 20 XLSX, 20 PPTX, and 10 DOCX tasks; 25 instructions are in English and 25 in Chinese. Each task is tagged `difficulty: easy` and `language: en` or `zh` in its metadata.

## Difficulty and realism

Every task concerns **one supplied Office file** and a narrow, plausible workplace request: correct an order field or formula, update an approved assumption, polish one slide's copy, change a card color or table value, or clarify a memo title, table header, or action line. The requested fact or wording is in the instruction; a solver need not research outside sources, reconcile conflicting evidence, or author a new document. Most cases change one object or cell; the largest spreadsheet edit fills four adjacent monthly formulas. Longer source workbooks and decks provide realistic context, but are not themselves a request to analyze the entire file.

The English tasks use English-source workbooks, slides, and short memos. Chinese tasks include Chinese-source workbooks/decks and Chinese-language business instructions. This tests both language settings, **not** universal readability of every individual task: a fully language-neutral comparison would require paired translations with equivalence review.

Selected inputs use source fixtures under [`fixtures/legacy_easy`](fixtures/legacy_easy); others draw on [`medium/`](../medium/). The 10 DOCX inputs under [`fixtures/docx`](fixtures/docx) are one-page, synthetic working memos with illustrative figures and clear owners/actions. They are not real approvals, filings, or carrier incident records. Public-data attribution and reuse terms are in the repository's [source notes](../hard/SOURCES.md), [license](../LICENSE.txt), and medium-cohort source manifests. Each task records its source task/file and input SHA-256.

## Layout

- `tasks/E2-.../input/input.{xlsx,pptx,docx}`: file to give the tested assistant.
- `tasks/E2-.../instruction.md`: canonical task prompt in its tagged language.
- `tasks/E2-.../task.json`: target and provenance metadata.
- `verifier_core.py`, `verify_task.py`, `verify_all.py`: semantic grading.
- `qa/`: private reference answers and verifier QA. **Do not give this directory or `task.json` target fields to the tested assistant.**
- `tools/`: Python utilities for fixture preparation and verifier QA.

The frozen inputs, reference answers, and verifiers are included. The optional utilities are not needed to run or score the tasks.

For a run, create a fresh conversation per task, provide only that task's instruction and input file, and save the returned edited Office file as `submissions/<task_id>/edited.<ext>`. Then run:

```bash
python easy/verify_all.py submissions --output easy_run_report.json
```

Or inspect one case:

```bash
python easy/verify_task.py E2-001_order_date submissions/E2-001_order_date
```

The verifier checks the requested value and its type (for example, real date versus date-looking text, formula versus hard-coded result), key Office structure, and non-target text/cells. It intentionally does **not** attempt pixel-perfect layout grading or every OOXML feature. See [`QA.md`](QA.md) for validation and limitations. A passing private reference answer is a verifier self-test, **not** a WorkBuddy score.
