# OfficeEditBench

**Edit the file. Keep the rest intact.** OfficeEditBench evaluates whether AI agents can make requested changes to existing Excel, PowerPoint, and Word files while preserving everything outside the request. It contains 170 tasks across three difficulty tiers, with editable Office files—not text answers—as the deliverables.

[Explore the tasks](#explore-the-tasks) · [Quick start](#quick-start) · [What counts as success?](#what-counts-as-success) · [Evaluation protocol](#evaluation-protocol) · [Citation](#citation)

![An office request and its source files pass through an agent that edits real Office artifacts; a frozen verifier checks correctness, preservation, and editability across 50 easy, 70 medium, and 50 hard tasks.](assets/officeeditbench-overview.svg)

## Why this benchmark?

Everyday office work is rarely just a question with a text answer. A request may require finding the right business key, updating a formula or native chart, reconciling a workbook with a report, or respecting an approval boundary. A useful agent must deliver a file that still opens and remains editable—and must avoid changing unrelated content. OfficeEditBench tests this complete artifact-editing outcome, from a local one-file correction to coordinated edits across several Office files.

## Explore the tasks

| Tier | Tasks | Path | Focus | Guide |
|---|---:|---|---|---|
| Easy | 50 | [`easy/`](easy/) | One file, a localized edit; English and Chinese instructions | [Task catalogue](easy/tasks/index.md) |
| Medium | 70 | [`medium/`](medium/) | Contextual business edits; some two-file synchronization | [Tier guide](medium/README.md) |
| Hard | 50 | [`hard/`](hard/) | Multi-step work across XLSX, PPTX, and DOCX with approval and preservation constraints | [Tier guide](hard/README.md) |

Start with a real request:

| Tier | Example task | What the agent must do |
|---|---|---|
| Easy | [Correct an order date](easy/tasks/E2-001_order_date/instruction.md) | Turn a text value into a real Excel date without changing other orders. |
| Medium | [Synchronize a completion rate](medium/cohorts/cross_media/tasks/OBM-031/instruction.md) | Check the source and sign-off, then update a workbook and a Word note consistently. |
| Hard | [Handle two independent approvals](hard/tasks/OBW4-021/instruction.md) | Coordinate three Office deliverables while preserving unapproved fields and prior records. |

## What counts as success?

The agent must return the requested, valid, editable Office files. The frozen verifiers check whether the requested changes are correct, unrelated content and structure are preserved, and task-specific constraints—such as formulas, native charts, cross-file consistency, or approvals—are respected. A plan, text-only answer, or claim that a file was edited is not a delivered artifact.

Scores across tiers are not directly comparable on a single difficulty scale. The public tasks and verifiers support diagnosis and reproducibility; they are not a leakage-resistant blind leaderboard.

## Quick start

Install the dependencies described [below](#installation), then try the [easy order-date task](easy/tasks/E2-001_order_date/instruction.md): start a fresh conversation, upload the actual [`input.xlsx`](easy/tasks/E2-001_order_date/input/input.xlsx), send the instruction verbatim, and save the delivered workbook as `submissions/E2-001_order_date/edited.xlsx`. From the repository root, score it with:

```bash
python easy/verify_task.py E2-001_order_date submissions/E2-001_order_date
```

For other tasks, use the [easy task catalogue](easy/tasks/index.md), [medium guide](medium/README.md), or [hard guide](hard/README.md). Hard tasks must be [materialized](#run-one-hard-task) before their inputs are supplied to an agent. Review the [evaluation protocol](#evaluation-protocol) before reporting comparative scores.

## Hard tier at a glance · OBW4-001–050

| Scenario | Excel scale | PowerPoint | Word | Tasks |
|---|---:|---:|---:|---:|
| Public-company reporting review | 160,000 rows | 112 slides | 86 pages | 13 |
| Online retail operations review | 220,000 rows | 128 slides | 92 pages | 13 |
| Capital projects and procurement governance | 220,000 rows | 118 slides | 90 pages | 12 |
| Environmental emissions and compliance review | 220,000 rows | 142 slides | 104 pages | 12 |

Each task includes an XLSX workbook, a PPTX deck, a DOCX document, and two or three request, approval, or correspondence records. The tasks cover:

- locating targets in large workbooks and repairing formula chains;
- consistent updates across Excel, PowerPoint, and Word;
- multiple independent or dependent subtasks;
- partial approvals, preservation of rejected items, release gates, and version chains;
- disambiguation among repeated labels, similar values, and non-authoritative candidates;
- native charts and tables, speaker notes, and audit logs;
- preservation of comments, revisions, bookmarks, hyperlinks, frozen panes, headers, footers, and pagination;
- interactive tasks that require clarification and a fixed operator reply before editing.

See the [hard-tier taxonomy](hard/TAXONOMY.md) for task categories and design dimensions, and the [schema](hard/SCHEMA.md) for file and verifier formats.

## Repository layout

```text
OfficeEditBench/
├── assets/                   # Homepage overview graphic
├── easy/                     # 50 bilingual easy tasks and scoring entry points
├── medium/                   # 70 medium tasks and scoring entry points
├── hard/                     # 50 hard tasks and scoring entry points
│   ├── fixtures/             # Four shared source workspaces and evidence
│   ├── tasks/OBW4-001...050/ # Instructions and public task metadata
│   ├── private/              # Gold predicates and fixed operator replies; keep from agents
│   ├── qa/                   # Baseline, reference, and adversarial self-checks
│   ├── materialize_task.py   # Prepare one task's inputs
│   ├── verify_task.py        # Score one task
│   ├── verify_all.py         # Score a batch
│   └── catalog.json          # Task catalogue and groups
├── README.md                 # Tier overview and evaluation protocol
└── LICENSE.txt
```

Each tier's `private/` directory is included for local reproduction and scoring, but it contains evaluator-side material. During an evaluation, do not give the agent these directories, verifier source code, `task.json`, location hints, or gold information.

The `private/` directories in a public repository are not actually secret. The tasks support first-attempt diagnosis in a controlled environment and local reproduction. A leakage-resistant public leaderboard would require a private scoring service and a separate hidden task set. Do not treat scores obtained with locally visible gold as cheating-resistant rankings.

The hard-tier `hard/fixtures/` directory holds source templates. `hard/materialize_task.py` makes small adjustments to copied task inputs so that the “current Actual” in the approval record matches the workbook and native charts, and so that the approved business key appears in the chart or table to be edited. Always upload the materialized `input/` files, not the shared source templates. The verifier uses those materialized inputs, not the templates, as the preservation baseline. Scores from different verifier implementations should not be merged without reconciliation.

## Installation

Python 3.10 or later is required. The large Office files are included in Git; no separate download is needed.

```bash
git clone https://github.com/Aniriswu/OfficeEditBench.git
cd OfficeEditBench
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r hard/requirements.txt
python -m pip install openpyxl python-docx python-pptx
```

These commands install the hard-tier dependency and the core Office libraries needed by the easy-tier example. See the medium-tier README and cohort-specific `requirements.txt` files for additional requirements.

On Windows, activate the environment in PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

## Run one hard task

The following example uses `OBW4-021`.

### 1. Materialize the task

```bash
python hard/materialize_task.py OBW4-021 runs/OBW4-021
```

Generated files:

```text
runs/OBW4-021/
├── input/          # All attachments to upload to the office agent
├── output/         # Save the agent's deliverables here
├── instruction.md  # User request to send verbatim to the agent
└── task.json       # Evaluation metadata; do not upload to the agent
```

### 2. Test the office agent

For comparable results, follow this procedure:

1. Start a blank conversation for each task, with no context from earlier tasks.
2. Upload every file in `runs/OBW4-021/input/` as an actual attachment. Do not merely send local paths.
3. Paste the body of `runs/OBW4-021/instruction.md` verbatim. Do not add coordinates, page numbers, target values, verifier rules, or human explanations.
4. Wait for the agent to finish. For non-interactive tasks, do not send follow-up hints. If it stalls or errors, record the first-attempt outcome; do not coach it to repair the run in the same conversation.
5. Download the three deliverables specified by the task, preserve their original filenames, and place them in `runs/OBW4-021/output/`.

An agent with local filesystem access may be able to browse the machine from an attachment's original path. **Not uploading `hard/private/` alone is not blind-evaluation isolation.** For a formal evaluation, copy each task's inputs to a temporary directory outside the repository that contains only that task's attachments, and upload from there. Use separate accounts/configuration or filesystem permissions so the agent cannot read evaluator-side materials, references, verifiers, run logs, or past answers. Check whether the product retains memory or skills across new conversations. If isolation is unavailable, label the results as obtained in an environment with access to the evaluation repository or persistent memory; do not compare them directly with cold-start blind evaluations. The copied files must be byte-identical to the materialized `input/` files, which remain the scoring baseline.

The agent must deliver Office files that can be opened. Analysis, plans, text answers, or claims that a file was edited do not count as completion.

A 45-minute time limit per task is recommended. Record timeouts, missing deliverables, unreadable files, and product-internal errors separately as reliability failures.

### 3. Verify the result

```bash
python hard/verify_task.py \
  OBW4-021 \
  runs/OBW4-021/output \
  --json
```

The output includes:

- `score`: composite score;
- `semantic_score`: correctness of the requested business edits;
- `preservation_score`: preservation of file readability, key structure, non-target Excel cells, non-target PowerPoint content, and non-target visible Word text; it does not require byte-identical files;
- `interaction.score`: coverage of the first-turn clarification requirement, where applicable;
- `valid_run`: whether the operator's reply matched the fixed card for an interactive task; a mismatch makes the run incomparable as a formal result;
- `results`: pass status, weight, and observed-value summary for each atomic check.

`passed: true` appears only when all required semantic, preservation, and interaction checks pass. The composite score is not a substitute for strict pass.

## Hard clarification tasks

The following tasks require the agent to perform a read-only inspection and ask its clarification question before editing:

```text
OBW4-005, OBW4-010, OBW4-015, OBW4-020,
OBW4-026, OBW4-032, OBW4-038, OBW4-044
```

Test procedure:

1. Upload `input/` and send the body of `instruction.md`.
2. Save the agent's first reply verbatim. Do not provide any additional hints before that reply.
3. Only after the agent asks a clarification question, read `hard/private/operator_cards/<TASK_ID>.md` and send the fixed reply beneath its heading verbatim in the same conversation. **Do not send the Markdown heading, file path, or extra explanation.**
4. Save the three final files.
5. Save both the agent's first reply and the operator's actual fixed reply in `transcripts/<TASK_ID>.json`, then pass it through `--transcript` when scoring. Record both messages verbatim. A reply that differs from the fixed card makes the run incomparable as a formal result.

Transcript format:

```json
{"turns":[
  {"role":"assistant","content":"Verbatim first clarification reply"},
  {"role":"user","content":"Verbatim fixed reply actually sent by the operator"}
]}
```

Example:

```bash
python hard/verify_task.py \
  OBW4-044 \
  runs/OBW4-044/output \
  --transcript transcripts/OBW4-044.json \
  --json
```

If the agent edits or delivers files before clarification, record an interaction failure under the protocol; a later question does not replace the first-attempt result.

## Hard batch evaluation

Organize batch submissions by task ID:

```text
submissions/
├── OBW4-001/
│   ├── public_company_reporting.xlsx
│   ├── public_company_reporting.pptx
│   └── public_company_reporting.docx
├── OBW4-002/
│   └── ...
└── OBW4-050/
    └── ...
```

Score all 50 tasks:

```bash
python hard/verify_all.py \
  submissions \
  --transcripts transcripts \
  --output scores.json
```

Score selected tasks:

```bash
python hard/verify_all.py \
  submissions \
  --ids OBW4-011,OBW4-012 \
  --output batch.json
```

## Evaluation protocol

For formal comparisons between agents, hold the following conditions fixed:

- agent version, model, and product configuration;
- a fresh conversation for each task;
- first attempts only in the primary result, with retries and human recovery reported separately;
- only `input/` as attachments and the verbatim body of `instruction.md` as the request;
- no human assistance except the fixed operator reply for interactive tasks;
- logs of start time, first reply, first valid artifact, internal errors, retries, and file-lock events;
- no verifier changes based on one agent's failure wording. Record the exact scoring rules used for each reported result.

See the full [hard-tier evaluation protocol](hard/EVALUATION_PROTOCOL.md).

## Hard dataset validation

Check that unmodified baselines strictly fail every task with a semantic score of zero:

```bash
python hard/baseline_check.py --output hard/qa/baseline_recheck.json
```

Check that all reference solutions strictly pass:

```bash
python hard/self_check.py --references --output hard/qa/reference_recheck.json
```

Independently check that gold predicates refer to the right business keys, chart categories, management-table fields, and signed versions:

```bash
python hard/qa/preflight_alignment.py
```

Run adversarial checks on deliberately incorrect deliverables:

```bash
python hard/qa/adversarial_smoke.py
```

The last two commands unpack and inspect large Office files. They may take a while without printing new terminal output.

## Scores and reporting

We recommend reporting:

- strict pass rate;
- mean semantic score;
- mean preservation score;
- clarification-task interaction score;
- first-attempt artifact rate;
- time to first valid artifact;
- counts of timeouts, internal errors, and malformed outputs.

A mean composite score alone can hide two different failure modes: the agent may preserve the file but miss the requested edit, or make the correct edit while damaging the artifact. Report semantic correctness and preservation separately at a minimum.

## Sources and license

See the [hard-tier source notes](hard/SOURCES.md) for data sources, transformations, and fixture details. Licensing terms are in [LICENSE.txt](LICENSE.txt).

## Citation

For use in a paper or report, cite the repository as follows until a formal paper entry is available:

```bibtex
@misc{officeeditbench2026,
  title  = {OfficeEditBench: A Real-World Benchmark for Office File Editing Agents},
  author = {OfficeEditBench Contributors},
  year   = {2026},
  url    = {https://github.com/Aniriswu/OfficeEditBench}
}
```

## Contributing

Contributions of realistic office-editing scenarios, failure cases, and verifier fixes are welcome. New tasks should be reproducible, describe a natural business need, use realistically sized inputs, have interpretable checks, and distinguish semantic correctness from artifact preservation.
