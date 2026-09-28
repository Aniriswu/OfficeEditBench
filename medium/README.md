# Medium tier · OBM-001–070

These 70 tasks require localized edits or a small number of related changes to realistic Office files. Their difficulty comes from locating business keys, interpreting definitions, preserving formulas and native objects, synchronizing files when needed, respecting approval boundaries, and leaving unrelated content intact—not from file size alone. The goal is to distinguish successful and unsuccessful work by capable office agents. **Tasks and scoring rules were not reverse-engineered to produce a predetermined 50% pass rate.**

| IDs | Cohort | Main task types | Tasks |
|---|---|---|---:|
| OBM-001–010 | `pilot/` | Benchmark-authored service, inspection, procurement, reporting, and decision materials | 10 |
| OBM-011–030 | `cohorts/retail_ops/` | Workbooks derived from retail, flight, energy, and other open data; a few two-file and interactive tasks | 20 |
| OBM-031–050 | `cohorts/cross_media/` | Single- and two-file business edits across Excel, PowerPoint, and Word | 20 |
| OBM-051–070 | `cohorts/sector_reports/` | Word and PowerPoint edits to sector reports and operational briefs | 20 |

By primary deliverable, there are 30 Excel, 20 PowerPoint, and 20 Word tasks. Some also require editing a second file. See [`design/TASK_MATRIX.tsv`](design/TASK_MATRIX.tsv) for the task matrix and [`design/SOURCES.md`](design/SOURCES.md) for source decisions. Public data provides reproducible samples and business context; fictional approvals, organizations, people, and task narratives were authored for this benchmark. Each cohort's manifest or README describes its source and synthesis boundaries.

## Evaluation protocol

1. Use a **fresh, empty conversation** for each task. Upload only the actual attachments in that task's `tasks/<ID>/input/` directory. Do not provide file paths alone or upload `private/`, references, gold specifications, or verifiers. If the agent can browse the local filesystem, first copy the input files byte-for-byte to a temporary directory outside the repository containing only that task's attachments. Use a separate account or configuration, or filesystem permissions, to prevent access to the benchmark repository, run logs, and previous answers. A new conversation does not necessarily clear cross-conversation memory or skills; if isolation is incomplete, disclose the test environment rather than describing the result as a cold-start blind test.
2. Send the body of `instruction.md` verbatim. If the task explicitly requires clarification, send the evaluator's fixed reply only after the agent asks its first-turn question. Do not send the reply file's title or path, and retain the agent's original first response.
3. Put the agent's first formally delivered Office files in a submission directory, retaining the filenames requested by the task. A text-only answer, missing or unreadable file, or unauthorized edit may receive partial credit or fail.
4. Run the medium-tier verifier from the repository root:

```bash
python medium/verify_task.py OBM-001 /path/to/submission --json
```

`OBM-029` also requires the original first-turn clarification text in the submission directory. Its `instruction.md` and `cohorts/retail_ops/README.md` specify the filename and fixed-reply boundary. Do not reveal the fixed reply before the initial question.

The output fields `score`, `semantic_score`, and `preservation_score` all use a 0–100 scale. `passed` is true only when all required checks for that task pass. Atomic checks differ by cohort, so these scores are diagnostic; the medium-tier raw mean should not be treated as directly comparable to the hard-tier mean on a shared difficulty scale.

Tasks that check formula results require LibreOffice, or `OFFICEEDITBENCH_SOFFICE` pointing to `soffice`. If reliable recalculation is unavailable, the verifier should fail explicitly rather than trust a potentially stale cached value. Dependencies are listed in each cohort's `requirements.txt`. Before a formal run, review the cohort READMEs, the [overall QA audit](QA_AUDIT.md), and the second independent audits for [001–030](QA_SECOND_AUDIT_OPS.md), [031–050](QA_SECOND_AUDIT_CROSS.md), and [051–070](QA_SECOND_AUDIT_SECTOR.md).

## Optional visual QA

The frozen task inputs and verifiers are included. Optional visual-QA scripts find LibreOffice and `pdftoppm` on `PATH`, or accept `OFFICEEDITBENCH_SOFFICE` and `OFFICEEDITBENCH_PDFTOPPM`; DOCX previews additionally require `OFFICEEDITBENCH_DOCX_RENDERER` to point to a compatible renderer script. `OFFICEEDITBENCH_FONTCONFIG` can select a host-specific Fontconfig file; on macOS, the supplied sample config is used by default. None of these local tool paths is an agent input.

## Validation

For every task, demonstrate that the reference passes, an untouched input does not pass, and an unauthorized edit is rejected. Derive the target answer independently from the input and instruction without reading gold. Where applicable, add counterexamples with a wrong value, wrong object, missing file, or damaged native object, plus file-opening and rendering checks. Each cohort retains machine-readable QA results and known limitations. These checks increase confidence but do not exhaust every valid answer or failure mode. If a scoring defect is found during testing, preserve the original scores, version the fix, and rescore all affected submissions consistently.
