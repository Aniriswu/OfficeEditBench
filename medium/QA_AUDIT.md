# Medium tier release audit · OBM-001–070

This audit is maker-side evidence, not participant instructions. The benchmark remains an open, reproducible edit test; the reference files and verifier rules must not be attached to the office agent.

## Independent unified-entry checks

Using the repository-level `medium/verify_task.py` entry point and the bundled Python runtime, the maintainer reran all 70 known-good references and all 70 untouched `input/` directories on 2026-09-24 (Asia/Shanghai):

| Probe | Result |
|---|---:|
| Task IDs unique, task metadata and declared input files present | 70/70 |
| Known-good reference accepted | 70/70 |
| Untouched input rejected | 70/70 |
| Score scales and verifier exit codes parse consistently | 70/70 |

The four cohort QA records additionally report independent target derivation without reading gold/reference, and representative wrong-value, wrong-target, missing-output, over-edit and native-chart/structure mutations. These probes increase confidence in feasibility and discrimination; they do not prove that every legitimate alternative edit will pass. See `pilot/qa/QA.md`, `cohorts/cross_media/qa/QA.md`, `cohorts/retail_ops/qa/qa_results.json`, and `cohorts/sector_reports/qa/qa_results.json` for details.

As a packaging smoke test, a clean `git archive` of the release commit was unpacked outside the working tree. One reference and one untouched-input submission from each of the four cohorts produced the expected pass/fail outcomes through the unified entry point, confirming that ignored local build and preview files are not required for normal scoring.

Rendered input/reference review covered the relevant PowerPoint and Word artifacts; actual workbook dimensions and chart counts are in each cohort's QA data. The principal remaining limitations are (1) some Word checks expect a localized minimal edit and may reject an equivalent paraphrase, (2) parts of the synthetic business material use a consistent house style, and (3) no office-agent pass-rate calibration has yet been completed for this medium tier. The design target is moderate difficulty, not an engineered 50% pass rate.

During source-audit cleanup, only provenance labels were corrected: `OBM-033` and `041` are original synthetic contract materials, while `OBM-035` and `042` reuse the CC0 `nycflights13` sample derived from BTS. No task instruction, source Office file, gold value, reference output, or verifier check was changed for those labels.

For a formal run, freeze the release commit before collecting outputs. If a checker defect is later found, keep the original score and transcript, make a versioned checker change, and re-score every affected submission consistently.

## Second maker-side audit

Before the first medium-tier model run, three independent reviewers divided the 70 tasks into [001–030](QA_SECOND_AUDIT_OPS.md), [031–050](QA_SECOND_AUDIT_CROSS.md), and [051–070](QA_SECOND_AUDIT_SECTOR.md). They inspected the instructions, inputs, expected business changes, and verifier branches, then tested targeted wrong answers and plausible alternatives. This identified real checker defects, including constant formulas accepted as live calculations, an overly wide rate tolerance, incomplete protection of contract fields and chart data, and a clarification question incorrectly treated as a premature decision. The repairs target those defects; they do not adjust the benchmark toward any agent's output.

After the repairs, the maintainer again ran every task through the public unified entry point: **70/70 references passed and 70/70 untouched inputs failed**. Cohort reports include additional adversarial probes and several answers derived directly from inputs without relying on reference files. No task instruction, input Office file, gold target, or reference Office file was changed during this second audit.

Release judgment: the 70 tasks are feasible and sufficiently discriminating for a frozen medium-tier blind run. “Medium” here means a bounded real-world edit with a few meaningful changes, source/approval reasoning or native-object handling, and preservation of unrelated content; it is not a promise of a 50% pass rate. Known limits remain: some localized prose checks can reject less-direct but valid paraphrases, and several scenarios have visibly synthetic house-style packaging. Borderline outputs may need human adjudication; any subsequently confirmed verifier defect should be versioned and uniformly re-scored, not patched toward one agent's answer.
