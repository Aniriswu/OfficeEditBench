# v0.5.1 audit of all 50 tasks

This revision did not treat WorkBuddy's answers as ground truth. Its outputs only flagged possible issues. Decisions to change a task or verifier were based on the request, signed approvals, correspondence, materialized Office inputs, and independent counterexample tests visible for that task.

## Deterministic issues corrected

- In some tasks, the gold specification pointed to a non-target chart point, the wrong management-table row or column, or a version inconsistent with the signed approval. These conflicts could mark a correct business edit as wrong, or an edit to the wrong target as correct.
- For later tasks, the stated existing Actual differed from the shared template, and some PPT target business keys were initially absent. Materialization now creates a task-specific starting state consistent with that task's approval. The shared large files remain templates; cell coordinates are not disclosed in the task instructions.
- In the capital-project scenario, some approved amounts differed by several orders of magnitude from the selected native chart. The materialized inputs now use an approval scale consistent with the relevant department business key in the chart and management table. The approval and PPT for OBW4-048 also received a visual inspection.
- Gold checks requiring an unauthorized slide-title or report-status change were removed from the affected tasks. Four evidence-repair tasks whose approvals explicitly require a title correction retain that check.
- The verifier for duplicate-label tasks now checks that non-target objects with the same label remain unchanged. It permits multiple new audit records tied to their respective business keys and does not require a single English phrasing.
- A Word replacement no longer passes merely because the new wording appears somewhere in the file: the old wording must also disappear from visible body text. Malformed Office packages produce diagnosable failures without aborting batch scoring.

## Intended challenges retained

Large-scale coordination across three files, formula chains, approval precedence, partial approval, release gates, interactive clarification, duplicate-label localization, and preservation of unauthorized fields and native Office objects remain evaluation targets. They are not relaxed because a particular agent fails.

## Validation results

- Static structural checks passed for 50/50 tasks.
- Materialized inputs matched the approvals on business keys, amount calculations, versions, management-table fields, report states, and adjacent formula rules for 50/50 tasks.
- Untouched inputs strictly failed for 50/50 tasks, with semantic score 0 and preservation score 100.
- An OBW4-050 example solved independently from the task instructions and attachments passed; its answer was not constructed by reading gold or a reference output.
- Deliberately altered non-target titles, same-label distractor chart points, target chart points, fake Word replacements, and malformed PPT packages were rejected.
- The final full regression of all 50 reference outputs is recorded in `qa/reference_check_v051.json`.

## Remaining limitations

- Free text is checked with deterministic keywords and structural rules. Semantically correct Chinese or English wording that differs substantially may still require manual review. Formula checks favor expressions consistent with adjacent business rules rather than proving general algebraic equivalence.
- The public repository currently tracks `private/gold`. This supports local reproduction but is not a secure hidden test. A public leaderboard would need a non-public scoring service and additional hidden tasks.
- Agent scores obtained under v0.5.0 cannot simply be relabeled as official v0.5.1 results. First attempts must be rerun with inputs materialized by this version.
