# Changelog

## 0.5.2 frontier50

- Resolved confusion between review status and release status according to requests, approvals, and the semantics of the Word control table. Late-amendment tasks no longer require an unapproved new status.
- Changed the preservation baseline to each task's actual materialized input. Added checks for non-target Excel cells, non-target PPT text, native data and notes, and non-target visible Word text.
- Clarification tasks now verify actual questions and the fixed operator reply. When a complete deliverable is missing, all checks for that file fail.
- See `QA_AUDIT_0.5.2.md` for the pre-release audit and known limitations. Scores under this version cannot be mixed directly with scores from prior scoring rules.

## 0.5.1 frontier50

- Corrected hard conflicts in several tasks: gold management-table columns, business-key rows, native chart categories or points, and signed versions now match the input evidence.
- Materialization now supplies each later task's stated starting Actual. Capital-project and public-company tasks also include the target business keys in native charts and management tables, without revealing coordinates in task instructions.
- Adjusted the scale of approved amounts in capital-project tasks so approvals, workbooks, native charts, and management tables use consistent magnitudes. These fixes affect only task-specific materialized inputs.
- Removed checks for slide-title changes not authorized by the business request in new v0.5 tasks. Four evidence tasks whose approvals explicitly require title repair retain those checks. Tasks 049 and 050 also no longer require a report-status change.
- Duplicate-label tasks permit equivalent audit wording and multiple clearly separated new log records while still requiring evidence of the business key, approval source, and disposition of same-label distractors.
- Word replacement checks now require both the new wording to appear and the old wording to disappear from visible body text. Missing PPT table or chart objects fail, and malformed Office packages yield diagnosable failures instead of aborting batch scoring.
- Added independent `qa/preflight_alignment.py` checks of gold against approvals, adjacent formulas, and materialized inputs, plus deliberately incorrect cases in `qa/adversarial_smoke.py`. Prior WorkBuddy scores cannot be treated as official v0.5.1 scores without a new first-attempt run.

## 0.5.0 frontier50

- Retained the 20 v0.4 tasks and their verifier behavior.
- Added 30 frontier hard tasks to form the complete 50-task suite.
- Added parallel subtasks, dependency cascades, partial approvals, late amendments, evidence repair, scoped clarification, calculation repair without release, split release, and business-key localization among duplicate labels.
- Each new task includes a third correspondence attachment to strengthen source-precedence reasoning and introduce distractors.
- Added `legacy20`, `new30`, `full50`, and failure-mode tags to the catalog.
- Expanded self-checks to all 50 tasks, continuing to require all reference outputs to pass and untouched baselines to score zero on semantics.
