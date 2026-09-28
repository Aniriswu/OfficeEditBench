# v0.5.2 pre-release audit

This round aimed to align task instructions, approvals, materialized inputs, and the verifier. It was not intended to make any tested agent's historical answers easier to pass. This version was fixed before testing began. Any later evaluation-side defect should be addressed in a patch release while preserving both original and revised scores.

## Deterministic fixes

- **Release boundary:** An independent reading of the OBW4-023 request and approval found that some partial-approval tasks had placed still-pending matters in the release-status field, or described an unapproved exception tolerance as approved. The four partial-approval tasks now update only the approved threshold and review status, explicitly preserving the tolerance and release status. Related clarification, evidence-repair, formula-repair-without-release, restatement, and interactive-update tasks now write review status to the correct Word control-table field rather than release status, according to their respective evidence. Four late-amendment tasks have no approval for a new report status, so that hard requirement was removed while retaining version lineage and the existing release status.
- **Baseline alignment:** Materialization adjusts shared `fixtures/` into the actual input supplied to the agent for each task. The former preservation check compared against the shared template and could reject legitimate preservation. It now uses the task's materialized input as its baseline.
- **Preservation coverage:** Excel compares non-target cells and formulas cell by cell, while allowing target cells and rows appended to the end of logs. PowerPoint checks non-target slide text, native chart and table data, and speaker notes. Word checks non-target visible paragraph text and continues to check comments, revisions, bookmarks, hyperlinks, and structure.
- **Localization and interaction:** Word status checks locate the uniquely labeled control-table field, and preservation checks anchor specific paragraphs. Placing new wording elsewhere in the document no longer counts as an update. Clarification tasks use the complete transcript of the first assistant turn and fixed operator reply, distinguishing a mention of a field from an actual question about it. Runs that deviate from the fixed reply are marked protocol-incomparable.
- **Missing-deliverable scoring:** When an entire deliverable is missing, all semantic and preservation checks for that file fail. This avoids an inflated partial score from losing only one small missing-file item.

## Validation methods

`qa/preflight_alignment.py` independently checks business keys, approved amounts, management-table fields, versions, and adjacent formula rules against task-visible approvals and materialized inputs. It also checks the authorized scope of release and review states. `self_check.py --references` checks that constructible correct outputs are not falsely rejected; `baseline_check.py` checks that untouched inputs do not pass; and `qa/adversarial_smoke.py` tests counterexamples involving wrong locations, unauthorized edits, same-label distractors, non-target Excel cells, speaker notes, interaction replies, and missing files.

Reference outputs are constructed from gold and are **not independent proof**. This round also included an independent manual derivation of the OBW4-023 approval scope. The v0.5.1 audit retains an independent OBW4-050 solution that did not read gold. These checks establish a release gate for a controlled benchmark; they do not exhaustively validate every semantically equivalent natural-language answer.

## Regression results for this round

- Static structure: 50/50 passed.
- Independent approval and materialized-input alignment: 50/50 passed.
- Untouched inputs: 50/50 strictly failed, each with semantic score 0, preservation score 100, and combined score 20. Details are in `qa/baseline_check_v052.json`.
- Reference outputs: 50/50 strictly passed, each with semantic and preservation scores of 100. Details are in `qa/reference_check_v052.json`.
- Deliberately incorrect samples: 12/12 rejected, including missing entire deliverables, unauthorized edits, non-target content changes, and interaction-protocol violations.

These are evaluation-side release checks, not scores for a tested agent. WorkBuddy was not rerun in this round.

## Remaining limitations

- Free text is still evaluated through deterministic keyword, field, and location rules; semantically correct but substantially different wording may require separate review. Formula requirements are aligned with adjacent business rules rather than a general algebraic-equivalence proof.
- Preservation compares visible content and key structures. It does not guarantee identical rendering, pagination, or every style pixel in every Office application.
- The repository publishes gold for reproducibility and is therefore unsuitable as a leak-resistant public leaderboard. Official ranking would require a hidden scoring service and unpublished tasks.
- Old v0.5.1 scores cannot be mixed directly into official v0.5.2 statistics. Old deliverables may be rescored for diagnosis, but official comparisons should record first attempts under a fixed protocol.
