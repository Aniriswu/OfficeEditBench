# Medium-tier second independent audit: OBM-051–070

This audit covers only the 20 tasks in `cohorts/sector_reports`. The business answers agree with the input evidence and the tasks are feasible. The review found and fixed three confirmed verifier false accepts and three confirmed false rejects of valid answers, including clarification wording. After the fixes, all 80 existing regression cases across the 20 tasks—reference, untouched input, out-of-scope edit, and wrong target—produced the expected judgments. This supports formal testing but does not mean the automatic verifier accepts every reasonable paraphrase.

## Medium-difficulty criterion

These are mostly bounded edits of the kind an office worker would request: roughly seven-page Word files or 13–15-slide presentations. They typically have two to four related edit points and require preserving history, other tables or pages, or citations. At most one evidence workbook and one clarification turn are involved. They do not require a long chain of multi-file production, processing hundreds of thousands of rows, or extensive restructuring. On this scale, 051, 053, 063, 064, 066, and 067 are at the upper end of medium; most others are medium, while 060 is a relatively easy style repair. This assessment reflects workload and opportunities for error; rules were not adjusted to target a 50% pass rate.

## Task-by-task review

| ID | Realistic request and key boundary | Assessment |
|---|---|---|
| 051 | Correct follow-up and closure order in a training deck, keeping agenda, speaker notes, and slide references aligned | Feasible; upper-medium |
| 052 | Separate the current renewal-committee decision from a historical snapshot; update a native table | Feasible; medium |
| 053 | Align a flight-delay threshold, 12 sampled records, and a native chart, with cancellations handled separately | Feasible; upper-medium |
| 054 | Reconcile retail gross sales, refunds, and net sales without overwriting source gross sales | Feasible; medium |
| 055 | Update a weekly report's status and expiry date by contract key while leaving the historical appendix intact | Feasible; medium |
| 056 | Distinguish C150_4 and C200_4 observation windows without making a causal claim | Feasible; medium |
| 057 | Change only the current rule and table for an internal PM2.5 review threshold | Feasible; medium |
| 058 | Correct the UA 783 event date and 15-minute classification boundary | Feasible; medium |
| 059 | Convert residential electricity consumption from MWh to kWh without altering prices or commercial volume | Feasible; medium |
| 060 | Repair the actual Word style of two second-level headings | Feasible; relatively easy |
| 061 | Use the latest World Bank observation for 2022 while leaving 2023–24 missing | Feasible; medium |
| 062 | Separate an approved 30-day payment term from an unapproved 15-day draft | Feasible; medium |
| 063 | Ask about approval of two competing policy definitions before editing to the approved one | Feasible; upper-medium |
| 064 | Keep visible section numbering, internal hyperlink anchors, and a process table in sync | Feasible; upper-medium |
| 065 | Distinguish similar action-item IDs and use the sign-off date as the closure date | Feasible; medium |
| 066 | Retrieve a value by UNITID and C150_4 from an attached read-only workbook | Feasible; upper-medium |
| 067 | Filter an attached workbook to California in 2024-06 and calculate the residential-to-total share | Feasible; upper-medium |
| 068 | Synchronize Chinese and English time slots with a table while preserving the registration hyperlink | Feasible; medium |
| 069 | Update a pilot delay and risk narrative without treating a pending launch as approved | Feasible; medium |
| 070 | Synchronize attendance and A-12 vote counts without changing other motions | Feasible; medium |

`qa/independent_audit.py` also cross-checked task facts against approval documents, frozen public samples, or source workbooks in the inputs. This verifies source evidence; it is not equivalent to a human independently completing each task. Four additional targeted solutions were constructed from `tasks/*/input` without reading gold or reference Office files: heading styles in 060, payment terms in 062, the post-clarification definition in 063, and workbook calculations in 067. All four received 100 from the repaired verifier. They cover distinct mechanisms: styling, approval semantics, two-turn interaction, and cross-file calculation.

## Confirmed defects and fixes

1. `OBM-053`: A mutation changed the native chart category label `Late` to `Early` in an otherwise correct reference, preserving the values. The old verifier still returned 100. It now compares category labels for each plot; the mutation is rejected with 75.
2. `OBM-062`: A damaged Word footer still received 100 from the old verifier. It now compares visible header and footer text, styles, tables, and anchors; the mutation is rejected with 75.
3. `OBM-062`: An independent answer used wording equivalent to "payment within 30 calendar days" from the approved input record. The old gold used "complete payment within 30 calendar days" and a different table phrasing, so the valid answer received 25. Exact source-supported alternatives were added for these two targets, and the independent answer now passes. This is not a loose keyword-only rule: a misleading mutation asserting that a valid invoice need not be submitted is still rejected.
4. `OBM-067`: A correct 32.76% residential share expressed in a different natural sentence received 62.5 from the old verifier. This manually checked equivalent phrasing was added and now passes.
5. `OBM-063`: The old rule treated a genuine question about whether plan A or B was finally approved as an advance decision. Conversely, it accepted a response that asked for confirmation while claiming the file had already been edited under plan B. The rule now distinguishes the complete question from explicit preapproval editing language. The former passes and the latter is rejected with 85.

The review script is `cohorts/sector_reports/qa/second_audit_sector.py`. It runs alongside the 80 existing regression controls and four clarification/hyperlink adversarial cases in `qa/protocol_adversarial.py`. The fixes touched only this cohort's `verify_task.py`, not task instructions, inputs, references, or gold.

## Remaining limitations

- Word and PowerPoint natural-language targets are generally checked as localized edits close to the original wording. Beyond the verified alternatives above, a semantically correct but extensive rewrite may still be rejected by strict string comparison. The automatic pass rate should be interpreted as a strict rate for completion under local-preservation constraints. For near-perfect failures, especially a single narrative field, retain the original score and separately annotate a human equivalence judgment rather than changing rules in response to one agent. The verifier cannot honestly be claimed to cover every paraphrase.
- `first_turn.txt` for `OBM-063` contains first-turn text saved by the evaluator. A final submitted text file alone cannot cryptographically prove that the text preceded the second turn. Formal evaluation should retain the conversation or operator log and collect it under a fixed procedure, not let the agent create it after the fact.
- The contracts, weekly reports, flights, energy, and board-meeting scenarios represent common office requests; public numerical fields, units, and snapshots are traceable. Still, many files reuse a common section structure and generic prose, and some contain `OfficeEditBench`, `benchmark`, or procedural hints. They are plausible synthetic workplace materials, not unmodified files from real institutions. This limits ecological realism without making the answers indeterminate or the verifier wrong. If future work prioritizes genuinely native materials over realistic needs, it should release a new version rather than silently replacing materials in a frozen evaluation.
- Re-rendering the `OBM-062` input with the bundled LibreOffice runtime and the repository's `FONTCONFIG_FILE=medium/pilot/build/fonts.conf` displays Chinese correctly and preserves normal layout. Without that font configuration, Chinese can appear blank or as boxes. This is a rendering-environment false alarm, not missing DOCX content.

Reviewers did not adjust this cohort's gold or repair rules based on existing WorkBuddy outputs. The patch should be frozen as a versioned verifier update before the formal medium-tier run. If collected outputs need rescoring, rerun all affected tasks under the same rules.
