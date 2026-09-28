# Hard-tier task taxonomy

The taxonomy is organized around real-workflow failure modes rather than file formats. Every task includes Excel, PowerPoint, and Word.

| Profile | Workflow | Tasks | Primary failure modes |
|---|---|---:|---|
| `full_close` | Full close from exception repair through the release gate | 4 | full_close |
| `restatement` | Restate according to source precedence and synchronize evidence | 4 | restatement |
| `hold` | Identify unresolved conflicts and hold part of a release | 4 | hold |
| `policy` | Apply a new threshold while preserving unapproved matters | 4 | policy |
| `interactive` | Clarify missing approval information before coordinated edits | 4 | interactive |
| `dual_independent` | Process two independent approved matters while preserving unauthorized fields | 4 | parallel-subtasks, scope-boundary, cross-file-consistency, no-version-roll |
| `dependent_cascade` | Repair formulas and downstream artifacts in dependency order | 4 | dependency-order, formula-repair, native-object-editing, release-gate |
| `partial_approval` | Separate approved from rejected matters and preserve the boundary | 4 | mixed-approval, preservation, source-precedence, audit-log |
| `late_amendment` | Apply a late correction to an issued version while maintaining version lineage | 4 | late-breaking-change, version-lineage, cross-file-consistency, native-chart |
| `evidence_repair` | Repair source and audit evidence without changing reported values | 4 | provenance, notes, audit-log, minimal-change |
| `scoped_clarification` | Clarify incomplete approval scope before the minimal authorized edit | 4 | clarification, no-premature-edit, scope-boundary, post-clarification-execution |
| `formula_chain_release` | Repair a calculation chain without prematurely opening the release gate | 2 | formula-repair, release-gate, minimal-change, preservation |
| `split_release` | Handle releasable and frozen sections of one report in parallel | 2 | partial-release, parallel-status, source-conflict, version-lineage |
| `duplicate_label_correction` | Locate a business key among duplicate labels and synchronize the correction | 2 | duplicate-labels, business-key-localization, native-chart, distractor-resistance |

## Cross-cutting capability tags

- `business-key-localization`: Find the correct business object among duplicate labels, adjacent objects, and historical records.
- `source-precedence`: Distinguish signed approvals, request memos, meeting excerpts, and withdrawn proposals.
- `dependency-order`: Repair a formula or verify a source before updating charts, narrative, and release status.
- `parallel-subtasks`: Handle multiple independent or partially dependent matters in one request.
- `minimal-change`: Edit only authorized objects while preserving unapproved fields and collaboration metadata.
- `native-object-editing`: Keep PowerPoint charts, tables, and speaker notes natively editable.
- `audit-log`: Append to, rather than overwrite, Issue Log and Change Log entries; keep the status of separate matters distinct.
- `clarification`: Detect missing critical fields, pause editing, ask complete questions, and execute accurately after the reply.
- `delivery-reliability`: Deliver all three edited files rather than stopping at analysis, a plan, or copies of the original files.

## Recommended reporting

Report strict pass, semantic score, preservation score, interaction score, first-attempt artifact rate, and time to first valid artifact together. Break results down by profile and failure-mode tag so one average does not obscure distinct failure modes.
