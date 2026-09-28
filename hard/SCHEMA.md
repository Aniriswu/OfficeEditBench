# Benchmark schema

## Public task metadata

Each `tasks/<task-id>/task.json` specifies task identity, scenario, profile, inputs, read-only source attachments, three deliverables, structural invariants, difficulty, and failure-mode tags. Each of the 30 newer tasks has three read-only business attachments.

## Private gold

`private/gold/<task-id>.json` contains atomic semantic and preservation checks. For clarification tasks, it also contains first-turn clarification concepts, a reference first-turn response, and the fixed operator reply.

Supported operations include Excel cell and formula edits, append-only logs, and preservation of specified cells; PowerPoint native chart points, titles, text boxes, native tables, speaker notes, global text edits, and preservation of specified text; Word text replacements, control-table fields, and preservation of specified text; and structural and collaboration-metadata invariants across all three file types.

Preservation is measured against each task's materialized `input/`, not the original shared `fixtures/` template. Excel streaming comparison checks values and formulas in all non-target cells while allowing changes to target cells and rows appended to the end of audit sheets. PowerPoint comparison checks non-target text, native chart and table data, and speaker notes. Word comparison checks non-target visible paragraph text, along with comments, revisions, bookmarks, hyperlinks, headers, and footers. The comparison is semantic; identical ZIP bytes are not required.

`docx_control_field` locates the value column by a unique label in the first column of the control table. `docx_preserve_text` with a `prefix` anchors a unique paragraph. Thus, putting a new status elsewhere does not substitute for updating the correct field, and release-status preservation is not misjudged merely because `working draft` appears elsewhere in the body.

Log checks require fields for one issue to appear in the same new record. Parallel issues use different record groups so an agent cannot incorrectly merge Open and Closed states.

Some duplicate-label tasks use `match_scope: new_records_combined` to permit the governed object, distractor, and disposition to be documented across several new records. Matching remains limited to new records for the same business key, while structured fields such as Owner, Status, and Version are checked separately.

Duplicate-label tasks also use `ppt_preserve_all_slide_titles` and `ppt_preserve_non_target_native_data` as negative checks on unauthorized title changes and changes to other native chart points or management-table cells. This prevents full credit when the target is corrected but a same-label distractor is inadvertently changed.
