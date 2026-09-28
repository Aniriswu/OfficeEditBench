# Easy tier quality review

## Scope and decisions

- Exactly 50 tasks: XLSX 20, PPTX 20, DOCX 10. English 25, Chinese 25. One input file and one narrow edit request per task.
- Edit types are deliberately broader than title changes: spreadsheets include dates, values, assumptions, and formulas; slides include 11 cover edits, 7 body/action-copy edits, one color edit, and one native-table edit; documents include 5 table headers, 2 titles, and 3 action lines.
- The easy boundary excludes external research, multi-file synthesis, ambiguous approvals, and full-deck/report redesign. A few source files are large, but the target is a labeled local field or a small adjacent formula range.
- Task descriptions use realistic decision-makers, identifiers, units, and preservation constraints. Synthetic memos identify working/training context; they do not claim to be genuine organizational records.
- A rejected draft used some Chinese Word documents that rendered with missing glyphs in the bundled LibreOffice environment. They were replaced with 10 original, one-page English memos. The rejected draft is not part of this task pack.

## Verifier confidence

The recorded QA probes in [`qa/summary.json`](qa/summary.json) give:

| Probe | Strict passes | Expected |
| --- | ---: | --- |
| Correct reference answers | 50 / 50 | 50 / 50 |
| Unedited input files | 0 / 50 | 0 / 50 |
| Correct target plus one unrelated change | 0 / 50 | 0 / 50 |

The two focused XLSX near misses in [`qa/adversarial_report.json`](qa/adversarial_report.json) are also rejected: a string that only *looks* like the requested date, and a hard-coded number in place of the requested formula. All 50 references and mutants are readable Office ZIP packages with valid CRCs, checked during verification. The private reference output is not an observed model result.

The verifier is deliberately semantic and compact. It checks target values, formula/date types, workbook sheet/hidden/freeze/merge structure, slide object order/geometry/text/table editability, document paragraph/table structure, and non-target cells/text. It does not fully inspect image pixels, slide notes/animations, all document styling, or visual line breaks. It may reject an otherwise usable answer if the editor changes unrelated formatting or rewrites an equivalent formula. Scores are diagnostic weights; strict pass requires every reported check.

## Visual and application checks

- All 10 DOCX reference answers were rendered, and each occupies one legible page under [`qa/render_docx`](qa/render_docx). Titles, units, table headers, data, action lines, and footer were inspected visually.
- Two PPTX reference answers were opened in native Microsoft PowerPoint: Chinese body copy (`E2-030_deck_034`, slide 3) and an English editable table (`E2-024_table_apac`, slide 4). The revised Chinese text, APAC Q2 value 128, surrounding boxes, footers, and slide layouts displayed correctly.
- The bundled LibreOffice slide renderer omitted Chinese glyphs even for a minimal newly authored test slide; its blank Chinese preview was therefore treated as a **renderer limitation**, not evidence that the PPTX content is missing. Native PowerPoint plus OOXML semantic checks were used for this sample. The other PPTX tasks have semantic checks, but have not all received native visual spot checks.

## Remaining limitations

This is benchmark-construction QA, not a validation of any agent's performance. Bilingual coverage is at the task-set level; cross-language score comparisons would benefit from paired translations and human equivalence review. Office-version and font differences can affect presentation appearance, so end-to-end evaluations should spot-check representative outputs in the target application.
