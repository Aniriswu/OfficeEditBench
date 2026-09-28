# Pilot QA record (OBM-001–010)

The ten user-facing tasks were built as original synthetic office records. No source rows, prose, images, or logos were copied from third parties; the public service-management sources in `SOURCES.md` informed only workflow choice. The tasks were not tuned to any office agent's outputs.

## Feasibility and verifier checks

- Known-good reference: **10/10 PASS** using `self_check.py`.
- Unedited input baseline: **10/10 FAIL**.
- Independent derivation: **10/10 matched** using `qa/independent_audit.py`, which never opens `private/gold/`. It derives dates, statuses, rates, summaries, approved versions, and Word changes from `instruction.md` plus the input attachment before comparing against the reference. A second agent independently reviewed OBM-001, 003, and 005 without opening gold/reference and found each target unambiguous.
- Over-edit mutation: **10/10 rejected**, each by a preservation check. Wrong-value mutation: **3/3 rejected**. Missing deliverable: **10/10 rejected** using `qa/adversarial_check.py`.
- OBM-002–004 are recalculated with LibreOffice; when recalculation cannot run, the verifier records a failed availability check instead of treating formula caches as conclusive.

`self_check.json`, `independent_audit.json`, `adversarial_check.json`, and `size_audit.json` retain the machine-readable details. The probes cover representative mistakes, not every conceivable wrong answer.

## Observable input scale and manual visual QA

| Task | Input scale | Visual/structural review |
| --- | --- | --- |
| 001 | XLSX 4 sheets; 800 request rows | Rendered all four sheets' headers and sample records; 24 mixed-format text dates visible in the request table. |
| 002 | XLSX 4 sheets; 600 inspection rows | Rendered all four sheets; due/completion data, report-date setting, status summary, and asset register visible. |
| 003 | XLSX 4 sheets; 700 purchase rows | Rendered all four sheets; signed rate, four exception invoices, and formula-derived tax columns visible. |
| 004 | XLSX 4 sheets; 500 attendance rows plus 48 site-month summary rows | Rendered all four sheets; blank source summary, site directory, and zero-registration months visible. |
| 005 | PPTX 12 slides; one native editable chart; notes on all 12 | Rendered every input/reference slide. Chart, signed-data page, main metric page, and supporting operational context are legible; no clipping found. |
| 006 | PPTX 12 slides; notes on all 12 | Rendered every input/reference slide. Reordered pages, agenda, visible page numbers, and content-linked notes remain coherent. |
| 007 | PPTX 12 slides; notes on all 12 | Rendered every input/reference slide. Four active version locations and a separate historical comparison are readable. |
| 008 | DOCX 7 rendered pages; one statistics table | Rendered all input/reference pages; summary, Q4/annual table, and audit appendix readable without overflow. |
| 009 | DOCX 8 rendered pages | Rendered all input/reference pages; two active contact sections and both historical/approval appendices readable. |
| 010 | DOCX 6 rendered pages; one action table | Rendered all input/reference pages; the appended ACT-09 row wraps inside the table cell but does not overflow or create a seventh page. |

Slide visible-text densities after the visual revision (including title, footer, and page marker) are 98–157 characters/page for 005, 121–199 for 006, and 122–144 for 007. The decks include non-target context rather than 12 repetitions of a one-line placeholder. Word documents contain 1,399–2,392 paragraph characters with task-specific operational procedures; their page counts come from actual rendering, not metadata. Workbook rows contain distinct record IDs and several useful operational fields, although the records are deliberately synthetic and show deterministic patterns.

Word rendering on this macOS host required an explicit Fontconfig file to expose the available Chinese fonts to the bundled LibreOffice; `build/fonts.conf` is the local QA helper. A render using a relative Fontconfig path produced missing glyphs and was discarded. Final visual inspection used the absolute path and confirmed proper Chinese display. The office files themselves do not depend on that path.

## Scope decisions

The verifier checks semantic requirements and preserves non-target content, but does not demand byte-identical OOXML packages. It intentionally accepts equivalent correct formatting when formatting was not part of the request. The only visual requirement made explicit in a task and checked is OBM-006's visible page-number update after reordering. The pilot is a feasibility gate, not a calibrated claim that medium tasks will yield a 50% pass rate on WorkBuddy or another agent.
