# Second independent audit: OBM-031–050

This is a pre-calibration audit of the 20-task cross-media medium cohort. It was
performed after the cohort's original maker QA and before using office-agent
results to estimate difficulty. No WorkBuddy output was consulted or used to
change an expected answer.

## Acceptance basis and difficulty

I read all 20 user-facing instructions, checked every declared input and
deliverable against files on disk, and reviewed the independent derivation of
targets from the *public input* Office files. Each task has a recoverable
source of authority: a signed/approved value, public source row, definition,
or source workbook. The edits are bounded: a few linked values or pieces of
prose, a native chart/table, alt text, or notes, while preserving surrounding
material. Six tasks cross two files; eleven edit an existing 12–16-slide deck;
three use a source workbook but return only an edited deck. This fits a
**medium** tier operationally: more than one obvious text substitution, but no
giant file or long dependency chain. A few single-deck items are at the easier
edge, and cross-file/chart-data items are at the harder edge. The suite's
actual model pass rate cannot be promised without a blind agent run.

The source samples and license ledger were checked against `cohorts/cross_media/SOURCES.md`.
The cohort's internal approvals and prose are synthetic but plausibly situated
around real public education, electricity, GDP, flight, retail, and SEC-style
records. Shared deck styling is more uniform than a real collection of
corporate files; that limits visual diversity, not answerability.

## Independent checks

| Check | Result |
| --- | ---: |
| Public input / instruction / deliverable consistency | 20/20 |
| Public-input target derivation (`qa/independent_audit.py`) | 20/20 |
| Author references against the updated verifier | 20/20 pass |
| Untouched inputs against the updated verifier | 0/20 pass |
| Original wrong-answer / out-of-scope / missing-gap attacks | 41/41 rejected |
| New targeted false-positive and false-negative probes (`qa/second_audit.py`) | 14/14 expected verdicts |

The new probes include three `=constant` formula attacks and three equivalent
dynamic formulas; a wrong table status, an extra far-away spreadsheet cell,
wrongly ordered and synonym-based image alt text, two valid narrative
paraphrases, a visually correct chart cache paired with stale editable workbook
data, and a complete alternate OBM-045 answer built **from its input deck and
approval page only**. That alternate output passed the verifier without
reading or copying the author reference during construction.

## Substantive verifier repairs

1. **OBM-034–036:** A formula containing only the frozen correct constant used
   to pass. The verifier now recalculates a private copy after a controlled
   upstream data change. Equivalent functional formulas still pass; hard-coded
   formula constants fail.
2. **OBM-033:** The two target contract rows in the Word table were previously
   checked only for new dates. Their non-date cells now must remain unchanged.
3. **OBM-046:** Alt text previously needed three keywords in any order, so an
   incorrect step sequence passed. It now checks ordered steps while allowing
   normal synonyms.
4. **Native PPT charts:** A corrected chart cache with an old embedded Excel
   data sheet used to pass. The verifier now follows each chart's OOXML
   relationship and confirms category and series values agree with the
   editable workbook. This catches edits that would revert when a human opens
   **Edit Data**.
5. **OBM-045 and OBM-050:** A truthful “data unavailable” or “not displayed”
   paraphrase used to fail despite the correct native chart. The narrative
   checks now accept these phrasings while still rejecting the old false-zero
   claim.
6. **Workbook scope:** Value changes in newly created cells outside the
   source used range are now detected, rather than checking only old cells.

The repairs are narrow and evidence-driven. No task instruction, public input,
gold metric, or author reference was changed. The verifier does not demand
identical formula strings or whole-archive bytes. The new tests are preserved
as `cohorts/cross_media/qa/second_audit.py` and its JSON output.

## Remaining bounded limitations

Natural-language checks cannot prove every possible paraphrase correct or
catch every contradictory sentence. They check the central numeric/definition
claims, target scope, and source-preservation signals; human review remains
useful for borderline prose. PPT object positions, styling, and color fidelity
are not exhaustively scored. The original cohort QA rendered input/reference
decks and Word files; this second audit focused on task semantics and verifier
discrimination rather than repeating every visual inspection. An empirical
50% model pass rate is a hypothesis, not a verified property.

On this evidence, OBM-031–050 are suitable to freeze for blind medium-tier
testing with high, not absolute, confidence. Further verifier changes should
be driven by a demonstrated task/verifier defect rather than by a particular
agent's output.
