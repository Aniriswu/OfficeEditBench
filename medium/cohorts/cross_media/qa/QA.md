# QA record · OBM-031–050

This document records the maker-side acceptance gate. It is deliberately separate from user-visible task instructions.

## Executability and verifier checks

- Known-good author references: 20/20 pass (`self_check.py reference`).
- Unedited input baselines: 20/20 fail (`self_check.py baseline`).
- Wrong-answer and out-of-scope edit probes: 40/40 rejected (`qa/adversarial_check.py`), with one of each type per task. A 41st regression probe strips only the missing-value gap display setting from OBM-045 and is rejected. These are representative attacks, not a proof against all possible errors.
- Independent target derivation: 20/20 match (`qa/independent_audit.py`), using only public input workbooks/decks/documents to derive each expected number, date, series order, missing-value interpretation or alt-text sequence before comparing to the reference. This script does not open `private/gold/` or import the verifier.
- Formula tasks 034–036 are actually recalculated with LibreOffice. Cached values alone are not accepted.
- All six reused frozen sample JSON files were re-hashed against `../retail_ops/source/manifest.json`; 6/6 hashes match.

The first reference run exposed five checker defects rather than task defects: hard-coded text markers for three source-dependent values, a negated phrase misread as a positive claim, and a picture API attribute error. The checks were corrected against the public data and semantics, then the entire reference/baseline/attack suite was rerun. A separate visual review caught a real reference-artifact issue in OBM-045: blank chart cells rendered as a false fall to zero until OOXML explicitly set `dispBlanksAs=gap`. That display setting is now part of the verifier, and a targeted mutation proves its removal fails. No check was changed to match any office agent's answer.

## Scale and visual inspection

The machine-readable [`size_audit.json`](size_audit.json) records input bytes, actual XLSX sheet dimensions, slide counts, native charts/tables/pictures, notes and visible-text density, and DOCX rendered page counts. Core task-facing scale:

- 031–036: four or five workbook sheets, 612–1,400 source rows where applicable, plus a 6–7 page Word memo or a 12–14 slide deck.
- 037–047: 12–16 slide decks. The 17 decks in this cohort retain native charts (including two-chart updates), a native milestone table, or accessible flow images as the task requires. Speaker notes are present on every slide.
- 048–050: 13–16 slide decks plus a read-only 4-sheet source workbook with 612–1,200 rows. The returned artifact is the PPT only.

All three Word input and reference pairs and all seventeen PPT input/reference pairs were rendered. Slide contact sheets and page PNGs are intentionally ignored build artifacts at `build/.visual/`; the reviewer inspected every reference montage, the key before/after target pages, and selected input montages. Chinese text renders with the bundled LibreOffice on this host when `build/fonts.conf` is supplied. After the OBM-045 gap fix, no page overflow, detached chart, false zero line, invisible image or clipped table was observed in those inspections. The added source-evidence tables make the data lineage visible within each deck; the document sections include operational checks, hand-off and provenance context rather than pages of placeholder text. The PPT decks share a house layout and remain more uniform than real enterprise portfolios; this is a realism limitation, not an ambiguity in the edit target.

## Scope decisions

The verifier checks native chart data and editability, image alt text, speaker notes, approved spreadsheet values/formulas, cross-file narrative consistency, and preservation of unrelated content. It does not compare archive bytes or reject harmless style changes. For source-only workbook tasks 048–050, no workbook output is required; changing a local copy of a read-only source is not scored because the task asks only for a revised deck. Public-source attributions, hashes and reuse notes are in [`SOURCES.md`](../SOURCES.md).
