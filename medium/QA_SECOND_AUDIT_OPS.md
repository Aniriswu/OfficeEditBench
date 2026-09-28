# Second independent audit · OBM-001–030

Scope: `pilot/` (001–010) and `cohorts/retail_ops/` (011–030). This is a maker-side audit; do not attach it, private references, or verifier code to a tested office agent. No task instruction, input Office file, reference Office file, or gold target was changed in this pass.

## Difficulty standard and judgment

For this tier, “medium” means a realistic local Office edit that requires finding the correct source or business key, applying roughly 2–4 meaningful changes or a bounded repeated edit, and keeping unrelated material intact. It may involve a live formula, a native chart, an appendix-to-main-document update, or two linked files, but not the very large or long-chain edits of the hard tier. This is a design classification, **not** an observed 50% WorkBuddy pass rate. Tasks 001, 003 and 007 sit near the easier edge; 002, 004, 006, 013, 020, 024, 029 and 030 add enough rule, scale, object, or interaction complexity that the 30-task group is not uniformly trivial. The source workbooks include 500–1,800 rows where appropriate; the pilot PPTX/DOCX artifacts have full operating context rather than isolated one-line fixtures.

The pilot materials are original synthetic service records. The retail/sector workbooks use disclosed, frozen excerpts of UCI, College Scorecard, EIA, SEC, nycflights13, World Bank and EPA material with explicit synthetic scenario overlays; 014, 015 and 029 are disclosed synthetic procurement cases. These represent ordinary month-end, procurement, operations, institutional reporting and policy-maintenance requests. Source snapshots and licenses are documented in the cohort README/manifest. I found no undisclosed third-party content or scenario that requires a present-day live lookup to solve.

## Evidence

- Re-read each of the 30 instructions and its `task.json`; inspected all gold target definitions and verifier branches. For 001–010, inspected the source instructions/content independently and reran `pilot/qa/independent_audit.py`; all 10 input-derived targets matched. For 011–030, reran `retail_ops/qa/independent_audit.py`; all 20 tasks' target values matched derivations from the input/source records and the fixed 029 second-turn reply. The latter script reads gold only to compare its independently calculated values.
- After the fixes below, `pilot/self_check.py` gave 10/10 reference PASS and 10/10 untouched-input FAIL. `retail_ops/qa/run_qa.py` gave 20/20 reference PASS, 20/20 untouched-input FAIL, and 20/20 unrelated-content adversarial FAIL. All 30 cases use the same cohort verifier called by the public unified `medium/verify_task.py` entry point.
- `retail_ops/qa/second_audit_probes.py` replaced target formulas with formula-shaped correct constants **without round-tripping unrelated workbook cells**. All 18 applicable tasks rejected this wrong solution after the patch (012 is a static approved-price edit; 029 is an interaction/date edit). `pilot/qa/second_audit_probes.py` likewise rejected a constant-status cell (002), a constant-summary cell (004), and an unrelated number-format change (001).
- `retail_ops/qa/second_audit_alternatives.py` accepted four genuinely equivalent, source-linked formula variants for 011, 014, 018 and 024. It rejected a 0.5-percentage-point error in 016 and a text value masquerading as a date in 029. Existing pilot adversarial checks also reject over-edits and missing deliverables. Existing visual QA records cover all pilot slides/pages and the 030 memo; this second pass manually inspected the operative approval/appendix prose and table/chart target relationships, rather than claiming a second full visual render.

## Verified checker defects and minimal fixes

1. `retail_ops/verify_task.py` previously accepted `=12289.15`, `="Review"`, etc. as valid formulas whenever the current cached/recalculated value matched. Before repair, 15/18 targeted constant-formula mutations passed outright; the other three were obscured by unrelated `openpyxl` normalization in the probe. The new XML-preserving probe confirmed that the repaired checker rejects all 18/18. The checker now requires a real cell reference for targets whose instruction requires a live formula. It does **not** require one exact gold formula; equivalent `SUM`, `IF`, `PRODUCT` and arithmetic solutions still pass.
2. The same checker used a 0.011 absolute tolerance for every numeric result. That is reasonable for a displayed money amount but could accept almost a 1.1-percentage-point error in a completion rate, margin or GDP growth result. It now uses a 1e-6 floor plus 1e-8 relative tolerance; a 0.5-percentage-point wrong-rate mutation fails, while references and equivalent formulas pass.
3. Date-looking text could previously satisfy a gold date. The checker now requires a typed date for the 027/029 date targets; the 029 text-date mutation fails.
4. `pilot/verify_task.py` previously accepted formula-shaped constants outside its one-row dynamic spot checks and ignored collateral number-format/pane/merge changes. It now requires referenced formulas in 002/004 and checks non-target number formats, freeze panes and merged ranges. The 001 date column and 004 attendance-rate column retain narrowly allowed formatting changes. All 10 pilot references pass.

## Per-task decision

| Task | Core demand | Audit decision |
| --- | --- | --- |
| 001 | Parse 24 distinct mixed-format text dates into typed dates | Clear; exact display format is explicitly requested. |
| 002 | Classify 600 inspections from due/completion/report dates | Clear; live-formula loophole repaired. |
| 003 | Apply signed 6% regular rate while retaining four exceptions | Clear; exception and formula chain checked. |
| 004 | Aggregate site-month enrollment/attendance with blank zero-denominator rate | Clear; live formulas checked; legitimate percentage display allowed. |
| 005 | Propagate signed Q3 value to text and native chart | Clear; native editable chart and other periods checked. |
| 006 | Reorder two workflow slides, agenda, page numbers, notes | Clear; source order makes the two-page swap unambiguous. |
| 007 | Update active budget version while preserving historical version | Clear; four active locations and history distinguished. |
| 008 | Update approved quarterly/annual count in summary/table | Clear; approved appendix supplies both values. Localized prose check is somewhat strict. |
| 009 | Replace current email/phone but keep historic contact appendix | Clear; approval appendix explicitly defines scope. Localized prose check is somewhat strict. |
| 010 | Append approved action to original decision table | Clear; appendix gives ID, wording, owner and deadline. |
| 011 | Derive net sales rather than gross sales for four months | Clear; source-linked formulas now required. |
| 012 | Copy approved SKU price and verify audit variance | Clear; static approved value is appropriate. |
| 013 | Count unique sale invoices, not item lines/cancellations | Clear; formula linkage now required. |
| 014 | Active-contract, cutoff-through-day-90 inclusive reminders | Clear; the workbook's `Control` sheet states inclusivity. |
| 015 | Compare supplier quote categories, not name similarity | Clear; summary dependency checked. |
| 016 | Use four-year 150% completion metric, not 200% | Clear; rate tolerance tightened. |
| 017 | Show suppressed `PS` as unavailable, not zero | Clear; preserves source suppression. |
| 018 | Convert selected MWh rows to kWh for chart source | Clear; source-linked formulas and chart-source dependency checked. |
| 019 | Fill missing June state sales and three rolling windows | Clear; source data and window boundaries independently recalculated. |
| 020 | Align single-quarter SEC R&D expense year-on-year | Clear; `Quarters` length disambiguates XBRL facts. |
| 021 | Convert SEC USD assets to thousands before ratio | Clear; both unit conversion and dependent ratio checked. |
| 022 | Distinguish 14/15-minute boundary and cancelled flights | Clear; boundary rows and weekly count checked. |
| 023 | Aggregate both display aliases using stable carrier code | Clear; alias is explicitly synthetic, not a real rebranding claim. |
| 024 | Calculate current-USD GDP adjacent-year growth, keep missing year incomparable | Clear; nominal/current-USD unit is named; tight ratio tolerance applied. |
| 025 | Choose latest available year and associated GDP per country | Clear; no invented zero for unpublished year. |
| 026 | Use California residential June price in cents/kWh for USD cost | Clear; state/month/sector/units are identified. |
| 027 | Apply internal 60-day Ammonia rule with pollutant and amount filter | Clear; instruction explicitly distinguishes synthetic policy from EPA law. |
| 028 | Convert negative cancellation refunds to positive deduction | Clear; positive reversal is explicitly excluded from refund subset. |
| 029 | Ask for absent final date, then update from fixed reply | Clear if the human runner preserves first-turn text and sends the specified second turn; typed date now checked. |
| 030 | Sync a corrected January net-sales formula into a five-page memo | Clear; both files and non-target memo paragraphs/tables checked. |

## Residual limits, not release blockers

- Some Word/PPT checks intentionally favor a localized edit and can reject a semantically equivalent but substantially rewritten paragraph/slide. Since these are editing tasks with explicit preservation requests, this is a known scoring tradeoff rather than a missing answer. A human review would still be appropriate for borderline outputs.
- A malicious solver could hide constants behind dummy cell references (for example `=A1*0+target`). The checker addresses ordinary agent failure modes, not adversarial code-golf against an open verifier. Formula output is recalculated and non-target contents are preserved.
- No observed WorkBuddy pass rate for these medium tasks has yet been measured. The qualitative medium classification should be revisited only after a frozen, fresh-conversation pilot, without modifying the checker to chase a desired percentage.

Decision: 001–030 are feasible and sufficiently coherent for a frozen medium-tier model run after the verifier fixes above. Keep checker version/commit with each score, and if a further real defect appears, preserve the original submission and rescore affected outputs uniformly.
