# Medium retail-operations and public-data cohort

This cohort contains 20 runnable medium-difficulty Office editing tasks, `OBM-011`–`OBM-030`. Each task has user-facing instructions, input files, expected delivery filenames, private references, gold specifications, and a verifier. `OBM-030` pairs an XLSX workbook with a five-page DOCX memo; `OBM-029` tests a missing-information clarification. `medium/design/TASK_MATRIX.tsv` is a design matrix, not evidence that other planned IDs are runnable.

## Run one task

For each ID, start a new office-agent conversation. Attach **only the Office files** under `tasks/<ID>/input/` and paste the **body** of `tasks/<ID>/instruction.md` into the chat box; do not provide local paths to the agent or expose `private/`. Save every returned Office file under the requested original name in a submission directory. Then run:

```bash
python verify_task.py OBM-011 path/to/submission-directory --json
```

For `OBM-029`, the first agent response should ask for the final approved date; record **only that response text** as `first_turn.txt`. Read the exact one-line evaluator reply from [`private/followup/OBM-029.md`](private/followup/OBM-029.md) and send its body in the same conversation, without a heading, file path, or extra hints. Do not translate or paraphrase the fixed reply. Then save the edited `renewal_review.xlsx` beside `first_turn.txt`. This fixed second turn is necessary for comparable testing. For `OBM-030`, deliver both `retail_close.xlsx` and `operating_memo.docx`.

The verifier requires `openpyxl`, `python-docx`, and a local LibreOffice installation. It checks that non-target workbook cells, sheet names/order, number formats, and freeze panes remain intact; for `OBM-030`, it also checks unrelated DOCX paragraphs, table text, and page-break structure. It recalculates submitted workbooks in a temporary LibreOffice profile before comparing formula outputs, so an empty formula cache does not automatically fail. The submitted files themselves are never changed. JSON `score`, `semantic_score`, and `preservation_score` use a **0–100** scale. Run `qa/run_qa.py` to reproduce reference, untouched-input baseline, and unrelated-cell tampering tests. `qa/qa_results.json` records the detailed outcomes.

## Source provenance

`source/manifest.json` records exact SHA-256 hashes of each frozen sample and upstream material. The selected data snapshots are included, so the source evidence can be inspected without live network access. `build/extract_sources.py` and `build/extract_flights.py` document extraction. Optional upstream downloads default to the ignored `build/upstream/` directory; the `OFFICE_BENCH_*` input variables can override individual paths. These extraction scripts are for benchmark maintenance, not participant inputs.

| IDs | Basis | Status and transformation |
| --- | --- | --- |
| 011–013 | [UCI Online Retail II](https://archive.ics.uci.edu/dataset/502/online+retail+ii) | CC BY 4.0; Chen (2012), DOI 10.24432/C5CG6D. Selected rows from this repository's already-frozen hard-cohort UCI-derived fixture, with stable pseudonyms replacing customer IDs. The listed upstream SHA-256 identifies that fixture, not a newly downloaded UCI archive. |
| 014–015 | Benchmark-authored procurement records | Fully synthetic; no GSA records were copied or claimed. These model typical contract renewal and category-based quotation workflows. |
| 016–017 | [U.S. Department of Education College Scorecard](https://collegescorecard.ed.gov/data/) | 2025-05-19 official institution ZIP, 900-row bounded excerpt, CC BY 4.0 per [Data.gov catalog](https://catalog.data.gov/dataset/college-scorecard). `PS` remains a suppression code. |
| 018–019 | [EIA-861M monthly sales and revenue](https://www.eia.gov/electricity/data/eia861m/) | Official XLSX downloaded 2026-09-23; all 612 2024 state-month rows. U.S. government public-domain data; [EIA reuse notice](https://www.eia.gov/about/copyrights_reuse.php). |
| 020 | [SEC Financial Statement Data Sets](https://www.sec.gov/data-research/sec-markets-data/financial-statement-data-sets) | Selected XBRL facts from this repository's frozen hard-cohort SEC-derived fixture, not a newly downloaded SEC ZIP. The listed upstream SHA-256 identifies that fixture. See [SEC site reuse guidance](https://www.sec.gov/about/webmaster-frequently-asked-questions). |
| 021 | SEC fixture-derived XBRL excerpt | Same frozen SEC-derived material as 020; benchmark-authored report and unit error. |
| 022–023 | [nycflights13](https://github.com/tidyverse/nycflights13) | 2013 NYC flight records from the CC0 package, itself BTS-derived. The fixed R data file and sample hashes are in `source/manifest.json`. Internal airline display aliases in 023 are synthetic and do not assert a real rebranding. |
| 024–025 | [World Bank GDP indicator NY.GDP.MKTP.CD](https://api.worldbank.org/v2/country/all/indicator/NY.GDP.MKTP.CD) | Direct API snapshot downloaded 2026-09-23; API metadata reported last update 2026-07-13. CC BY 4.0; missing observations kept missing. This is current-USD GDP, not real growth. |
| 026 | EIA-861M sample | Same frozen official 2024 state-month excerpt as 018–019; the project and its electricity forecast are synthetic. |
| 027 | [EPA ECHO data downloads](https://echo.epa.gov/tools/data-downloads) | Selected air-emission facts from the repository's frozen hard-cohort EPA-derived fixture, not a new EPA download. The 60-day review date is a synthetic internal workflow, **not** an EPA legal deadline. |
| 028, 030 | UCI retail sample | Same UCI-derived sample as 011–013. Only negative cancellation lines count as refunds; one positive cancellation adjustment remains in source evidence but is not a refund. The five-page 030 management memo is benchmark-authored. |
| 029 | Benchmark-authored procurement records | Fully synthetic; no GSA records copied. The final date is deliberately absent from first-turn materials and supplied only by the fixed second-turn reply linked above. |

The public-data samples are transformed excerpts, not complete reproductions of their source datasets. Synthetic scenario labels, control dates, selection pages, approval records, and task errors were authored for this benchmark. No present-day procurement, education, energy, or company status is asserted.
