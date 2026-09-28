# Source and license ledger · OBM-031–050

This cohort reuses **frozen, bounded samples** from `../retail_ops/source/`, not new downloads made by this builder. The shared [`manifest.json`](../retail_ops/source/manifest.json) records each sample's exact SHA-256, upstream file hash, URL, transformation, and license note. User-facing Office artifacts contain selected rows, labels and charts from these samples; the internal prose, approvals, contract identifiers, and training flows are benchmark-original. The source workbook or deck itself also identifies the frozen source and time period.

| Code | Tasks | Material actually used | Provenance / reuse condition |
| --- | --- | --- | --- |
| ED_C | 031, 039, 050 | College Scorecard 2025-05-19 frozen institution rows | [Official ZIP](https://ed-public-download.scorecard.network/downloads/Most-Recent-Cohorts-Institution_05192025.zip); shared manifest notes CC BY and records the direct-download hash. |
| EIA_E | 032, 037, 044, 048 | EIA-861M 2024 state-month electricity sales | [Official XLSX](https://www.eia.gov/electricity/data/eia861m/xls/sales_revenue.xlsx); U.S. government public data; credit EIA and frozen date. |
| WB_W | 034, 040, 045 | World Bank WDI GDP current-US$ snapshot, including actual nulls | [WDI API](https://api.worldbank.org/v2/country/all/indicator/NY.GDP.MKTP.CD?format=json&per_page=20000&date=2015:2024); shared manifest notes CC BY 4.0. |
| NYC_F | 035, 042 | `nycflights13` fixed 2013 flight rows, derived from BTS | [Package source](https://github.com/tidyverse/nycflights13/blob/main/data/flights.rda); CC0 package. |
| UCI_R | 038, 049 | Online Retail II frozen transaction sample, customer keys pseudonymized | [UCI dataset](https://archive.ics.uci.edu/dataset/502/online+retail+ii); existing hard-benchmark fixture-derived sample, not a fresh UCI download. Shared manifest records CC BY 4.0 attribution. |
| SEC_F | 036, 043 | Existing hard-benchmark-derived SEC XBRL fact sample | [SEC financial-statement datasets](https://www.sec.gov/data-research/sec-markets-data/financial-statement-data-sets); not a fresh SEC ZIP download. |
| SYN | 033, 041, 046, 047, plus internal context in every task | Contract register, procurement approvals, employee training diagrams, project plan, internal prose | Original synthetic benchmark material, no copied third-party logo or confidential business record. |

Attribution should remain with any redistributed sample. These files are educational benchmark fixtures and should not be treated as current official figures or real organizational decisions.
