# Medium-tier source candidates and licensing record

This record distinguishes **potentially usable source candidates** from materials actually incorporated into tasks. A source code in the design matrix indicates an intended source. Task metadata may claim actual use only after a specific item has been obtained, versioned, hashed, and included. Benchmark-authored approvals, meetings, and service records must not be presented as authentic internal documents of public-data providers.

| Code | Candidate material and purpose | License and caveats found during review |
|---|---|---|
| `SYN` | Benchmark-authored service requests, facility inspections, training, meetings, policies, and project records, used where real internal Office files are unavailable or unsuitable for publication. | Original project content; no third-party spreadsheets, slides, or extended prose. Pilot tasks `OBM-001`–`010` use this category. |
| `UCI_R` | UCI Online Retail II transaction records: invoices, products, dates, quantities, prices, and returns. https://archive.ics.uci.edu/dataset/502/online+retail+ii | The official dataset page states CC BY 4.0. Retain the Chen (2012) citation, DOI, and license link; preserve cancellation-invoice semantics in samples. Pseudonymize or remove customer identifiers before release. |
| `GSA_G` | GSA eLibrary Schedules and Contracts: procurement vendors, contract scope, and effective dates. https://catalog.data.gov/dataset/gsa-elibrary-schedules-and-contracts | The Data.gov catalog marks the dataset CC0, but its linked 2021 XLSX returned HTTP 403 in this review. Treat this only as a candidate until a lawful, reproducible download is available. `OBM-014` and `015` were changed to benchmark-authored procurement ledgers. Their approvals are fictional. |
| `ED_C` | U.S. Department of Education College Scorecard: institutions, programs, completion, debt, and related fields. https://catalog.data.gov/dataset/college-scorecard | The catalog states CC BY; retain source attribution and license. Do not turn missing or suppressed codes into zero. Fix indicator definitions before comparing years. |
| `EIA_E` | U.S. Energy Information Administration monthly electricity reports and retail electricity data by state and sector. https://www.eia.gov/electricity/data.php | EIA's [reuse guidance](https://www.eia.gov/about/copyrights_reuse.php) allows reuse and distribution of its government publications and data and recommends citing source and date. Exclude protected third-party material. |
| `SEC_F` | SEC Financial Statement Data Sets: reporting periods, line items, amounts, and units. https://www.sec.gov/data-research/sec-markets-data/financial-statement-data-sets | The [SEC FAQ](https://www.sec.gov/about/webmaster-frequently-asked-questions) describes access and reuse of government content and public EDGAR filings. The dataset does not replace original filings. Label task-specific company context and approvals as adapted or fictional. |
| `WB_W` | World Bank World Development Indicators: countries, years, indicators, and units. https://datacatalog.worldbank.org/search/dataset/0037712/world-development-indicators | The official catalog states CC BY 4.0. Record each used indicator's code, definition, retrieval date, and attribution; do not mix incomparable versions or units. |
| `BTS_B` | U.S. Bureau of Transportation Statistics TranStats on-time flight data. https://www.transtats.bts.gov/ONTIME/ | The official site offers table downloads. U.S. federal government works are generally public domain, but check the specific extract's fields and terms before use. Definitions such as a delay of at least 15 minutes must match the task. |
| `NYC_F` | The 2013 NYC departing flights in `nycflights13`, a reusable small sample derived from BTS. https://github.com/tidyverse/nycflights13 | The package is CC0. `OBM-022` and `023` freeze the SHA-256 of `flights.rda` and a 1,800-row sample; they did not directly download a BTS ZIP. Their "old/new internal display names" for airlines are benchmark-authored labels, not real rebrandings. |
| `EPA_P` | Facility and compliance data from public EPA ECHO downloads. https://echo.epa.gov/resources/echo-data/data-downloads | Related Data.gov metadata carries a CC0 label, but some records also say `accessLevel: non-public`. Include material only after checking the specific public download and its license. Do not present an ECHO facility status as a real company's internal approval. |

For implemented tasks `OBM-011`–`030`, `medium/cohorts/retail_ops/source/manifest.json` records sample hashes, retrieval dates, selected columns, and derivations. The emissions data in 027 is derived from an existing hard-tier fixture in this repository, not from a new EPA download. Its 60-day review rule is an entirely benchmark-authored internal process. Task 029 instead uses fully synthetic contracts and no GSA data.

For implemented tasks `OBM-051`–`070`, see `medium/cohorts/sector_reports/SOURCES.md` for exact reuse boundaries. They reuse the same frozen samples and manifest: 053 and 058 use CC0 `nycflights13` excerpts rather than a direct BTS download; 052 and 055 use entirely synthetic contracts rather than GSA records. Other cross-file sources are bounded excerpts from UCI, College Scorecard, EIA, SEC, and World Bank data. All approval, meeting, and report narratives and Office layouts were authored for the benchmark.

For every external source actually published, record the upstream URL, download date, version or period, SHA-256, retained fields, filtering and transformation rules, attribution text, and license link. If an original Office file is used rather than just tabular data, check whether its images, trademarks, or third-party prose carry separate rights.

Sources consulted for licensing and provenance:

- UCI Online Retail II official page: https://archive.ics.uci.edu/dataset/502/online+retail+ii
- GSA eLibrary dataset metadata: https://catalog.data.gov/dataset/gsa-elibrary-schedules-and-contracts
- College Scorecard dataset metadata: https://catalog.data.gov/dataset/college-scorecard
- EIA electricity data and reuse guidance: https://www.eia.gov/electricity/data.php and https://www.eia.gov/about/copyrights_reuse.php
- SEC data and reuse FAQ: https://www.sec.gov/data-research/sec-markets-data/financial-statement-data-sets and https://www.sec.gov/about/webmaster-frequently-asked-questions
- World Bank WDI catalog: https://datacatalog.worldbank.org/search/dataset/0037712/world-development-indicators
- BTS on-time data: https://www.transtats.bts.gov/ONTIME/
- EPA ECHO downloads: https://echo.epa.gov/resources/echo-data/data-downloads
- U.S. federal open-data licensing guidance: https://resources.data.gov/open-licenses/
