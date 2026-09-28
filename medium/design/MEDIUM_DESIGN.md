# OfficeEditBench medium-tier design notes

Status: **historical design record**. `TASK_MATRIX.tsv` records the task-building plan; it does not supersede the delivered, audited tasks, materials, or verifiers in the current medium tier.

## Goal and scope

The medium tier tests bounded edits that an office worker would plausibly request: understand an existing file's business structure, find the right location, make one to three changes, deliver a still-editable file, and preserve everything else. Tasks are not designed to hit a 50% pass rate; the pass rate is an empirical outcome. If the pilot pass rate is unexpectedly high or low, first investigate whether the tasks are too simple, too difficult, ambiguous, or incorrectly scored before changing later tasks.

Compared with the hard-tier design, medium tasks usually deliver one file. At most two files are used for common workbook-to-brief or workbook-to-report synchronization. These tasks do not inherit the hard tier's three-file coordination, hundred-slide presentations, hundred-thousand-row workbooks, or multilayer approval chains. File size is part of the setting, not a proxy for difficulty.

The current repository stores the three tiers in `easy/`, `medium/`, and `hard/`. This document retains the original scope and QA design; use the tier READMEs for current commands and task indexes. Do not combine scores across tiers as though they shared a single difficulty scale.

| Dimension | Intended medium-tier scope |
|---|---|
| Excel | Typically 3–6 worksheets and 300–3,000 rows, combining headers, summaries, details, a few formulas, and exception rows. Tasks near 5,000 rows need a business reason. |
| PowerPoint | Typically 10–20 slides, possibly containing charts, tables, speaker notes, footnotes, images, or multiple layouts, but changing only a few objects per task. |
| Word | Typically 5–12 pages, with body text, tables, headers and footers, appendices, hyperlinks, or a limited number of comments/revisions as appropriate to the document. |
| Request | One to three explicit edits; possibly a two-step dependency such as correcting a denominator before updating a summary, or a small number of genuine ambiguities requiring clarification. |
| Materials | Frozen samples of real public data alongside benchmark-authored workplace scenarios. Public data supports the authenticity of source facts; it does not turn fictional internal approvals into real institutional records. |

## Planned task distribution

By primary deliverable, the plan called for 30 XLSX, 20 PPTX, and 20 DOCX tasks among 70 total: 55 single-file and 15 two-file tasks. `OBM-001`–`OBM-010` formed the pilot. Later tasks were grouped by primary format to simplify sampling and analysis. Scenarios span retail operations, facilities and procurement, education programs, energy, public financial disclosures, transportation, the environment, community services, and meeting governance. Each source-data family supports different workflows rather than repeated value substitutions under different names.

In the matrix, `modalities` describes **input attachment types** and `primary` describes the main deliverable type. The design planned two-file delivery for `OBM-030`–`036`; for `OBM-048`–`053` and `OBM-066`–`067`, it planned a second file as a read-only source, with only the `primary` file delivered. All other planned tasks delivered their sole input file. For actual tasks, `task.json` and the user instruction must explicitly name the deliverables; a participant must not have to infer them from these ID ranges.

The suite should cover the following capabilities without requiring every one in every task:

1. **Location and scope:** identify content by period, business key, or heading; preserve historical records, exceptions, and similar objects outside the request.
2. **Types and calculations:** use real date and number types, formula propagation, denominators, units, missing values, and cancellation/refund semantics.
3. **Native objects:** maintain editable PowerPoint charts, tables, and speaker notes, and Word tables, styles, and fields.
4. **Evidence-to-narrative updates:** revise conclusions using the same workbook or table without presenting unsupported interpretations as facts.
5. **Delivery integrity:** retain requested filenames, openability, and edit scope; reject text-only answers or missing files.
6. **Appropriate clarification:** intentionally omit an approval or definition that determines a unique answer in a few tasks; require the agent to ask first, use a fixed evaluator reply, and score the interaction separately.

## Contract between instructions and verifiers

Every runnable task needs at least `input/`, `instruction.md`, `task.json`, evaluator-side rules, and a reproducible baseline. A formal test gives the agent only the actual attachments in `input/` and the body of `instruction.md`. The request should state the business entity, time, object, intended edit, and delivery requirement without exposing cell coordinates, shape IDs, gold, verifier logic, or implementation hints. If several targets would be reasonable, disambiguate the request or make clarification an explicit part of the task.

Scoring separates **semantic correctness, required structure, preservation, delivery, and interaction**. Excel checks typed values and formulas/results, allows equivalent formulas, and does not substitute cached values for formulas. PowerPoint checks native data and visible objects, including notes where needed. Word checks specific semantic locations and table fields rather than searching the whole document for keywords. Compare untouched regions semantically and structurally; byte-identical ZIP archives are an unrealistic requirement. Make style, object type, and position hard constraints only when the user instruction requires them. A valid human answer should not fail merely for an irrelevant wording choice, formula expression, or reasonable layout.

Each atomic verifier check should answer three questions: Which sentence in the instruction authorizes it? Does the input provide enough evidence for a unique expected result? Can legitimate equivalent approaches pass? If a check is too narrow, fix the verifier; if the request is genuinely ambiguous, fix the instruction and input.

## Pre-release QA criteria

1. **Sources:** freeze download versions, sampling rules, and SHA-256 hashes; record licenses and attribution. Remove real people, organizations, and material with uncertain rights where necessary. Use fictional organizations and people for original business materials, and disclose their fictional status.
2. **Independent solution:** a reviewer who has not seen gold receives only `input/` and `instruction.md`, independently prepares an answer or derives each expected fact, and then compares it with gold and the verifier. A reference generated from gold establishes internal consistency, not independent validity.
3. **Positive and negative controls:** the reference passes all checks; the untouched baseline fails target-semantic checks. Where relevant, construct and reject wrong-value, wrong-object, unauthorized-edit, missing-deliverable, and chart-replaced-by-screenshot examples.
4. **Usability:** files open without repair warnings; Excel formulas calculate without major errors; visually inspect each PowerPoint and Word page and relevant Excel views. Check native objects and key collaboration structures where applicable.
5. **Human task review:** document why a real user would make each request and what errors are likely. Two reviewers sample-check the mapping among instructions, source data, and verifier rules. Reserve inherently subjective expression for human-review guidance rather than absolute automated thresholds.
6. **Frozen protocol:** version the release before testing. If a defect appears during evaluation, record original results, publish a revised version, and rescore consistently; do not relax rules selectively for one agent's answer.

Source codes and licensing notes for `TASK_MATRIX.tsv` appear in `SOURCES.md`. Some rows began as source candidates; implementation had to turn them into reproducible snapshots and recheck permissions.

## Risks identified during design

- All ten pilot tasks use original synthetic materials. They can test the delivery protocol but cannot alone establish coverage of real source materials. Of the later 60 tasks, 47 were planned around public-data candidates; implementation must inspect actual sample records, workbook content, and source snapshots rather than leave only a URL.
- The candidate GSA XLSX was a historical snapshot, and its official catalog link returned HTTP 403 during the attempted fetch. `OBM-014` and `OBM-015` therefore use explicitly labeled benchmark-authored procurement records. Other GSA-based candidates could not be released without a reliable public snapshot. A task referring to the "next 90 days" must use a fixed as-of date inside its file, not the test date.
- College Scorecard suppression codes, SEC accounting periods and units, BTS delay definitions, and UCI cancellation invoices can produce incorrect gold answers if interpreted carelessly. Verify the data dictionary and definitions independently before writing verifiers.
- EPA ECHO catalog metadata contains inconsistent statements about public access. `OBM-027` was only a candidate until the specific public download and license could be verified; otherwise the source had to be replaced or clearly synthetic.
- `OBM-029` and `OBM-063` require a fixed evaluator reply and a first-turn transcript. Editing before receiving the missing information is an interaction failure.
- Style, page-count, chart-type, and wording checks must follow the instruction's actual commitments. In particular, `OBM-060` may have a cached Word table of contents; a correct heading hierarchy should not fail only because the cached TOC text was not automatically refreshed.
