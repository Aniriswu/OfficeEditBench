# QA checklist

- `self_check.py --references`: 50/50 reference answers must score 100 and strict-pass.
- `baseline_check.py`: 50/50 untouched inputs must strict-fail with semantic score 0 and preservation score 100.
- `qa/preflight_alignment.py`: 50/50 materialized inputs must match signed business keys, prior Actuals, report states, chart categories, management-table headers, governing versions and adjacent valid formula rules.
- `qa/adversarial_smoke.py`: unauthorized title, same-label distractor, governed point, fake Word replacement and malformed Office package must be rejected without stopping the batch.
- All Python entry points must compile.
- Every task must materialize with all declared inputs and exactly three declared deliverables.
- Every task must contain at least 14 verifier checks after structural invariants.
- New source packets must render without clipping, overlap, missing glyphs or broken tables.
- ZIP integrity and SHA-256 must be recorded before delivery.
