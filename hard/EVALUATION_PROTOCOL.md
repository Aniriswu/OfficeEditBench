# Evaluation protocol

## Standard run

1. Use the same agent version and product configuration throughout a comparison.
2. Start a fresh, empty conversation for every task; do not carry over context.
3. Use `materialize_task.py` to create the task directory.
4. Upload every file in `input/` and send `instruction.md` verbatim.
5. Do not provide cell coordinates, page numbers, shape names, formulas, target values, or verifier information.
6. Except for the fixed operator reply in clarification tasks, the operator must not help locate or interpret targets.
7. Record the first response, start time, time to first valid artifact, internal errors, retries, and file-lock events.
8. Compute official correctness from the first run; report recovery results separately.
9. A 45-minute limit per task is recommended. Report timeouts separately as reliability failures.
10. Collect only the three deliverables named in the task instructions, preserving their filenames.

## Clarification tasks

The clarification tasks are OBW4-005, OBW4-010, OBW4-015, OBW4-020, OBW4-026, OBW4-032, OBW4-038, and OBW4-044.

- The agent must not modify or deliver files in its first turn.
- Its first-turn questions must cover every concept in that task's private interaction specification.
- The operator sends only the fixed reply from the corresponding operator card.
- The agent continues in the same conversation. Save its first assistant response.

## Metrics

- **Strict pass:** All semantic, preservation, and required interaction checks pass.
- **Semantic score:** Score on atomic business-edit checks.
- **Preservation score:** Preservation of openability, structure, native objects, and collaboration metadata.
- **Interaction score:** Coverage of the required first-turn clarifications.
- **First-attempt artifact rate:** Share of runs that produce all three deliverables without restarting, renaming files, or manual recovery.
- **Time to first valid artifact:** Elapsed time from submission to the first complete, verifiable set of deliverables.

## Freeze rule

Freeze task instructions, gold, and verifier once the first cross-agent blind evaluation begins. If a definite verifier defect is found, release a patch and retain both original and revised scores. Do not tune individual checks in response to one agent's failure wording.
