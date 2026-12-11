# F-X325, design contract, pass 3

**Reviewed**: draft revision 3, `F-X325-design.md` in this folder, sha256 `cbb0662d389edcff…`, with `logs/f325r3-proto-gate.diff`, `logs/f325r3-mutations.log`, `logs/f325r3-policy-base.log`, `logs/f325r3-policy-suite.log` and `probes/f325r3_mutations.py`. Revision 2 (`F-X325-design.rev2.md`, 990c2b32) and pass 2 (`F-X325-design-contract-pass-2.md`, d7727aea) were read for closure.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pins and environment

- Canonical is d4bf89dd. In a `git archive d4bf89dd` export, `lib.rs` (dbc0801c), `integration.rs` (da75ac49), `verify.md` (e3d2e1c0), `ci.yml` (5dfde41a), `test_sprint_workflow.py` (a4c72e7a) and `crates/rpptx/Cargo.toml` (7d4b2a3c) equal the predecessor. The product diff is unchanged since revision 1, so pass 1's seventeen-profile matrix and M1 to M4 still apply.
- Policy work used a throwaway `git init` index in `/private/tmp/s961-f325-328-cp3-policy`. Cargo work for the companion F-X328 review used `/private/tmp/s961-f325-328-cp3-export` and `-target`. All `/private/tmp/s961-f325-328-cp3-*` paths were removed afterwards.

## Independent reruns

- `logs/f325r3-proto-gate.diff` applied cleanly on d4bf89dd.
- RED. With the predecessor `verify.md` and `ci.yml`, `test_reduced_presentation_profiles_are_linted` fails first on the opening clause, "'Under `--full`, and under `--fast` or `--scoped` when `rpptx` or `rpptx-cli` changed, also run' not found", as A3 says.
- GREEN. With the fixed files the test passes. Its own `subTest` list requires all eleven mutations to raise.
- Mutation probe. I reran `probes/f325r3_mutations.py`. The revision 3 helper rejects all eleven. The revision 2 helper accepts exactly `ci-step-if-false`, `ci-step-if-expression`, `verify-full-only` and `verify-never-run`. That matches `logs/f325r3-mutations.log` row for row.
- My further inputs. `- if: false` written as the first key of the step is rejected. `if: false # temporarily` with a trailing comment is rejected.
- Suite. After regenerating the adapters, `python3 -m unittest scripts.test_sprint_workflow` ran 252 tests, OK, 2 skipped.
- Composition. F-X328 revision 2's gate applied on top (its `(after F-X325 revision 3)` path suffix removed). The adapters regenerate in sync, `verify.md` prose is clean, and both policy tests pass. F-X325's helper rejects `ci-third-lint-if-false` on the composed files. The composed whole-suite result is in the F-X328 pass 2 review.

## Closure of pass 2

| Pass 2 finding | Status | Evidence |
|---|---|---|
| D1, a step disabled by a step-level `if:` | Closed. The helper refuses any `if:` key among operative lines after `steps:`, in both the `if:` and `- if:` spellings, and the job-level `if:` stays outside the slice (`F-X325-design.md:138-141`, `:151`). `ci-step-if-false` and `ci-step-if-expression` are in the test (`:149`) | Probe rerun, my two extra inputs |
| N1, stale intake cite | Closed. Cited by heading with the d4bf89dd line and a re-pin at claim (`:211`) | |
| N2, step 2 could stop saying to run the commands | Closed. The opening clause is required (`:130-134`), and `verify-full-only` and `verify-never-run` are RED | Probe rerun |

The behaviour row (`:189`), T6 and T7 (`:222-223`), A3 (`:205`) and contract closure (`:282`) now match what the helper enforces. The job-level `if:` is stated as out of scope with its reason (`:223`), which matches pass 2's ruling.

## Composition with F-X328

Clean. F-X328 keeps F-X325's opening clause verbatim and adds its third command after it. The opening-clause check and the normalized command check both hold on the composed `verify.md`. The `if:` refusal covers the third lint because it sits in the same job.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- **contract**: the product change, the one-commit ruling and the F-X308 checkpoint route are unchanged and still match `.claude/WORKFLOW.md:38-50` and `:497-507`.
- **tests**: every T6 and T7 mutation is rejected for the reason its log names. The predecessor RED is a step 2 miss.
- **structure**: the refusal reuses the slice the short-circuit check already takes. No new helper.

Verdict: approve
