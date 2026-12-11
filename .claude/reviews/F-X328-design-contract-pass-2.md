# F-X328, design contract, pass 2

**Reviewed**: draft revision 2, `F-X328-design.md` in this folder, sha256 `bbc94dc7c6e75125…`, with `logs/f328/r2-*`, `probes/f328_list_check.py`, `probes/f328_attribution.py`, `probes/f328r2_mutations.py` and `probes/f328r2_uv.sh`. Revision 1 (`F-X328-design.rev1.md`, 76d145b1) and pass 1 (`F-X328-design-contract-pass-1.md`, 8dab5638) were read for closure.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Pins and environment

- Canonical is d4bf89dd. In a `git archive d4bf89dd` export, `integration.rs` (da75ac49), `lib.rs` (dbc0801c), `crates/rpptx/Cargo.toml` (7d4b2a3c), `verify.md`, `ci.yml` and `test_sprint_workflow.py` equal the predecessor. `logs/f328/f328-proto.diff` applied to it gives a51b5336, the revision 1 prototype.
- Cargo work used `/private/tmp/s961-f325-328-cp3-export` and target `/private/tmp/s961-f325-328-cp3-target`. Policy work used a throwaway `git init` index in `/private/tmp/s961-f325-328-cp3-policy`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. All `/private/tmp/s961-f325-328-cp3-*` paths were removed afterwards.
- The test-file change is unchanged since revision 1. Pass 1's build, run, clippy, list, M1 to M3 and composition observations on a51b5336 still apply, including the minimal-PATH RED for uv (324 passed, 2 failed).

## Independent reruns

**A2 probes.** I built the test lists myself and ran both probes.

| Input | `f328_list_check.py` | `f328_attribution.py` |
|---|---|---|
| Prototype a51b5336, reduced 342, default 458 | exit 0, expected 342, actual 342, nothing missing or extra | exit 0, 98 error round, 121 dead code, 2 `use` split, 0 unattributed, total 221 |
| M3, `#![cfg(feature = "render")]` on the file, reduced 0 | exit 1, expected 342, actual 0 | not applicable |
| M4, `#[cfg(feature = "render")]` added to `issue435_shared_opc_refusal_reaches_presentation_and_stored_file_validation`, reduced 341 | **exit 0**, expected 341, actual 341 | exit 1, that test unattributed, total 222 |

The attribution check ran on my own `diff -u` of the prototype as well as on `f328-proto.diff`, with the same counts. Its dead-code input is `logs/f328/iter4.json`, the first error-free build before the warning rounds. Passing `warn1.json` instead reports all 121 dead items as unattributed, so a wrong input fails loudly rather than passing.

**Policy.**
- `logs/f328/r2-proto-gate.diff` applied cleanly on F-X325 revision 3's gate, with its path suffix removed.
- RED. With F-X325 revision 3's `verify.md` and `ci.yml`, `test_default_template_presentation_suite_runs` fails on the missing step 7 command.
- GREEN. With the fixed files it passes, which requires all thirteen of its `subTest` mutations and `ci-third-lint-if-false` to be rejected. F-X325's test passes beside it.
- Mutation probe. I reran `probes/f328r2_mutations.py`. Every revision 2 row is rejected for the reason `logs/f328/r2-mutations.log` gives, and revision 1's helper accepts `ci-suite-if-false` and `ci-fetch-if-false`.
- Suite. The adapters regenerate in sync and `prose_check.py .claude/commands/verify.md` reports 0 violations. The composed whole suite, F-X325 revision 3 plus F-X328 revision 2, ran 253 tests, OK, 2 skipped.

## Closure of pass 1

| Pass 1 finding | Status | Evidence |
|---|---|---|
| D1, no pinned uv in the CI job | Closed. The job gains the `test` job's `setup-uv` step verbatim, with `version: "0.10.2"` and `enable-cache: false`, and `UV_CACHE_DIR` beside `RUST_MIN_STACK` (`F-X328-design.md:111-122`). The helper requires one such step, its `with:` lines, its order before the suite and the three-line `env:` block. `ci-no-uv`, `ci-unpinned-uv` and `ci-no-uv-cache` are RED. Step 7 and A2 now name the uv need (`:99-103`, `:171`). The local uv is 0.11.19, which the draft states, so the 0.10.2 pass stays with CI, where the `test` job already runs these two tests at that pin | Probe rerun, pass 1 minimal-PATH run |
| S1, step-level `if:` | Closed. The helper refuses `if:` after `steps:` in the `no-default-features` job. `ci-suite-if-false`, `ci-fetch-if-false` and `ci-setup-if-false` are RED, and F-X325 revision 3 covers the third lint (`ci-third-lint-if-false`) | Probe rerun |
| N1, over-gating seen only by a re-derived count | Closed by two checks that together reject both shapes. The list check rejects M3 and the attribution check rejects M4 (`:13`, `:187`, `:209`, `:248`) | My probe runs above |
| N2, stale intake cite | Closed (`:179`) | |
| Q-F328-1 to Q-F328-4 | Recorded as answered with the conditions from my rulings (`:254-257`, `:162`, `:229`) | |

## Composition

- **With F-X325 in the shared `clippy` job and helper.** Clean. The third lint is an exact `- run:` element, the opening clause and the step 2 anchors survive, the `if:` refusal covers the new step, and the composed suite passes.
- **With F-X326.** The plan now expects F-X326 to land first and re-derives the gated set on a Base that includes it (`:139`). Pass 1 showed the combined file aa1d9cb4 passing the 20 issue435 tests with no directories left in both profiles. F-X326's guard and test use only `default-template` APIs, so the re-derivation should gate none of them. The attribution check would flag one that it did gate.

## Defects

None.

## Smells

None.

## Nitpicks

- `probes/f328_list_check.py:1-3`, the docstring says "so over-gating and under-gating both fail". That holds only for gating not written as a per-test attribute. M4 passes this check (341 against 341), because the expected set is read from the same attributes. The plan itself assigns M4 to the attribution check correctly (`F-X328-design.md:187`), so only the probe's sentence overclaims.
- `F-X328-design.md:209`, `<last error-free build JSON>` is ambiguous, because the warning-round builds are error-free too. Name it as the first error-free build before the warning rounds, `iter4.json` on the prototype.
- `logs/f328/r2-mutations.log` has no `ci-default-stack` row, although the test's `subTest` list holds it (`scripts/test_sprint_workflow.py` in the prototype, mutation `ci-default-stack`) and the passing test proves it is rejected. Add the row so the log matches A5's thirteen.

## Not found

- **contract**: the test-file diff and the HLD edits are consistent with the gate. No product file changes.
- **gate placement**: the suite stays under `--full` and in the `no-default-features` job. The lint stays under F-X325's scoped condition with the narrowing fallback recorded in Risk routing (`:229`). No WORKFLOW.md change is involved, and one F-X328 commit is planned.
- **moved expectations**: still exactly two, the step 7 package list and the `RUST_MIN_STACK` count of 7. No `UV_CACHE_DIR` or `setup-uv` count exists to move, confirmed by the passing suite.

Verdict: approve
