# F-X326, design contract, pass 2

**Reviewed**: draft revision 2, `F-X326-design.md` in this folder, sha256 `860deecb2fb22ec72c668d18a6c06ae21b3303249085a287e376395707d69d12`, 256 lines, with `logs/f326r2-m4-direct-bypass-*`, `logs/f326r2-combined-*` and `probes/f326r2_run.sh`. Revision 1 (`F-X326-design.rev1.md`, 8b00863b) and pass 1 (`F-X326-design-contract-pass-1.md`, cc6fe94b) were read for closure.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Pins and environment

- Canonical is 5966c8a2. Since 8af7366b only `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md` changed. In a `git archive 5966c8a2` export `crates/rpptx/tests/integration.rs` is da75ac49 and `lib.rs` dbc0801c, the draft's predecessor. The F-X326 backlog row is still `docs/hld/14-development-backlog.md:9510-9518`.
- Work used `/private/tmp/s961-f325-328-cp2-export`, target `/private/tmp/s961-f325-328-cp2-target`, fresh `TMPDIR`s under `/private/tmp/s961-f325-328-cp2-tmp`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. All `/private/tmp/s961-f325-328-cp2-*` paths were removed afterwards.

## Independent reruns

- The guard, callers and regression test are unchanged from revision 1. Pass 1 observed RED, GREEN, the full-binary run and M1 to M3 on that same file (62e5218a), and those observations apply unchanged. N2 adds only doc comment lines.
- Composition with F-X328. `logs/f326-proto.diff` applied on top of the F-X328 prototype (a51b5336) gives aa1d9cb4, the draft's combined file. In fresh `TMPDIR`s, `cargo test -p rpptx --test integration issue435` gives 20 passed, 439 filtered out, 0 entries left. The same filter in the `default-template`-only profile gives 20 passed, 323 filtered out, 0 entries left. `cargo clippy -p rpptx --no-default-features --features default-template --test integration -- -D warnings` on the combined file exits 0.
- M4. I did not rebuild the draft's exact M4. Its log shows 20 passed and 8 `root-normalized-metadata` directories left, one per loop iteration with unique names. My pass 1 M4 left 6 only because my hand-built names collided. Both runs show the property that matters: A1 passes and only the A2 count rejects the bypass.

## Closure of pass 1

| Pass 1 finding | Status | Evidence |
|---|---|---|
| S1, HLD 12 paragraph states a workspace rule | Closed. The paragraph now describes the built guards and says most other writers remove after their assertions pass (`F-X326-design.md:223`). One more precision point is N1 below | |
| S2, no mutant for a direct-caller bypass, T4 credits the wrong control | Closed. M4 is in the test plan (`:215`), T4 and T6 split the return-type and A2 coverage (`:192`, `:194`), A2 names its role and its lack of a final gate (`:177`), and contract closure says the same (`:247`) | `logs/f326r2-m4-direct-bypass-count.log` |
| N1, "six callers" | Closed (`:170`) | |
| N2, temporary guard warning | Closed (`:60-62`) | |
| Q-F326-1 to Q-F326-3 | Recorded as answered with sources (`:253-255`) | |

## Defects

None.

## Smells

None.

## Nitpicks

- `F-X326-design.md:223`, the HLD paragraph names `TempWorkspace` and `Issue435TempFile` as the guards. Two more `Drop` guards already exist, `F251OracleArtifacts` (`crates/rdocx/tests/integration_test.rs:889`) and `F252OracleArtifacts` (`crates/rdocx/tests/regression_test.rs:438`). "Most other temporary writers" stays true, but naming them, or writing "for example" before the two names, keeps the sentence from reading as the complete list.

## Discrimination

A1 rejects M1 to M3 with distinct values. A2 rejects M4 alone, and the plan now says so in the matrix, the A-ID and contract closure. The combined runs show the guard works in the `default-template`-only profile too, where the 20 issue435 tests still run.

## Gate placement

F-X326 adds no gate command, so WORKFLOW.md's separate-commit rule does not arise. One labelled F-X326 commit (`:243`) matches the backlog row and the intake.

## Not found

- **correctness**, **panics**, **structure**: unchanged from pass 1, nothing found.
- **contract**: test-only, no product file, harness unchanged.
- **composition**: no shared line with F-X325. Disjoint hunks with F-X328, verified by applying both.

Verdict: approve
