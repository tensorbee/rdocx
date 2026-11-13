# F-X325, design contract, pass 2

**Reviewed**: draft revision 2, `F-X325-design.md` in this folder, sha256 `990c2b32799976e892e70256c40a0efccb2fa1ee29379f84a2ef47c0907cbdab`, 271 lines, with `logs/f325r2-proto-gate.diff`, `logs/f325r2-mutations.log`, `logs/f325r2-policy-base.log`, `logs/f325r2-policy-suite.log` and `probes/f325r2_mutations.py`. Revision 1 (`F-X325-design.rev1.md`, f236c103) and pass 1 (`F-X325-design-contract-pass-1.md`, 7b415720) were read for closure.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 1 defect (D1 retained on a new input), 0 smells, 2 nitpicks

## Pins and environment

- Canonical is 5966c8a2. `git diff --name-only 8af7366b 5966c8a2` lists only `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md`. In a `git archive 5966c8a2` export, `lib.rs` (dbc0801c), `integration.rs` (da75ac49), `verify.md` (e3d2e1c0), `ci.yml` (5dfde41a), `test_sprint_workflow.py` (a4c72e7a) and `crates/rpptx/Cargo.toml` (7d4b2a3c) equal the draft's predecessor. The product diff is unchanged from revision 1, so pass 1's seventeen-profile matrix and M1 to M4 still apply and were not rerun.
- Work used `/private/tmp/s961-f325-328-cp2-export` (cargo), a second export `/private/tmp/s961-f325-328-cp2-policy` with a throwaway `git init` index (policy suite only), target `/private/tmp/s961-f325-328-cp2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. All `/private/tmp/s961-f325-328-cp2-*` paths were removed afterwards.

## Independent reruns

- `logs/f325r2-proto-gate.diff` applied cleanly. With the predecessor `verify.md` and `ci.yml` and only the new test, `test_reduced_presentation_profiles_are_linted` fails with "'cargo clippy -p rpptx --no-default-features -- -D warnings' not found in 'For `--fast` and `--scoped`, ...'", now scoped to step 2. With both fixed files it passes, all seven `subTest` mutations rejected.
- After `sync_agent_skills.py` the adapters are in sync, `prose_check.py .claude/commands/verify.md` reports 0 violations, and `python3 -m unittest scripts.test_sprint_workflow` ran 252 tests, OK, 2 skipped.
- Composition with F-X328. With F-X328's gate diff applied on top (its `(after F-X325)` path suffix removed), the adapters regenerate in sync, `verify.md` prose is clean, and the whole suite ran 253 tests, OK, 2 skipped. F-X325's helper, tuple and seven mutations hold with the third command. Removing or commenting out F-X328's third `clippy` step is rejected by F-X325's helper.

## Closure of pass 1

| Pass 1 finding | Status | Evidence |
|---|---|---|
| D1, CI step commented out or unable to fail | **Not closed, retained on a new input**. The four inputs pass 1 named are closed. A step disabled by a step-level `if:` passes, see D1 below | My probe below. The seven named mutations are rejected as the draft says |
| S1, Q-F325-3 readiness route | Closed. The withdrawn option is gone and the formal checkpoint route is stated (`F-X325-design.md:175`, `:270`) | |
| N1, M4 named with the gate that catches it | Closed (`:200`, `:226`). The F-X328 sentence is correct: its reduced lint compiles the library in the P3 graph, where M4 fails with E0599 | |
| N2, `no-default-features` job named | Closed (`:213`) | |
| N3, `verify.md` half anchored to step 2 | Closed (`:116-119`, mutation `verify-outside-lint-step`) | |
| N4, commit promise cited to the intake | Closed in substance (`:191`). The line anchor moved, see N1 below | |
| N5, omitted axes observed | Closed (`:205`) | |
| Q-F325-1 to Q-F325-3 | Recorded as answered with sources (`:268-270`) | |

## Defects

### D1, retained, a CI step disabled by a step-level `if:` still passes the policy assertion
`F-X325-design.md:122-125`, `F-X325-design.md:169`, `F-X325-design.md:203`, prototype `logs/f325r2-proto-gate.diff` (`assert_reduced_presentation_profiles_are_linted`)

I ran the revision 2 helper on further mutations of the fixed `ci.yml` and `verify.md`:

| Mutation | Result |
|---|---|
| `if: false` added under the `rpptx` step | accepted |
| `if: ${{ false }}` added under the `rpptx` step | accepted |
| `if: false` under F-X328's third step, composed tree | accepted |
| `shell: bash {0} \|\| exit 0` under the `rpptx` step | rejected by the short-circuit check |
| `rpptx` step moved out of the `clippy` job | rejected |
| job-level `if: ${{ false && !(...) }}` | accepted. The job-level condition is shared by every job and guarded only by the existing owner-exclusion assertion, so it is a pre-existing property of the workflow, not this story's |

A step with `if: false` is skipped and the job succeeds. The behaviour row says "No step of the `clippy` job can succeed past a failure" (`:169`), and T7 says a CI step that cannot fail makes the policy test fail (`:203`). A skipped step cannot fail, so both claims are false for this input. It is the same invariant as pass 1's D1, a reduced lint silently out of the gate, on a new input, so it keeps the finding ID as `/microscope` asks.

Required change, one assertion and one mutation: refuse any `if:` key among the operative lines after `steps:` in the `clippy` job. The job-level `if:` sits above `steps:` and is excluded by the same slice the short-circuit check already uses. Then add `ci-step-if-false` to the `subTest` list. F-X328's `no-default-features` helper has the same gap and should take the same assertion (F-X328 pass 1, S1).

## Smells

None.

## Nitpicks

- `F-X325-design.md:191`, `docs/sprints/CURRENT_SPRINT.md:341` was the intake anchor at 8af7366b. At 5966c8a2 "F-X324 to F-X327 intake" is the heading at `:355`. Cite it by heading or re-pin at claim, as the plan already does for code anchors.
- `F-X325-design.md:116-127`, the step 2 half proves the commands appear in step 2 but not that step 2 still says to run them. A sentence inside step 2 reading "never run ..." passes, and so does replacing the `--fast` and `--scoped` clause with "Under `--full` only", which drops the scoped lint the plan exists to add. This is the repository's convention for `verify.md` checks, so it stays a nitpick, but asserting the opening clause "Under `--full`, and under `--fast` or `--scoped` when `rpptx` or `rpptx-cli` changed, also run" costs one line.

## Gate placement against WORKFLOW.md

Unchanged from pass 1 and correctly recorded. The separate-commit rule (`.claude/WORKFLOW.md:497-507`) is triggered by a change to WORKFLOW.md itself. One F-X325 commit holding the source, gate, adapter, policy test and HLD edits matches `/complete-feature` and repository precedent (`:258`, `:269`). The scoped lint cost is accepted in Risk routing (`:242`).

## Composition with F-X328

Clean in the same lines. F-X328 edits F-X325's step 2 sentence, its CI `clippy` steps and `F325_REDUCED_PRESENTATION_LINTS` by content. F-X325's anchors are the "2. **Lint.**" and "3. **Run the affected local tests.**" headings and the "Under `--full`, and under `--fast`" sentence start, and all of them survive F-X328's rewrite. The normalized match accepts F-X328's third command wrapped across lines. The composed suite passes. The one shared weakness is D1, and fixing it here fixes F-X328's third lint with it. F-X325 needs no edge to F-X328, as `:141` says.

## Not found

- **contract**: the product change and every pass 1 product observation are unchanged.
- **structure**: the helper reuses `yaml_block`, `operative_lines` and `assert_no_success_short_circuit`. No new helper style.
- **tests**: the seven named mutations are each rejected for the reason the log gives. The predecessor RED is now a step 2 miss rather than a whole-file miss.
- **readiness**: the formal F-X308 checkpoint route matches `.claude/WORKFLOW.md:38-50` and `.claude/commands/claim-feature.md:94-96`.

Verdict: revise
