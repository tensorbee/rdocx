# F-X328, design contract, pass 1

**Reviewed**: draft revision 1, `F-X328-design.md` in this folder, sha256 `76d145b12c4e809e964c962c6ad4b378434c83e9a9646568b02567896ffb6e78`, 238 lines, with `logs/f328/` (including `f328-proto.diff` and `f328-proto-gate.diff`) and the `probes/f328_*` scripts.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 1 defect, 1 smell, 2 nitpicks

## Pins and environment

- Canonical is 5966c8a2. Since the draft's pin 8af7366b only `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md` changed. In a `git archive 5966c8a2` export, `integration.rs` (da75ac49), `lib.rs` (dbc0801c) and `crates/rpptx/Cargo.toml` (7d4b2a3c) equal the draft's predecessor. The F-X328 row is still `docs/hld/14-development-backlog.md:9530-9538`.
- Cargo work used `/private/tmp/s961-f325-328-cp2-export` and target `/private/tmp/s961-f325-328-cp2-target`. Policy work used a second export `/private/tmp/s961-f325-328-cp2-policy` with a throwaway `git init` index. Fresh `TMPDIR`s were under `/private/tmp/s961-f325-328-cp2-tmp`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` unless a row says otherwise. Corpus runs read the canonical `corpus/pptx` through `RDOCX_PPTX_CORPUS_DIR`. All `/private/tmp/s961-f325-328-cp2-*` paths were removed afterwards.

## Independent reruns

The reduced profile is `-p rpptx --no-default-features --features default-template --test integration`.

| Observation | Predecessor da75ac49 | Prototype a51b5336 |
|---|---|---|
| `--no-run` | 101, 229 errors: E0599 185, E0433 22, E0422 6, E0425 6, E0432 3, E0689 3, E0308 2, E0614 2 | 0, no error, no warning |
| `cargo clippy` of the reduced target, `-D warnings` | not run | 0, no diagnostic |
| Reduced run, corpus, 8 MiB stack, my normal PATH | not buildable | 326 passed, 0 failed, 16 ignored |
| Reduced run, no corpus | not buildable | 325 passed, 1 failed, `fx216_two_frozen_corpus_merges_preserve_inputs_counts_and_current_graphs` |
| Reduced run, no `RUST_MIN_STACK` | not buildable | SIGABRT, `added_pictures_carry_a_rectangle_geometry_after_their_transform` "has overflowed its stack" |
| Reduced run, corpus and stack, PATH reduced to the toolchain and `/usr/bin:/bin:/usr/sbin:/sbin` | not buildable | **324 passed, 2 failed**, see D1 |
| Listed tests, reduced | n/a | 342, 16 of them ignored, every one also in the default list |
| Listed tests, default | 458 | 458, identical |
| Listed tests, `--all-features` | 472 | 472, identical |
| `cargo clippy -p rpptx --all-features --test integration -- -D warnings` | not run | 0 |
| `rustfmt --edition 2024 --check` | not run | 0 |

The diff adds exactly 221 `#[cfg(feature = "render")]` lines. The only other changes are the two `use` splits. That count reconciles with the derivation: 98 error-driven items (87, 9 and 2 across rounds), 121 dead items and 2 split `use` lists make 221. On the test side, 458 minus 86 newly gated, 18 already gated on `render` and 12 on `html-import` leaves 342.

Mutants on the prototype, each restored and re-hashed:

| Mutant | Reduced clippy | Reduced listed |
|---|---|---|
| M1, gate removed from `issue431_smartart_frame_is_contextless_and_names_its_cause_once` | 101, E0599 `fit_report`, E0425 `add_smartart_theme` | does not build |
| M2, gate removed from `decoded_gif_frames` | 101, `function decoded_gif_frames is never used` | 342 |
| M3, `#![cfg(feature = "render")]` on the file | 0 | 0 |

Policy, composed on F-X325 revision 2's gate:

- RED. With F-X328's test file on F-X325's `verify.md` and `ci.yml`, three tests fail as the plan predicts. `test_default_template_presentation_suite_runs` fails on the missing step 7 command. `test_reduced_presentation_profiles_are_linted` fails on the missing third lint. `test_agent_facing_repository_claims_resolve_against_the_workspace` fails with `['oxml-layout'] != ['oxml-layout', 'rpptx']`.
- GREEN. With the fixed gate files, adapters regenerated in sync and `verify.md` prose clean, `python3 -m unittest scripts.test_sprint_workflow` ran 253 tests, OK, 2 skipped.

## Judgement on the questions asked

**Discrimination.** The build rejects M1. Only the lint rejects M2, which is why the third lint is needed. Only the count rejects M3. Identical default and all-features lists reject a gate that drops a test where `render` is on. The CI and `verify.md` helpers reject their seven named mutations. Two gaps remain, D1 and S1.

**Gate placement against WORKFLOW.md and `/verify`.**
- The suite run goes in step 7 under `--full` and in the CI `no-default-features` job. That matches `/verify`'s rule that complete suites belong to the final union while a distinct configuration is kept when the broader suite does not cover it. The workspace suite never builds this graph.
- The third lint runs under `--fast` and `--scoped` beside F-X325's two. It is a compile and lint check, not a suite run. Scoped `/verify` already lints `rpptx --all-targets --all-features`, which checks this same file in another graph.
- No change to WORKFLOW.md is involved. One F-X328 commit is right for the same reasons as F-X325 (pass 1, Q-F325-2).

**The moved policy expectations.** Both moves are forced by the new step, and both keep their discrimination.
- The step 7 package regex expects `["oxml-layout", "rpptx"]` (`scripts/test_sprint_workflow.py:10526`). The `package` mutation still fails because it renames `oxml-layout`.
- The `RUST_MIN_STACK` key count goes from 6 to 7 (`:2802`). Deleting the new step's stack still fails both that count and F-X328's own `ci-default-stack` mutation.
- D1's fix adds `UV_CACHE_DIR` to the job. No count of that key exists today, so no third expectation moves.

**Composition with F-X325 in the same gate lines.** Clean. F-X325's step 2 anchors and the "Under `--full`, and under `--fast`" sentence start survive F-X328's rewrite. The normalized match accepts the third command wrapped across lines. The tuple extension puts the third lint under F-X325's seven mutations. The composed suite passes. The one shared weakness is the step-level `if:` gap, which F-X325 pass 2 retains as D1. Fixing it there fixes the third lint, and S1 below applies the same fix here.

**Composition with F-X326.** The combined file (aa1d9cb4) passes the 20 issue435 tests and leaves no directory in both profiles. Its reduced clippy is clean.

## Defects

### D1, the CI `no-default-features` job does not provision the pinned python-pptx oracle that two tests in the profile run
`F-X328-design.md:95-106`, `F-X328-design.md:84-91`, `F-X328-design.md:112`, `F-X328-design.md:152`

Two tests stay in the reduced profile and shell out to `uv run --with python-pptx==1.0.2`: `dump_deck_matches_python_pptx_1_0_2_for_the_corpus` (`integration.rs:22448` in the prototype) and `resolved_visual_dump_matches_python_pptx_1_0_2` (`:22516`). With PATH reduced to the toolchain and the system directories, both panic with `NotFound`. The messages are "run pinned python-pptx oracle" at `:22480` and "run pinned visual python-pptx oracle" at `:22537`, giving 324 passed and 2 failed. The draft's evidence passed only because `uv` was on the drafter's PATH, and the plan says only the corpus and the stack are required (`:106`).

The proposed job installs neither `uv` nor its pin. The jobs that already run these tests, `test` and `msrv`, use `astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d` with `version: "0.10.2"` and `enable-cache: false`, plus `UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"` on the run step (`.github/workflows/ci.yml:195`, `:404`, `:992`, `:1028`). `assert_workspace_oracle_environment_contract` pins exactly that (`scripts/test_sprint_workflow.py:2758-2797`). As drafted, the CI step either fails on those two tests or runs the oracle through an unpinned `uv`, which the repository's oracle provenance rules do not allow. A2's "326 passed" therefore holds only in an environment the gate does not create.

Required change:
- Add the pinned `setup-uv` step and `UV_CACHE_DIR` to the `no-default-features` job, matching the `test` job.
- Extend `assert_default_template_presentation_suite_runs` to require them, with a `ci-no-uv` mutation.
- In step 7 and A2, state that the run needs the pinned uv oracle as well as the corpus and the stack, as the workspace suite does.
- Record the minimal-PATH observation as the RED for that requirement.

## Smells

### S1, a step-level `if:` disables the suite, the corpus fetch or the third lint and the policy still passes
`F-X328-design.md:112`, `F-X328-design.md:171`, prototype `logs/f328/f328-proto-gate.diff`

On the composed gate files, `if: false` under the suite step is accepted by `assert_default_template_presentation_suite_runs`. So is `if: false` under the fetch step. `if: false` under the third `clippy` step is accepted by F-X325's helper. Each leaves the profile out of CI while the policy passes, which is the regression the gate exists to prevent. Required change: refuse any `if:` key among the operative lines after `steps:` in the `no-default-features` job, with a mutation for the suite step, and adopt F-X325 pass 2's D1 fix for the `clippy` job.

## Nitpicks

- `F-X328-design.md:168`, `:191`, M3 and any narrower over-gating are caught only by A2's count, and that count is re-derived at claim rather than fixed. T3 states the gap honestly. Two cheap additions would make it reviewable:
  - A2 should require the reduced list to equal the default list minus exactly the tests the diff gates.
  - The microscope should check that each added attribute appears in the derivation logs (`iter*-gated.txt`, `warn*-gated.txt`) or is one of the two `use` splits.
- `F-X328-design.md:160`, `docs/sprints/CURRENT_SPRINT.md:344` is stale at 5966c8a2, where "F-X320, F-X328 and F-X329 intake" is the heading at `:351`. Cite it by heading or re-pin at claim.

## Rulings on the open questions

**Q-F328-1, where the profile runs. Ruling: `/verify` step 7 under `--full` and the CI `no-default-features` job, as recommended, with D1's pinned uv added.**
- The `test` job is pinned by the oracle environment contract.
- The `no-default-features` job is already the home of reduced-feature runs and has no change filter, so it runs on every push.
- The suite must not run under `--fast` or `--scoped`, because `/verify` keeps complete suites for the final union.
- Non-blocking once D1 is fixed.

**Q-F328-2, whether F-X325's scoped gate also lints the profile. Ruling: yes, under F-X325's existing condition.**
- Without the lint, M2 (a dead render-only helper) only warns, and the reduced build and run both still pass.
- The lint compiles the test target in a second feature graph. Scoped `/verify` already checks that file once in the all-features graph.
- On an edit-only re-check, incremental compilation made the extra lint fast in my runs, about a second. I did not measure a cold first build, so the INT should treat its cost as one more check of the integration binary per scoped run when `rpptx` changed.
- If that ever pushes `/verify --scoped` toward WORKFLOW.md's 10-minute escalation trigger, narrow the condition to changes under `crates/rpptx/`. Do not drop the lint.
- Non-blocking.

**Q-F328-3, landing order. Ruling: sequence after F-X325 by the INT, with no new formal edge.**
- The coupling is textual. F-X328 extends `F325_REDUCED_PRESENTATION_LINTS`, F-X325's step 2 sentence and its `clippy` steps, none of which exist until F-X325 lands.
- The checklist item "F-X325 integrated" (`F-X328-design.md:217`) is the operational check.
- Both stories wait on the same F-X308 checkpoint, so neither can get ahead of the other through readiness.
- Non-blocking.

**Q-F328-4, F-X308 readiness. Ruling: the formal F-X308 dependency-prefix checkpoint the INT chose for F-X325, under `.claude/WORKFLOW.md:38-50`.**
- One checkpoint record on the provider serves both dependents, so it should be written once and cited by both claims.
- This blocks the claim, not design approval.

## Not found

- **contract**: no product file changes. The 221 attributes and two `use` splits are the whole source diff. Default and all-features test lists are identical, and the all-features test target lints clean.
- **structure**: item-level gating follows the file's existing convention. Stacked `cfg` attributes already occur (`integration.rs:12040`). No new file, binary or helper style.
- **correctness of the derivation**: every newly gated test came from an error round, because test functions are never reported dead. Every gated helper either failed to compile or was dead, so no gated test lacks a render dependency through its items.
- **hash harness**: unaffected. Only the test file and gate files change.

Verdict: revise
