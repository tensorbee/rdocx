# F-X325, design contract, pass 1

**Reviewed**: draft `F-X325-design.md` in this folder, sha256 `f236c1036441e61c643e305f32c2074e867273aa0ec44bff46a07a4598c722a1`, 215 lines, with its probes, logs and the three prototype diffs `logs/f325-proto-lib.diff`, `logs/f325-proto-gate.diff` and `logs/f325-proto-adapter.diff`.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 1 defect, 1 smell, 5 nitpicks

## Pins and environment

- The draft pins canonical `sprint/s96.1` at f9618d84. Canonical is now 5aaed9f2. `git diff --name-only f9618d84 5aaed9f2` lists only `.claude/plans/F-X286-design.md` (4 added lines). No file this plan reads or edits moved.
- One `git archive 5aaed9f2` export at `/private/tmp/s961-f325-326-cp1-export` with its own target `/private/tmp/s961-f325-326-cp1-target`, toolchain 1.97.1 at `~/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin`, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. All three temporary paths were removed afterwards.
- The export's `ci.yml` (5dfde41a), `integration.rs` (da75ac49), `lib.rs` (dbc0801c), `test_sprint_workflow.py` (a4c72e7a) and `verify.md` (e3d2e1c0) equal `logs/predecessor-files.sha256` exactly, so every predecessor observation in the draft applies to 5aaed9f2.
- The lib diff applied to the export gave `lib.rs` 6a24ffc7, exactly two added attribute lines.

## Independent reruns

**Profile matrix.** I reran all twelve profiles with my own script, `cargo clippy <profile> -- -D warnings`, on the predecessor and on the fixed source, and added five profiles the draft leaves out.

| ID | Profile | Predecessor | Fixed |
|---|---|---|---|
| P1 | `-p rpptx` | 0 | 0 |
| P2 | `-p rpptx --no-default-features` | 101, exactly the two `dead_code` errors | 0 |
| P3 | `-p rpptx --no-default-features --features default-template` | 0 | 0 |
| P4 | `-p rpptx --no-default-features --features html-import` | 0 | 0 |
| P5 | `-p rpptx --no-default-features --features render` | 101, the same two | 0 |
| P6 | `-p rpptx --no-default-features --features render,digital-signatures` | 101, the same two | 0 |
| P7 | `-p rpptx --all-features` | 0 | 0 |
| P8 | `-p rpptx-cli` | 101, the same two | 0 |
| P9 | `-p rpptx-cli --no-default-features` | 101, the same two | 0 |
| P10 | `-p rpptx-cli --all-targets` | 0 | 0 |
| P11 | `-p rpptx-wasm` | 0 | 0 |
| P12 | `-p rpptx-wasm --features render` | 0 | 0 |
| P13 | `-p rpptx-cli --all-features` (`system-fonts`, `parallel`) | not run | 0 |
| P14 | `-p rpptx-cli --no-default-features --features parallel` | not run | 0 |
| P15 | `-p rpptx --no-default-features --features digital-signatures` | not run | 0 |
| P16 | `-p rpptx --no-default-features --features agile-encryption` | not run | 0 |
| P17 | `-p rpptx --no-default-features --features default-template,render` | not run | 0 |
| C1 | `-p rpptx -p rpptx-cli --all-targets --all-features` | not run | 0 |

The two lints are the only diagnostics on every failing predecessor profile. The draft's P1 to P12 table (`F-X325-design.md:27-40`) is reproduced exactly. P13 to P17 confirm the omitted `parallel`, `digital-signatures` and `agile-encryption` axes (`F-X325-design.md:154`) add nothing.

**Mutants.** Each was written from the fixed `lib.rs`, run on P2, P8, P3 and P1, then restored and re-hashed to 6a24ffc7.

| Mutant | P2 | P8 | P3 | P1 |
|---|---|---|---|---|
| M1, method gate removed | 101, E0425 `unstyled_preset_member` | 101, E0425 | 0 | 0 |
| M2, builder gate removed | 101, `function unstyled_preset_member is never used` | 101, same | 0 | 0 |
| M3, both removed (hash equals the predecessor dbc0801c) | 101, both lints | 101, both lints | 0 | 0 |
| M4, both gates `html-import` | 0 | 0 | 101, E0599 `add_unstyled_shape` | 0 |

M4 is not rejected by the two new lints. I checked which gate catches it: `cargo check --target wasm32-unknown-unknown -p rpptx-wasm` exits 0 on the fixed source and 101 with the same E0599 on M4. That is `/verify` step 8 under `--full` and the CI `wasm` job, whose path filter includes `crates/**` (`.github/workflows/ci.yml:99-105`).

**Policy test.** Run in the export with only the new test added, `test_reduced_presentation_profiles_are_linted` fails with "'cargo clippy -p rpptx --no-default-features -- -D warnings' not found". It also fails with only `ci.yml` fixed and with only `verify.md` fixed, and passes with both. With the throwaway index and the regenerated adapter (`26 skills in sync`, `Source SHA-256` now ece488fe), `python3 -m unittest scripts.test_sprint_workflow` ran 252 tests, OK, 2 skipped. `prose_check.py .claude/commands/verify.md` reports 0 violations.

## Judgement on the questions asked

**Do the two gates match every caller across all supported profiles?** Yes. `grep -rn "add_unstyled_shape\|unstyled_preset_member" crates/` finds the definitions (`crates/rpptx/src/lib.rs:23466`, `:23760`), the builder's single caller inside the method (`:23474`), the ODP caller (`crates/rpptx/src/odp.rs:607`, under `#[cfg(feature = "default-template")] mod odp` at `lib.rs:154-155`), the HTML caller (`crates/rpptx/src/html.rs:2332`, inside `#[cfg(feature = "html-import")] impl Importer<'_>` at `html.rs:1910-1911`, no top-level item between the two lines) and the lib test (`lib.rs:47432-47492`). The lib test is a bare `#[test]`, already uncompilable without `default-template` through `Presentation::new` (`lib.rs:4192-4196`). No binding or other crate calls either helper. The seventeen-profile matrix shows no new diagnostic anywhere and no lost caller.

**Is `default-template` implied by `html-import`?** Yes. `crates/rpptx/Cargo.toml:24-25` reads `html-import = ["default-template", "dep:scraper"]`. So the union of the callers' gates is exactly `default-template`, and the draft's refusal of the `any(...)` spelling (`F-X325-design.md:68`) is right. The edge predates F-X325: e7cc614b moved `scraper` from `default-template` to the new `html-import` and made `html-import` enable `default-template`.

**Is the gate placement right?** Yes for the content. `/verify` step 2 plus the CI `clippy` job plus a policy assertion is the smallest placement that keeps both the local gate and CI from going blind. The commit question is ruled under Q-F325-2 below.

**Is the policy assertion discriminating?** Only partly. See D1.

## Defects

### D1, the policy assertion accepts a CI step that is commented out or cannot fail
`F-X325-design.md:89`, `F-X325-design.md:135`, `F-X325-design.md:152`, prototype `logs/f325-proto-gate.diff` (`assert_reduced_presentation_profiles_are_linted`)

The CI half checks `assertIn(f"run: {command}", clippy)` over the whitespace-joined text of the whole `clippy` job. That is a substring match, so it also matches a commented-out line and a line with a suffix. I ran the prototype helper on four mutations of the fixed `ci.yml`:

| Mutation | Helper result |
|---|---|
| `# - run: cargo clippy -p rpptx --no-default-features -- -D warnings` | accepted |
| the same step with ` \|\| true` appended | accepted |
| the same step followed by `continue-on-error: true` | accepted |
| CLI step with `--features rpptx/default-template` | rejected |

T6 promises that the test rejects "a gate that later drops either command". Commenting a step out drops it, and the test still passes, so the contract's own discrimination claim is false for the plausible regression it names. The backlog row asks for the profile to be added to the gate "so it cannot regress" (`docs/hld/14-development-backlog.md:9508`).

The file already holds the tools that close this. `operative_lines` (`scripts/test_sprint_workflow.py:1585`) drops comment lines. `assert_no_success_short_circuit` (`:1808`) rejects `true` and `exit 0` tokens, and the Python binding job contract already asserts `assertNotIn("|| true", job)` (`:3017`). Required change: require `f"- run: {command}"` as an exact element of `self.operative_lines(clippy_job)`, pass those step lines through `assert_no_success_short_circuit`, assert `continue-on-error` is absent from the job, and add the commented-step mutation to the test's own rejected list beside the two it has.

## Smells

### S1, Q-F325-3 offers a readiness route the workflow forbids, and the intake timing makes the blocker real
`F-X325-design.md:125`, `F-X325-design.md:215`

The draft recommends "recording a dependency-prefix checkpoint for F-X308's feature split, or confirming that its integrated local items suffice". The second option is not available. `.claude/WORKFLOW.md:38-50` lets a dependent start only after F-X308 is done or after a formal dependency-prefix checkpoint, which needs an approved genuine LOCAL provider gate actually passed, applicable scoped evidence, a clean microscope and an integrated ancestor, and it says "Reviewed status alone cannot unblock a formal dependency". `.claude/commands/claim-feature.md:94-96` repeats the rule.

The blocker is concrete. F-X308 is `in-progress` (`docs/sprints/BACKLOG.md:890`, `docs/sprints/CURRENT_SPRINT.md:48`), its checklist note says its private overlay pieces are still pending in the F-X286 overlay and its final debt stays pending at the sprint gate (`.claude/plans/F-X308-design.md:139`). The intake requires F-X324 to F-X327 to land before the F-X321 claim (`docs/sprints/CURRENT_SPRINT.md:341`). F-X308 will not be done by then, so either a formal checkpoint passes or the edge changes. Required change: drop the "integrated local items suffice" option and state the two valid routes, below.

## Nitpicks

- `F-X325-design.md:150`, T4 credits M4's rejection to the matrix. Name the gate that catches it after landing: the wasm32 check, `/verify` step 8 under `--full` and the CI `wasm` job, observed E0599 above. Neither new lint nor `--scoped` sees it.
- `F-X325-design.md:156-163`, Rejected alternatives omit the existing `no-default-features` CI job (`.github/workflows/ci.yml:565-573`) and `/verify` step 7, which are the other natural home for a reduced-feature check. One line saying why the `clippy` job is preferred is enough.
- `F-X325-design.md:89`, the `verify.md` half matches anywhere in the file. A sentence moved into "Refused situations" saying never to run the two commands, or a rewrite to "Under `--full` only", both pass. This matches the existing convention of `test_verify_checks_both_wasm_targets` (`scripts/test_sprint_workflow.py:9419`), so it is taste, but anchoring the match to the text between "2. **Lint.**" and "3. **Run the affected local tests.**" costs one line.
- `F-X325-design.md:141`, "independent review and its own labelled commit" is listed as a backlog promise. The F-X325 row (`docs/hld/14-development-backlog.md:9508`) does not say it. The source is the intake paragraph, `docs/sprints/CURRENT_SPRINT.md:341`.
- `F-X325-design.md:154`, the omitted-axes sentence can now cite P13 to P17 above instead of reasoning alone.

## Rulings on the open questions

**Q-F325-1, which reduced profiles the gate lints. Ruling: P2 and P8, as recommended.** The two are complementary, not redundant. P2 is the only graph where an item called solely from feature-gated code is dead. P8 is the only gated graph where an item called solely from a `cfg(not(feature = "digital-signatures"))` or `cfg(not(feature = "render"))` variant is dead, because P2 compiles those variants and P8 does not. `crates/rpptx/src/embedded.rs:571` and `:591` are one such variant pair today. P8 is also the only one that lints `rpptx-cli`'s own binary in its own graph. P5, P6, P9, P13 and P14 found nothing that P2 and P8 did not find. P3 is already compiled by the wasm32 check at `--full`, which rejects a too-narrow gate (M4), so linting it adds a build for a case no code has today. Non-blocking.

**Q-F325-2, where the gate lives and how the commit is split. Ruling: keep the placement, land it in one F-X325 commit.**

- Placement. `verify.md` step 2 is the right step, CI `clippy` is the right job, and the policy assertion (after D1) is the right guard. A CI-only gate would leave `/verify` blind, which CLAUDE.md names as the gate.
- Cost. The `--fast` and `--scoped` clause makes every future `rpptx` or `rpptx-cli` story pay two extra clippy builds. The INT should accept that knowingly, because the alternative is a regression found only at `--full`.
- The commit. The separate-commit rule at `.claude/WORKFLOW.md:497-507` sits under "When this file changes" and is triggered by a change to WORKFLOW.md itself, with the command and adapter edits as its follow-on steps. F-X325 does not change WORKFLOW.md or any rule about how work lands. It adds two commands to an existing gate step because a product defect showed that step was blind. Repository precedent adds gate commands inside F-ID commits: 46b573b9 (F-X275, `verify.md` and `ci.yml`), f9b537c1 (F-X172) and df97213b (F-X135). `/complete-feature` writes one commit (`.claude/commands/complete-feature.md:7` and step 9), and the intake asks for "its own labelled commit" (`docs/sprints/CURRENT_SPRINT.md:341`). So the recommended form is one commit, `F-X325, keep rpptx-cli lint-clean without the default template feature`, whose body paragraph names the gate addition and why, which is what keeps the rationale legible in `git log`.
- If the INT still reads the `verify.md` edit as a process change, the split is two F-X325-labelled commits in this order. First, the source: `crates/rpptx/src/lib.rs` and the HLD 15 feature-flag sentence. Second, the gate: `.claude/commands/verify.md`, the regenerated `.agents/skills/verify/SKILL.md` (it must travel with `verify.md`, or `/verify` fails on drift), `.github/workflows/ci.yml`, `scripts/test_sprint_workflow.py` and the HLD 12 clippy row, plus the completion metadata. Source first, because the gate commit run against the predecessor source fails P2 and P8, and every commit should pass its own gate.

Non-blocking.

**Q-F325-3, F-X308 readiness. Ruling: blocking for the claim, not for design approval, with two valid routes only.** Route one: the INT checks whether F-X308's approved LOCAL provider gate has actually passed with a clean microscope at an integrated ancestor (e7cc614b reports microscope passes ending at 0 defects and 0 smells), and if so records a formal dependency-prefix checkpoint under `.claude/WORKFLOW.md:38-50`. Route two, if the overlay pieces leave that gate unpassed: ask the user to drop the edge. The evidence for that is the backlog's own statement that the lint "fails the same way before S96.1", and that `default-template` already gated the ODP module before e7cc614b. The fix depends only on the integrated `html-import` implies `default-template` edge, not on any pending F-X308 item. The edge was registered under Q-S961-INT-38, so only the user can remove it. "Integrated local items suffice" is not a route (S1).

## Not found

- **correctness**: no caller missed, no profile regressed, no new dead code under any of seventeen profiles.
- **contract**: public surface unchanged. Both helpers are crate-private and neither is re-exported (`crates/rpptx/src/lib.rs:153-169`).
- **structure**: two attributes, no `allow`, no new feature, trait, module or file.
- **hash harness**: the harness builds with default features, where the helpers compile as before. Unchanged is correct.
- **HLD impact**: both sentences are accurate against the fixed gate. CLAUDE.md and AGENTS.md list the workspace clippy as the inner loop and are not a second source of truth, so they need no edit.

Verdict: revise
