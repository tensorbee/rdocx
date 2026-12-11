# F-X325, Keep rpptx-cli lint-clean without the default template feature

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X308
**Test gate**: regression

Draft revision 3 of 2026-11-13. It answers design contract pass 2 (`F-X325-design-contract-pass-2.md` in this folder, sha256 d7727aea, 1 defect retained on a new input, 0 smells, 2 nitpicks) by finding ID. The INT adopts the reviewer's rulings. Revision 2 is kept as `F-X325-design.rev2.md` (sha256 990c2b32) and revision 1 as `F-X325-design.rev1.md` (sha256 f236c103). The product change is unchanged from revision 1. Only the policy assertion and the cites move.

| Finding (pass 2) | Where answered | How |
|---|---|---|
| D1, a step disabled by a step-level `if:` | Approach "Gate", Behavior contracts, A3, Test matrix T7, Test plan | The helper now refuses any `if:` key among the operative lines after `steps:` in the `clippy` job. The job-level `if:` sits above `steps:` and is excluded by the same slice the short-circuit check uses. New mutations `ci-step-if-false` (`if: false`) and `ci-step-if-expression` (`if: ${{ false }}`) are RED. Revision 2's helper accepted both (`logs/f325r3-mutations.log`). The same refusal covers F-X328's third lint, which sits in this job |
| N1, stale intake cite | Acceptance criteria, Backlog promises | Cited by heading, "F-X324 to F-X327 intake" in `docs/sprints/CURRENT_SPRINT.md` (line 355 at d4bf89dd), to be re-pinned at claim |
| N2, step 2 could stop saying to run the commands | Approach "Gate", A3, Test matrix T6 | The helper also requires the opening clause "Under `--full`, and under `--fast` or `--scoped` when `rpptx` or `rpptx-cli` changed, also run" in step 2. New mutations `verify-full-only` and `verify-never-run` are RED. Revision 2's helper accepted both |

Revision 3 evidence. Canonical is d4bf89dd. `git diff --name-only 8af7366b d4bf89dd` lists only plans, reviews and tracker files, and in a `git archive d4bf89dd` export at `/private/tmp/s961-f325-328-r3-export` every file this plan edits or cites equals its predecessor (`lib.rs` dbc0801c, `integration.rs` da75ac49, `verify.md` e3d2e1c0, `ci.yml` 5dfde41a, `test_sprint_workflow.py` a4c72e7a, `crates/rpptx/Cargo.toml` 7d4b2a3c). Revision 2's gate diff applied cleanly, then the revision 3 changes. The policy runs used a throwaway `git init` index inside the export. The export and its scratch directory were removed after the runs. New probe `DESIGN/probes/f325r3_mutations.py` (all eleven gate mutations against the revision 2 and revision 3 helpers). New logs `DESIGN/logs/f325r3-mutations.log`, `f325r3-policy-base.log` and `f325r3-policy-suite.log`. The revision 3 gate diff is `DESIGN/logs/f325r3-proto-gate.diff`, which replaces `f325r2-proto-gate.diff`.

Revision 2 answered design contract pass 1 (`F-X325-design-contract-pass-1.md`, sha256 7b415720, 1 defect, 1 smell, 5 nitpicks) by finding ID. The reviewer reproduced the product change on seventeen profiles.

| Finding | Where answered | How |
|---|---|---|
| D1 | Approach "Gate", A3, Test matrix T6 and T7, Test plan | The policy assertion now takes the CI steps from `self.operative_lines`, so a commented step no longer counts. It requires each command as an exact `- run:` element, passes every operative step line of the `clippy` job through `assert_no_success_short_circuit`, and refuses `continue-on-error` in the job. Its own rejected list now holds seven mutations, including a commented step, `\|\| true` on a new step and on the workspace step, and `continue-on-error: true`. Revision 1's helper accepted five of the seven, and revision 2 rejects all seven (`logs/f325r2-mutations.log`) |
| S1 | Dependency readiness, Open questions | Answered by the INT: the claim route is an F-X308 dependency-prefix checkpoint written by the INT at claim, because F-X308's local gate passed with microscope passes. The edge stays. The "integrated local items suffice" option is withdrawn |
| N1 | Test matrix T4, Test plan | M4 is caught only by the wasm32 check, `/verify` step 8 under `--full` and the CI `wasm` job, observed E0599 by the reviewer. Neither new lint nor `--scoped` sees it. After F-X328 lands, its reduced suite and lint also build that graph |
| N2 | Rejected alternatives | The existing `no-default-features` job and `/verify` step 7 are named, with why the `clippy` job is preferred |
| N3 | Approach "Gate", A3 | The `verify.md` half is anchored to the text between "2. **Lint.**" and "3. **Run the affected local tests.**". A copy outside step 2 no longer passes |
| N4 | Acceptance criteria, Backlog promises | "Independent review and its own labelled commit" now cites `docs/sprints/CURRENT_SPRINT.md:341` |
| N5 | Test matrix, Omitted axes | Cites the reviewer's P13 to P17 |
| Q-F325-1 | Open questions | Answered: P2 and P8 |
| Q-F325-2 | Open questions, checklist | Answered: one F-X325 commit |

Pins: revision 1 pinned canonical `sprint/s96.1` at f9618d84. Canonical is now 8af7366b. `git diff --name-only f9618d84 8af7366b` lists `.claude/plans/F-X286-design.md`, `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md`, none of them a file this plan edits. In a `git archive 8af7366b` export, `crates/rpptx/src/lib.rs` (dbc0801c), `crates/rpptx/tests/integration.rs` (da75ac49), `.claude/commands/verify.md` (e3d2e1c0), `.github/workflows/ci.yml` (5dfde41a) and `scripts/test_sprint_workflow.py` (a4c72e7a) equal `logs/predecessor-files.sha256`, so every line cited below holds at 8af7366b. The backlog row is still at `docs/hld/14-development-backlog.md:9500-9508`. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f325-f326-design-1` (called `DESIGN` below). Revision 1 ran in a `git archive f9618d84` export, and revision 2 in a `git archive 8af7366b` export at `/private/tmp/s961-f325-328-export` with its target at `/private/tmp/s961-f325-328-target`, toolchain 1.97.1 at `~/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin`, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. Both exports and targets were removed after the runs. The policy suite reads `git ls-files`, so its runs used a throwaway `git init` index inside the export, removed with it.

Probes: `DESIGN/probes/f325_profiles.sh` (clippy on every profile), `f325_mutants.sh` and `f325_mutants_2.sh` (M1 to M4), `f325_controls.sh`, and for revision 2 `f325r2_mutations.py` (each gate mutation against the revision 1 and revision 2 helpers). Logs: predecessor `DESIGN/logs/f325-base-profiles.log`, prototype `f325-proto-profiles.log`, mutants `f325-mutants.log` and `f325-mutants-2.log`, controls `f325-proto-controls.log` and `f325-c4-compare.log`, revision 1 policy `f325-policy-base.log`, `f325-policy-proto.log` and `f325-adapter-prose.log`, revision 2 policy `f325r2-mutations.log`, `f325r2-policy-base.log` and `f325r2-policy-suite.log`. Prototype diffs: `DESIGN/logs/f325-proto-lib.diff` (source, unchanged), `DESIGN/logs/f325r2-proto-gate.diff` (revision 2 gate, replaces `f325-proto-gate.diff`) and `DESIGN/logs/f325-proto-adapter.diff` (the regenerated adapter, unchanged). The prototype is evidence only and is not a product change.

## Problem

`SlideMut::add_unstyled_shape` (`crates/rpptx/src/lib.rs:23465-23475`) and its private builder `unstyled_preset_member` (`:23760-23775`) carry no feature gate. Their only product callers are feature-gated:

| Caller | Location | Enclosing gate |
|---|---|---|
| ODP import, `OdpObject::Shape` | `crates/rpptx/src/odp.rs:607` | `mod odp` is `#[cfg(feature = "default-template")]` (`lib.rs:154-155`) |
| HTML import, a styled block | `crates/rpptx/src/html.rs:2332` | `impl Importer<'_>` is `#[cfg(feature = "html-import")]` (`html.rs:1910-1911`) |
| Lib test `issue435_unstyled_shape_route_refuses_a_negative_size` | `lib.rs:47432-47492` | `cfg(test)`. It also calls `Presentation::new`, which is `#[cfg(feature = "default-template")]` (`lib.rs:4192-4196`) |

`html-import` enables `default-template` (`crates/rpptx/Cargo.toml:24-25`). So without `default-template` neither helper has a caller, and rustc reports `dead_code`, which `-D warnings` turns into an error.

`rpptx-cli` selects `rpptx` with `render` and `digital-signatures` only (`crates/rpptx-cli/Cargo.toml:45`, the workspace entry is `default-features = false`, root `Cargo.toml:65`). Its dev-dependency adds `default-template` (`crates/rpptx-cli/Cargo.toml:50`). The final gate lints with `--workspace --all-targets --all-features` (`.claude/commands/verify.md:103-107`, `.github/workflows/ci.yml:824-836`), and the scoped gate with `-p <crate> --all-targets --all-features`. Each of these unifies `default-template` on, through `--all-features` or through the dev-dependency once `--all-targets` builds test targets. No gate builds the CLI's own graph, so the lint has never been seen by a gate.

Observed at the predecessor (`f325-base-profiles.log`), `cargo clippy <profile> -- -D warnings`, library and binary targets only. The reviewer reproduced every row on 8af7366b's identical source:

| ID | Profile | Exit | Errors |
|---|---|---|---|
| P1 | `-p rpptx` (default: `default-template`, `html-import`, `render`, `system-fonts`) | 0 | none |
| P2 | `-p rpptx --no-default-features` | 101 | `function unstyled_preset_member is never used`, `method add_unstyled_shape is never used` |
| P3 | `-p rpptx --no-default-features --features default-template` (the `rpptx-wasm` graph) | 0 | none |
| P4 | `-p rpptx --no-default-features --features html-import` | 0 | none |
| P5 | `-p rpptx --no-default-features --features render` | 101 | the same two |
| P6 | `-p rpptx --no-default-features --features render,digital-signatures` | 101 | the same two |
| P7 | `-p rpptx --all-features` | 0 | none |
| P8 | `-p rpptx-cli` (default `system-fonts`, the ordinary CLI) | 101 | the same two |
| P9 | `-p rpptx-cli --no-default-features` (the musl CLI recipe) | 101 | the same two |
| P10 | `-p rpptx-cli --all-targets` | 0 | none, the dev-dependency adds `default-template` |
| P11 | `-p rpptx-wasm` on the host target | 0 | none |
| P12 | `-p rpptx-wasm --features render` on the host target | 0 | none |

The two lints are the only diagnostics on every failing profile. No other dead code appears without `default-template`.

## Spec reference

- `docs/hld/15-build-and-toolchain.md`, "Feature flags", the table rows for `rpptx` `default-template` (line 347, "The bundled `default.pptx`, `Presentation::new` and ODP") and `html-import` (line 348, "Enables `default-template`"), and the CLI paragraph at lines 370-373.
- `docs/hld/12-testing-strategy.md`, "What CI runs", the clippy row (line 4516).
- `docs/hld/14-development-backlog.md`, F-X325, lines 9500 to 9508.
- `.claude/plans/F-X308-design.md`, "PPT feature candidate and actual consumers" (lines 502-506), which splits `html-import` from `default-template` and states "PPT CLI retains existing render/signature/template feature policy".

## Approach

### Source, one attribute per helper

Unchanged from revision 1. In `crates/rpptx/src/lib.rs`, gate both helpers to `default-template`, the gate of the ODP caller's module and the feature `html-import` already enables:

```rust
    /// Appends a preset shape without a theme style for HTML and ODP imports.
    #[cfg(feature = "default-template")]
    pub(crate) fn add_unstyled_shape(
```

```rust
#[cfg(feature = "default-template")]
fn unstyled_preset_member(
```

The union of the callers' features is `default-template` OR `html-import`, which equals `default-template` because `html-import` implies it. `#[cfg(any(feature = "default-template", feature = "html-import"))]` would compile identically and is not used, because it suggests an `html-import` graph without the template, which the manifest forbids. No `allow(dead_code)` or `cfg_attr` is added. The lib test needs no gate change, because it already cannot compile without `default-template` through `Presentation::new`. The prototype diff is exactly the two added lines (`f325-proto-lib.diff`).

### Gate, so the profile cannot regress

1. `.claude/commands/verify.md`, step 2 "Lint", after "Only cargo test excludes their un-linkable extension test binaries.":

   ```markdown
      Under `--full`, and under `--fast` or `--scoped` when `rpptx` or
      `rpptx-cli` changed, also run `cargo clippy -p rpptx --no-default-features
      -- -D warnings` and `cargo clippy -p rpptx-cli -- -D warnings`. The
      all-features lint turns `default-template` on, so it cannot see code that
      is dead without it.
   ```

2. `.github/workflows/ci.yml`, the `clippy` job, two steps after the workspace lint:

   ```yaml
         - run: cargo clippy -p rpptx --no-default-features -- -D warnings
         - run: cargo clippy -p rpptx-cli -- -D warnings
   ```

3. `scripts/test_sprint_workflow.py`, in `SprintWorkflowTests` directly after `test_verify_checks_both_wasm_targets` (helper `:9411-9417`, test `:9419-9428`), built on the existing `yaml_block` (`:1559`), `operative_lines` (`:1585-1590`) and `assert_no_success_short_circuit` (`:1808-1821`):

   ```python
       F325_REDUCED_PRESENTATION_LINTS = (
           "cargo clippy -p rpptx --no-default-features -- -D warnings",
           "cargo clippy -p rpptx-cli -- -D warnings",
       )

       def assert_reduced_presentation_profiles_are_linted(
           self, verify: str, ci: str
       ) -> None:
           lint_step = verify.split("2. **Lint.**", 1)[1].split(
               "3. **Run the affected local tests.**", 1
           )[0]
           normalized_lint_step = " ".join(lint_step.split())
           self.assertIn(
               "Under `--full`, and under `--fast` or `--scoped` when `rpptx` or"
               " `rpptx-cli` changed, also run",
               normalized_lint_step,
           )
           clippy = self.yaml_block(ci, "  clippy:")
           clippy_lines = self.operative_lines(clippy)
           self.assertNotIn("continue-on-error", clippy)
           step_lines = clippy_lines[clippy_lines.index("steps:") + 1 :]
           self.assertEqual(
               [line for line in step_lines if line.removeprefix("- ").startswith("if:")],
               [],
           )
           self.assert_no_success_short_circuit(step_lines)
           for command in self.F325_REDUCED_PRESENTATION_LINTS:
               self.assertIn(command, normalized_lint_step)
               self.assertIn(f"- run: {command}", clippy_lines)
   ```

   `test_reduced_presentation_profiles_are_linted` applies the helper to the tracked files and then requires an `AssertionError` from each of eleven mutations, under `subTest`: `cli-all-targets` (`--all-targets` inserted into the `verify.md` CLI command), `verify-outside-lint-step` (the step 2 sentence moved to the end of the file), `verify-full-only` (the opening clause replaced by "Under `--full` only, also run"), `verify-never-run` (the opening clause replaced by "Never run"), `ci-step-removed`, `ci-step-commented` (`# - run:`), `ci-step-or-true` (`|| true` on the CLI step), `ci-workspace-or-true` (`|| true` on the workspace step's last folded line), `ci-continue-on-error` (`continue-on-error: true` under the `rpptx` step), `ci-step-if-false` (`if: false` under the `rpptx` step) and `ci-step-if-expression` (`if: ${{ false }}` there). The full text is in `f325r3-proto-gate.diff`.

   A step-level `if:` that evaluates false skips the step and the job still succeeds, so the helper refuses any `if:` key after `steps:`, written either as `if:` under a step or as `- if:` opening one. The clippy job has none today. The opening-clause check pins that step 2 still says to run the commands under `--fast` and `--scoped`, not only that it names them.

   The short-circuit check covers every operative line after `steps:`, not only the two new ones, because `|| true` on a folded continuation line of any step would let the job pass past a failure. The `if:` line above `steps:` contains `== true` legitimately and is excluded by that slice. Exact `- run:` elements reject a suffix on the new steps before the short-circuit check is reached, so `ci-workspace-or-true` is the mutation only the short-circuit check decides.

4. Regenerate `.agents/skills/verify/SKILL.md` with `python3 scripts/sync_agent_skills.py`. Only its `Source SHA-256` line changes.

P2 and P8 are complementary, as the reviewer ruled under Q-F325-1. P2 is the only graph where an item called solely from feature-gated code is dead. P8 is the only gated graph where an item called solely from a `cfg(not(feature = "digital-signatures"))` or `cfg(not(feature = "render"))` variant is dead, because P2 compiles those variants and P8 does not (`crates/rpptx/src/embedded.rs:571` and `:591` are such a pair today). P8 is also the only one that lints `rpptx-cli`'s own binary in its own graph.

### Interaction with F-X328

F-X328 (registered at 8af7366b under Q-S961-INT-39) gates the render-only code in the `rpptx` integration test binary. Its draft extends this gate, adding a third command to the step 2 sentence and to `F325_REDUCED_PRESENTATION_LINTS`, and a test run to step 7 and the CI `no-default-features` job. It is drafted to land after F-X325 and to edit F-X325's lines by content. Its third lint sits in the `clippy` job, so revision 3's `if:` refusal covers it too, observed with F-X328's gate composed on top (`logs/f328/r2-mutations.log`, `ci-third-lint-if-false`). The composed suite ran 253 tests, OK, 2 skipped (`logs/f328/r2-policy-suite.log`). F-X325 does not depend on it.

### What does not change

- Every public item of every profile. `add_unstyled_shape` is `pub(crate)` and `unstyled_preset_member` is private, and neither is re-exported (`lib.rs:153-169`). Their removal from builds without `default-template` therefore changes no public surface. `fx308_feature_consumers_have_exact_surface` (`crates/rdocx/tests/integration_test.rs:48225-48262`) is the only test of that name. It is an `rdocx` test gated on `all(feature = "html-import", feature = "render")` and does not touch `rpptx`. F-X308's per-feature inventory `FEATURE_SURFACE.json` was an untracked design artifact. No tracked `rpptx` surface inventory exists, so none changes.
- Builds with `default-template`, including `rdocx`'s own `rpptx` dependency (`crates/rdocx/Cargo.toml:58`, `default-template` and `render`), `rpptx-py` (`crates/rpptx-py/Cargo.toml:35`) and `rpptx-wasm` (`crates/rpptx-wasm/Cargo.toml:31`). The helpers compile there exactly as before.
- No feature, default, dependency, module, file, trait or binding is added. No Python, WASM or CLI signature changes.

### Out of scope, reduced test targets

`cargo clippy -p rpptx --no-default-features --all-targets -- -D warnings` fails on both sources (`f325-c4-compare.log`, full output in `f325-base-c4-full.log` and `f325-proto-c4-full.log`), because the lib and integration tests call `Presentation::new`, ODP and render methods throughout. The `lib test` target fails with the same 61 errors on both. On the predecessor the two lints also stop the library, so Cargo never reaches the integration binary. On the prototype the library compiles and the integration binary then fails with 424 errors, 487 error lines in all. No error names either helper on the prototype. The `default-template`-only integration binary is now F-X328. Test targets without `default-template` stay unregistered. The F-X325 gate lints library and binary targets only, as the backlog's command does.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A helper compiles exactly where a caller exists | `SlideMut::add_unstyled_shape`, `unstyled_preset_member`, callers `odp.rs:607` and `html.rs:2332` | The `default-template` gate, which `html-import` implies | Clippy on P1 to P12, and the reviewer's P13 to P17 |
| The ordinary CLI graph is lint-clean | `rpptx-cli` binary, P8 and P9 | `rpptx-cli/Cargo.toml:45` feature list, unchanged | Clippy before and after |
| The reduced profiles stay linted | `/verify` step 2, CI `clippy` job | `verify.md`, `ci.yml`, policy assertion | Policy test on the predecessor and fixed gate files, eleven mutations |
| Builds with the template are unchanged | `rpptx` default and all-features, `rpptx-py`, `rpptx-wasm`, `rdocx` | Unchanged manifests | P1, P3, P4, P7, P11, P12, C1 to C3 |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `SlideMut::add_unstyled_shape(&mut self, preset: &str, left: Emu, top: Emu, width: Emu, height: Emu) -> Result<ShapeMut<'_>>`, `pub(crate)` | Present exactly when `default-template` is on. Signature and behavior unchanged | `lib.rs:23465-23475`, callers above | A1, A2, A4 |
| `unstyled_preset_member(id: u32, preset: &str, left: Emu, top: Emu, width: Emu, height: Emu) -> Result<ShapeTreeChild>`, private | Same gate | `lib.rs:23760-23775` | A1, A2 |
| Public surface per profile | Unchanged, both helpers are crate-private | `lib.rs:153-169` re-exports | By source |
| `/verify` step 2 and CI `clippy` | Also lint P2 and P8 with `-D warnings`, under `--full` and under `--fast` or `--scoped` when `rpptx` or `rpptx-cli` changed. No step of the `clippy` job can succeed past a failure or be skipped by a step-level condition | `verify.md:103-107`, `ci.yml:824-836` | A3 |

## Dependency readiness

The backlog declares `**Depends on**: F-X308` (`docs/hld/14-development-backlog.md:9504`). F-X308 is `in-progress` (`docs/sprints/BACKLOG.md:890`, `docs/sprints/CURRENT_SPRINT.md:48`). Its local items are integrated at e7cc614b, "F-X308, compress bundled fonts and split render and HTML import features", which created the `html-import` split this plan relies on (`crates/rpptx/Cargo.toml:24-25`, `html.rs:1910`). Its final debt stays pending at the sprint gate (`.claude/plans/F-X308-design.md:139`). This plan relies only on the integrated feature graph, not on any pending F-X308 evidence.

Claim route, answered by the INT: the edge stays, and the INT writes a formal F-X308 dependency-prefix checkpoint at the F-X325 claim under `.claude/WORKFLOW.md:38-50`. F-X308's approved local provider gate passed with microscope passes ending at 0 defects and 0 smells at an integrated ancestor (e7cc614b). Reviewed status alone would not unblock the edge, and no other route is used (`.claude/commands/claim-feature.md:94-96`).

Re-pin at the claim Base by content: both helpers still lack a gate, the two callers still sit under `mod odp` and `impl Importer<'_>` with the gates above, `html-import` still enables `default-template`, and `rpptx-cli` still selects `rpptx` without `default-template`. Any other S96.1 story that changes `crates/rpptx/src/lib.rs`, `verify.md`, the CI `clippy` job or `scripts/test_sprint_workflow.py` near `:9411-9430` before the claim is reconciled by content.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Clippy on P2, P5, P6, P8 and P9 | Predecessor exit 101 with exactly the two `dead_code` errors. Fixed exit 0 with no diagnostic | Reduced library and CLI graphs | Profile run, `f325_profiles.sh` | `/verify --full` step 2 and the CI `clippy` job run P2 and P8 |
| A2 | Clippy on P1, P3, P4, P7, P10, P11 and P12 | Exit 0 on both, no diagnostic | Template builds, WASM graph on the host | Same run | `/verify --full` workspace lint |
| A3 | Policy test over `verify.md` and `ci.yml` | `test_reduced_presentation_profiles_are_linted` fails on the predecessor gate files, now first on the opening clause, "'Under `--full`, and under `--fast` or `--scoped` when `rpptx` or `rpptx-cli` changed, also run' not found" (`f325r3-policy-base.log`), and passes on the fixed files. All eleven of its mutations are rejected, each by the assertion `f325r3-mutations.log` names | The gate itself | `python3 -m unittest scripts.test_sprint_workflow.SprintWorkflowTests.test_reduced_presentation_profiles_are_linted` | `/verify --full` step 6 runs the whole policy suite. On the revision 3 prototype it ran 252 tests, OK, 2 skipped (`f325r3-policy-suite.log`) |
| A4 | Controls on the fixed source | C1 `cargo clippy -p rpptx -p rpptx-cli --all-targets --all-features -- -D warnings` exit 0. C2 `cargo check --target wasm32-unknown-unknown -p rpptx-wasm` exit 0. C3 `cargo test -p rpptx --lib issue435_unstyled_shape_route_refuses_a_negative_size` passes | Scoped lint, WASM, the helper's own test | `f325_controls.sh` | `/verify --full` |
| A5 | Adapters | `python3 scripts/sync_agent_skills.py --check` reports `drifted: .agents/skills/verify/SKILL.md` before regeneration and "26 skills in sync" after, with only the `Source SHA-256` line changed. `python3 scripts/prose_check.py .claude/commands/verify.md` reports 0 violations. Observed on both revisions (`f325-adapter-prose.log`, `f325r2-policy-suite.log`) | Codex adapters, voice rules | Command run | `/verify --full` step 6 |

Semantic predecessor RED: A1 and A3. A2, A4 and A5 are controls.

Backlog promises: the two lints are gated to the features whose code calls them (Approach, A1, M1 to M4), every supported `rpptx-cli` profile is lint-clean (A1, P8 and P9, and the reviewer's P13 and P14), the profile is added to the gate so it cannot regress (A3, D1), every feature profile's public surface is unchanged (What does not change, A2), harness unchanged (Hash harness). Independent review and its own labelled commit come from the intake paragraph under the heading "F-X324 to F-X327 intake" in `docs/sprints/CURRENT_SPRINT.md` (line 355 at d4bf89dd, re-pinned by heading at claim) (checklist).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | No features, CLI default, CLI no-default | Lint-clean | No gate (M3, observed both lints on P2 and P8, equal to the predecessor) |
| T2 | Builder gate removed alone | Lint on `unstyled_preset_member` | M2, observed `function unstyled_preset_member is never used` on P2 and P8 |
| T3 | Method gate removed alone | Build fails | M1, observed `E0425 cannot find function unstyled_preset_member` on P2 and P8, a compile error rather than the lint, because the method then calls a gated-out builder |
| T4 | `default-template` without `html-import` | Builds, the ODP caller reaches the method | M4, both gates on `html-import`. P2 and P8 stay clean, so neither new lint and no `--scoped` run sees it. It is caught only by the wasm32 check, `/verify` step 8 under `--full` and the CI `wasm` job, whose path filter includes `crates/**` (`.github/workflows/ci.yml:99-105`), observed `E0599 no method named add_unstyled_shape` there and on P3 by the reviewer. Once F-X328 lands, its `default-template`-only lint and suite also build that graph |
| T5 | Default, all-features, WASM graph | Unchanged | A gate that drops the helper where a caller exists |
| T6 | Gate files without the commands, with a command outside step 2, or with step 2 no longer saying to run them under `--scoped` | Policy test fails | `ci-step-removed`, `cli-all-targets`, which would hide the lint (P10), `verify-outside-lint-step`, `verify-full-only` and `verify-never-run`. Revision 2's helper accepted the last two |
| T7 | A CI step that cannot fail or never runs | Policy test fails | `ci-step-commented`, `ci-step-or-true`, `ci-workspace-or-true`, `ci-continue-on-error`, `ci-step-if-false` and `ci-step-if-expression`. Revision 1's helper accepted the first four, and revision 2's accepted the two `if:` mutations. A job-level `if:` above `steps:` is shared by every job and guarded by the existing owner-exclusion assertion, so it stays outside this story |

Omitted axes, now observed rather than argued: the reviewer's P13 `rpptx-cli --all-features`, P14 `rpptx-cli --no-default-features --features parallel`, P15 `rpptx` with `digital-signatures` only, P16 with `agile-encryption` only and P17 with `default-template,render` all exit 0 on the fixed source. The wasm32 target itself is checked (C2), not linted, as today. Reduced test targets are out of scope, see Approach.

## Rejected alternatives

- `#[allow(dead_code)]` or `#[cfg_attr(not(feature = "default-template"), allow(dead_code))]` on the helpers. Excluded by the story. It also keeps unused code in the shipped CLI.
- Gate on `any(feature = "default-template", feature = "html-import")`. Identical graph, see Approach.
- Move the helpers into `odp.rs` or `html.rs`. Both modules call them, so they would still need a shared home and a gate.
- Lint only in CI, not in `/verify`. CLAUDE.md names `/verify` as the gate, so a local run would stay blind.
- Put the lints in the existing CI `no-default-features` job (`.github/workflows/ci.yml:565-573`) and `/verify` step 7. Those run reduced-feature tests under `--full` only, while the `clippy` job and step 2 already hold every `-D warnings` lint and run under `--fast` and `--scoped` for a changed crate, which is where a dead helper should be caught.
- A Rust test that shells out to `cargo clippy` per profile. A nested Cargo under the test harness fights the outer build lock and multiplies build time.
- Lint all five failing profiles. P5, P6 and P9 add no graph that P2 and P8 do not already cover here, at three more builds per gate run.
- A substring match over the whole `clippy` job, revision 1's form. It accepts a commented step and a step that cannot fail (D1).

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor, own `CARGO_TARGET_DIR`: on the unchanged claim Base, `cargo clippy --locked -p rpptx --no-default-features -- -D warnings` and `cargo clippy --locked -p rpptx-cli -- -D warnings`. Then the claim Base with only the new policy test added, so `verify.md` and `ci.yml` are still the predecessor files, `python3 -m unittest scripts.test_sprint_workflow.SprintWorkflowTests.test_reduced_presentation_profiles_are_linted` | A1 RED with exactly the two `dead_code` errors, A3 RED |
| local scoped | regression | Fixed source, P1 to P12 with `f325_profiles.sh` or the same commands | A1, A2 GREEN |
| local scoped | regression | `python3 -m unittest scripts.test_sprint_workflow.SprintWorkflowTests.test_reduced_presentation_profiles_are_linted`, plus the existing `test_verify_checks_both_wasm_targets`, `test_python_pr_job_builds_both_extensions_before_pytest`, `test_verify_runs_the_release_regressions`, `test_agent_facing_repository_claims_resolve_against_the_workspace` and `test_agent_facing_claim_contract_rejects_stale_mutations`, in a git worktree | A3 GREEN with all eleven mutations rejected, existing policy unchanged |
| local scoped | regression | Gate mutations: run `DESIGN/probes/f325r3_mutations.py` from the worktree root, or rely on the test's own `subTest` list | Each of the eleven rejected. On the design prototype revision 2's helper accepted four of them (`ci-step-if-false`, `ci-step-if-expression`, `verify-full-only`, `verify-never-run`) and revision 3's rejected all eleven |
| local scoped | regression | Source mutants on the fixed source, each with its sha256 and a verified restore. M1 delete the method's gate. M2 delete the builder's gate. M3 delete both. M4 change both gates to `html-import` | M1 fails P2 and P8 with E0425. M2 fails P2 and P8 with the builder lint. M3 fails P2 and P8 with both lints. M4 passes P2 and P8 and fails `cargo check --target wasm32-unknown-unknown -p rpptx-wasm` and P3 with E0599. Deleting an attribute leaves its indentation, a formatting-only difference |
| local scoped | risk rider | C1 to C3 as A4, `cargo fmt --all --check`, `python3 scripts/sync_agent_skills.py --check`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`, which now includes the two reduced lints, the wasm32 check that rejects M4, and the CI `clippy` and `wasm` jobs | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/15-build-and-toolchain.md`, "Feature flags": after the paragraph that ends "Python, WASM and CLI manifests do not select agile-encryption." (line 377), add the paragraph "The all-features workspace lint turns `default-template` on, so it cannot see code that is dead without it. `/verify` and the CI clippy job therefore also lint the reduced `rpptx` library graph with `--no-default-features` and the ordinary `rpptx-cli` graph, which selects `render` and `digital-signatures` without the template."
- `docs/hld/12-testing-strategy.md`, "What CI runs", the clippy row (line 4516) becomes "`cargo clippy --workspace --all-targets --all-features --exclude rdocx-py --exclude rpptx-py -- -D warnings`, then `cargo clippy -p rpptx --no-default-features -- -D warnings` and `cargo clippy -p rpptx-cli -- -D warnings`".
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- No row of `.claude/skills/risk-routing.md` is triggered. No feature flag or default changes, no public item changes, and no crate edge changes.
- The gate edit adds its own checks: `python3 scripts/sync_agent_skills.py --check` for the regenerated adapter, `python3 scripts/prose_check.py` over the edited `verify.md`, and the policy test as A3. Both are in `/verify --full` step 6 already.
- Cost, accepted by the INT under Q-F325-2: every later `rpptx` or `rpptx-cli` story pays two more clippy builds under `--fast` and `--scoped`.

## Hash harness

Unchanged. The harness builds its samples with default features, where both helpers compile exactly as before. A `cfg` attribute changes no output byte of a build that keeps the item.

## Implementation checklist

- [x] The INT writes the F-X308 dependency-prefix checkpoint at claim. Re-pin the claim Base by content
- [x] Predecessor RED for A1 and A3 on the claim Base, own target
- [x] Product: the two `#[cfg(feature = "default-template")]` attributes
- [x] Gate: `verify.md` step 2, the CI `clippy` steps, the revision 3 policy test, regenerated adapter
- [x] GREEN on P1 to P12 and A3 with all eleven gate mutations rejected, then M1 to M4 with sha256 and restore, M4 through the wasm32 check
- [x] Controls C1 to C3, format, adapter check and prose
- [x] HLD 15 and HLD 12 sentences
- [x] Independent `/microscope` review
- [x] One labelled commit `F-X325, keep rpptx-cli lint-clean without the default template feature`, holding the source, gate, regenerated adapter, policy test and HLD edits, with a body paragraph naming the gate addition and why, and `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promise has an entry point and an A-ID: the gated helpers (A1, A2, M1 to M4), the clean CLI profiles (A1), the gate that cannot be silently disabled, skipped or narrowed to `--full` (A3, eleven mutations), unchanged builds with the template (A2, A4) and the regenerated adapter (A5). Both helpers' callers are enumerated by `grep -rn "add_unstyled_shape\|unstyled_preset_member" crates/`, which finds the two product callers, the definitions, the builder's call inside the method and the one lib test, and no binding or other crate. The one mutant the new lints miss, M4, is named with the existing gate that catches it. No public signature, XML placement, numeric conversion, cache or performance budget is involved. Every open question is answered.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F325-1 | F-X325 A1, A3, the gate | Which reduced profiles the gate lints | Answered: P2 and P8. Reviewer ruling in `F-X325-design-contract-pass-1.md`, adopted by the INT on 2026-11-13 |
| Q-F325-2 | F-X325 A3, `verify.md`, `.agents/skills/verify/SKILL.md`, `ci.yml`, the commit | Where the gate lives and how the commit is split | Answered: `verify.md` step 2 plus the CI `clippy` job plus the policy assertion, landed as one F-X325 commit. The separate-commit rule at `.claude/WORKFLOW.md:497-507` is triggered by a change to WORKFLOW.md itself, which this is not, and repository precedent adds gate commands inside F-ID commits (46b573b9, f9b537c1, df97213b). Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F325-3 | F-X325 claim | F-X308 readiness | Answered: the edge stays, and the claim route is an F-X308 dependency-prefix checkpoint written by the INT at claim, since F-X308's local gate passed with microscope passes. INT, 2026-11-13 |

## INT approval, 2026-11-13

The claude INT approves the current revision (sha256 cbb0662d) after 3 independent design contract passes, the last with 0 defects, 0 smells and 0 nitpicks (`.claude/reviews/F-X325-design-contract-pass-3.md`). The claim waits for the F-X308 dependency-prefix checkpoint, which the INT writes once and F-X325 and F-X328 both cite. The gate lands in the same F-X325 commit as the source change.

## INT clarification, structural CI policy assertion, 2026-11-13

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f325-impl-1/reviews/F-X325-microscope-pass-1.md`, D1). Searching for the pinned `- run:` lines lets a step stop linting or failing through continuation lines (`-A dead_code`, `--cap-lints allow`, `|| echo skipped`, a pipe without pipefail), step keys (`shell:`, `env: RUSTFLAGS`, a quoted or spaced `if`), job-level `env` or `defaults`, and the workspace step's `|| :`. The policy assertion instead pins structure. It compares the `clippy` job's whole operative step tuple, parsed as YAML, to an exact expected tuple, and pins the job's keys to exactly `if`, `name`, `runs-on` and `steps`. A step `name:` and `working-directory: crates/rpptx` stay allowed. It also refuses a workflow-level `env` or `defaults` that sets `RUSTFLAGS` or a run shell. Every bypass the review lists becomes a named mutation that must be RED. F-X328 extends the same expected tuple for its third lint and its suite job. The verify.md step 2 anchor is unchanged.

## INT clarification 2, pinned workflow structure, 2026-11-13

Recorded by the claude INT from microscope passes 2 and 3 (`~/rdocx-temp-custody-20261112/s961-f325-impl-1/reviews/`). Besides the clippy job's step tuple, the policy assertion pins the clippy job's lines before `steps:` with their values and requires exactly those lines there, requires the clippy block to be ASCII, checking the raw ci.yml text before any line splitting, pins the workflow's top-level keys to exactly `name`, `on`, `permissions`, `env` and `jobs` in that order and the top-level `env` entry exactly, and requires every job name under `jobs` to be unique. A new top-level workflow key, a new workflow `env` variable or a reordering therefore needs a deliberate test edit. F-X328 and F-X332 extend the same assertion.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f325-impl-1`, and the worker ticked them in its behaviour commit. The two cfg gates match every caller across the twelve profiles and the reviewers' extra profiles, and M1 to M4 behaved as planned. Five microscope passes hardened the CI policy assertion from line search to structure, ending at 0 defects and 0 smells with 47 named mutations rejected. Accepted residual: a double-quoted string opened in the previous job and closed in a comment line can swallow the clippy job under a lenient YAML loader, which strict YAML 1.2 refuses. Full YAML structure checks and the shared `yaml_block` early stop move to F-X332.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumers F-X328 and F-X332, which extend the same clippy job and policy assertion. It actually passed predecessor RED and fixed GREEN across the profile matrix, mutants M1 to M4, the policy assertion with 47 named mutations, the full policy suite, the agent adapters, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope passes 1 to 5 ending at 0 defects and 0 smells. The source is integrated at `dcb5a909`, the squash of the reviewed worker head `d2754122`. The CI clippy and wasm jobs and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
