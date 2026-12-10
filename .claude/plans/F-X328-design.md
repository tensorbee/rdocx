# F-X328, Compile the rpptx integration tests with only the default template feature

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X308
**Test gate**: regression

Draft revision 2 of 2026-11-13. It answers design contract pass 1 (`F-X328-design-contract-pass-1.md` in this folder, sha256 8dab5638, 1 defect, 1 smell, 2 nitpicks) by finding ID. The INT adopts the reviewer's rulings on Q-F328-1 to Q-F328-4, with their conditions. Revision 1 is kept as `F-X328-design.rev1.md` (sha256 76d145b1). The test-file change is unchanged from revision 1. The gate gains the pinned uv oracle and a step-condition refusal, and A2 gains an exact list check.

| Finding | Where answered | How |
|---|---|---|
| D1, the CI job does not provision the pinned python-pptx oracle | Approach "The gate", A2, A5, Test matrix T5, Test plan, HLD impact | Two tests in the profile, `dump_deck_matches_python_pptx_1_0_2_for_the_corpus` (`integration.rs:22448` in the prototype) and `resolved_visual_dump_matches_python_pptx_1_0_2` (`:22516`), run `uv`. With PATH reduced to the toolchain and the system directories the reduced run gives 324 passed, 2 failed, both "No such file or directory" at `:22480` and `:22537` (`logs/f328/r2-reduced-minimal-path.log`). That is the RED for the requirement. With uv on PATH both pass (`r2-reduced-uv-oracles.log`). The `no-default-features` job gains the pinned `setup-uv` step and `UV_CACHE_DIR`, the helper requires both, and `ci-no-uv`, `ci-unpinned-uv` and `ci-no-uv-cache` are RED. Step 7 now says the run needs the pinned uv oracle |
| S1, a step-level `if:` disables the suite, the fetch or the third lint | Approach "The gate", A5, Test matrix T6 | The helper refuses any `if:` key after `steps:` in the `no-default-features` job. `ci-suite-if-false`, `ci-fetch-if-false` and `ci-setup-if-false` are RED, and revision 1's helper accepted the first two (`logs/f328/r2-mutations.log`). The third lint is covered by F-X325 revision 3's identical refusal in the `clippy` job, and this test also asserts that with `ci-third-lint-if-false` |
| N1, over-gating seen only by a count re-derived at claim | A2, Test matrix T3, Test plan, Contract closure | A2 now requires the reduced list to equal the default list minus exactly the tests whose attributes require `render` or `html-import` (`DESIGN/probes/f328_list_check.py`), and every added attribute to trace to the derivation logs or a `use` split (`f328_attribution.py`). On the prototype: expected 342, actual 342, and 98 error-round, 121 dead-code and 2 `use` attributes, none unattributed. M3, the whole-file gate, fails the list check (expected 342, actual 0). M4, a render gate on `issue435_shared_opc_refusal_reaches_presentation_and_stored_file_validation`, fails the attribution check (`logs/f328/r2-list-attribution.log`) |
| N2, stale intake cite | Backlog promises | Cited by heading, "F-X320, F-X328 and F-X329 intake" in `docs/sprints/CURRENT_SPRINT.md` (line 351 at d4bf89dd), re-pinned by heading at claim |
| Q-F328-1 to Q-F328-4 | Open questions, Dependency readiness, Risk routing | Answered by the reviewer's rulings, adopted by the INT |

Revision 2 evidence. Canonical is d4bf89dd. `git diff --name-only 8af7366b d4bf89dd` lists only plans, reviews and tracker files. In a `git archive d4bf89dd` export at `/private/tmp/s961-f325-328-r3-export`, `integration.rs` (da75ac49), `lib.rs` (dbc0801c), `crates/rpptx/Cargo.toml` (7d4b2a3c), `verify.md`, `ci.yml` and `test_sprint_workflow.py` equal the revision 1 predecessor. `f328-proto.diff` applied to it gives a51b5336 again. The gate is drafted on top of F-X325 revision 3's gate (`DESIGN/logs/f325r3-proto-gate.diff`), and this story's revision 2 gate diff against it is `DESIGN/logs/f328/r2-proto-gate.diff`, which replaces `f328-proto-gate.diff`. Runs used target `/private/tmp/s961-f325-328-r3-target` and `TMPDIR`s under `/private/tmp/s961-f325-328-r3-tmp`, the policy runs a throwaway `git init` index, and all were removed afterwards. Local uv is 0.11.19, not the CI pin 0.10.2. The local GREEN for the two oracle tests therefore shows that uv is needed, not that 0.10.2 passes. That stays with the CI `no-default-features` job, which installs 0.10.2 as the `test` and `msrv` jobs do. New probes: `f328r2_uv.sh`, `f328r2_mutations.py`, `f328_list_check.py` and `f328_attribution.py`. New logs under `DESIGN/logs/f328/`: `r2-uv.log`, `r2-reduced-minimal-path.log`, `r2-reduced-uv-oracles.log`, `r2-mutations.log`, `r2-list-attribution.log`, `r2-policy-base.log` and `r2-policy-suite.log`.

Revision 1 evidence. Pins: canonical `sprint/s96.1` at 8af7366b, where the story was registered under Q-S961-INT-39. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f325-f326-design-1` (called `DESIGN` below), with this story's logs under `DESIGN/logs/f328/`. Every run used one `git archive 8af7366b` export at `/private/tmp/s961-f325-328-export` with its target at `/private/tmp/s961-f325-328-target`, toolchain 1.97.1 at `~/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin`, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608` unless a row says otherwise. Corpus runs set `RDOCX_PPTX_CORPUS_DIR` to the canonical tree's gitignored `corpus/pptx`, read only. The policy suite reads `git ls-files`, so its runs used a throwaway `git init` index inside the export. The export, target, its `TMPDIR`s under `/private/tmp/s961-f325-328-tmp` and the index were removed after the runs. Predecessor: `crates/rpptx/tests/integration.rs` da75ac49 (39415 lines), `crates/rpptx/src/lib.rs` dbc0801c, `crates/rpptx/Cargo.toml` 7d4b2a3c.

Probes: `DESIGN/probes/f328_build.sh` (builds the binary with only `default-template`, keeping JSON diagnostics), `f328_errors.py` (summarizes them), `f328_gate.py` (the gating procedure), `f328_iterate.sh` and `f328_iterate_warnings.sh` (the rounds), `f328_checks.sh` (run, lint, test lists on both sources), `f328_mutants.sh` (M1 to M3). Logs: predecessor `base-build.log` and `base-errors.txt`, rounds `iter1-*` to `iter4-*`, `warn1-*` and `warn2-*`, summary `f328-iteration-summary.txt`, prototype `proto-checks.log`, `proto-reduced-corpus-stack.log`, `proto-reduced-fx216-corpus.log`, `proto-default-full.log`, test lists `base-default-list.txt`, `base-all-list.txt`, `proto-default-list.txt`, `proto-all-list.txt` and `proto-reduced-list.txt`, mutants `mutants.log`, gate `f328-policy-base.log` and `f328-policy-suite.log`. Prototype diffs: `DESIGN/logs/f328/f328-proto.diff` (the test file, 231 added and 6 removed lines) and `DESIGN/logs/f328/f328-proto-gate.diff` (the gate, against the F-X325 revision 2 gate). The prototype file is a51b5336 after rustfmt. `proto-checks.log` ran on its pre-rustfmt form 805914f5, which differs only in the order of two `use` lines. The prototype is evidence only and is not a product change.

## Problem

`cargo test -p rpptx --no-default-features --features default-template --test integration` does not compile. Observed on the predecessor (`DESIGN/logs/f328/base-build.log`, `base-errors.txt`): `could not compile rpptx (test "integration") due to 229 previous errors`. The library itself is clean in that profile (F-X325's P3). By code: E0599 185, E0433 22, E0422 6, E0425 6, E0432 3, E0689 3, E0308 2, E0614 2. 228 errors are in `crates/rpptx/tests/integration.rs` and one in `crates/rpptx/examples/render_deck.rs`, which the test binary includes as `mod render_deck_example` (`integration.rs:9495-9497`) although that example declares `required-features = ["default-template", "render"]` (`crates/rpptx/Cargo.toml:72-74`).

Every error is a use of something the `render` feature provides:

| Kind | Examples, count | Gate in the library or manifest |
|---|---|---|
| `Presentation` methods | `render_deterministic` 39, `render_media_timeline_deterministic` 20, `render_timeline_deterministic` 19, `to_notes_pdf_deterministic` 17, `slide_png_deterministic` 19, `export_animation_deterministic` 12, `effective_geometry` 10, `text_layout_deterministic` 9, `notes_page_pngs_deterministic` 8, `set_slide_layout` 6, `to_pdf_deterministic` 6, and others | `#[cfg(feature = "render")]`, for example `set_slide_layout` (`lib.rs:9614`), `effective_geometry` (`:9519`), `materialize_geometry` (`:9570`), `fit_report` (`:5218`), `text_layout_deterministic` (`:5612`) |
| Re-exported types | `AnimationExportOptions`, `AnimationFormat`, `AnimationSegment`, `AnimationTransition`, `GifLoopBehavior`, `DeterministicAnimation`, `HandoutLayout`, `MediaFallbackPolicy`, `MediaPlaybackPhase`, `TimelinePosition`, `DeterministicTimelineFrame` | `#[cfg(feature = "render")] pub use animation::{...}` (`lib.rs:158-162`) and the other `render` re-exports |
| Optional dependencies | `lopdf` (`integration.rs:20124`, `:20134`, `:20259`), `jpeg_encoder` (`:800-801` in `fx218_encoded_media_bodies`) | `render = ["dep:jpeg-encoder", "dep:lopdf", ...]` (`Cargo.toml:28-36`) |
| Follow-on errors | E0308, E0614, E0689 | Types inferred from the missing items above |

The F-X308 clarification records the same state: "the integration test binary already failed to compile at Base with 230 errors from render-only APIs used under `default-template`. F-X308 adds no new error there, and the remaining 229 predate it" (`.claude/plans/F-X308-design.md:594-596`). The backlog row's "about 230 errors recorded at the F-X308 Base (`1d0cd644`)" is the same population, and 229 is the count at 8af7366b.

The file already carries 82 top-level `cfg` attributes, among them 24 `#[cfg(feature = "render")]` and 14 `#[cfg(feature = "html-import")]` (for example `:1247`, `:1400`, `:1521`, `:1838`). The 229 errors are the render uses that were never gated. The workspace gate never builds this profile, because every lint and test run there enables `render`.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X328, lines 9530 to 9538.
- `.claude/plans/F-X308-design.md`, "INT clarification, rpptx default-template test binary, 2026-11-13" (lines 594-596).
- `docs/hld/15-build-and-toolchain.md`, "Feature flags", the `rpptx` `default-template` and `render` rows (lines 347 and 352), and "CI job matrix", "A dedicated no-default-features job" (lines 1038-1039). The backlog cites "15-build-and-toolchain.md feature profiles", which has no section of that name. "Feature flags" is the section that defines the profiles.
- `docs/hld/12-testing-strategy.md`, "What CI runs", the `no-default-features` row (line 4509) and the `clippy` row (line 4516). The backlog cites "12-testing-strategy.md feature profile tests", which has no section of that name either. "What CI runs" is where the profile runs are listed.
- `.claude/plans/F-X325-design.md` revision 2, whose gate this story extends.

## Approach

Test-only, in `crates/rpptx/tests/integration.rs`, plus the gate. No product file changes.

### The rule

Every top-level item of the test file that the `default-template`-only build cannot compile, or that is dead in that build, gets `#[cfg(feature = "render")]`. Nothing else changes.

- Placement follows the file's existing convention. On a test, the attribute goes directly after `#[test]`, as at `:1520-1522` (`#[test]`, `#[cfg(feature = "render")]`, `#[ignore = ...]`). On any other item, directly above the item line, as at `:1247-1248`.
- An item that already carries an `html-import` gate gets a second attribute. Multiple `cfg` attributes must all hold, and the file already stacks them that way (`#[cfg(all(feature = "digital-signatures", feature = "render"))]` at `:12040`). No item needed any feature but `render`.
- A top-level `use` list that mixes render-only names with ordinary ones is split. The render-only names move to a gated `use` beside it. Two lists are split: `use rpptx::{...}` (`:9472-9480`) loses `HandoutLayout`, `MediaDiagnostic`, `MediaFallbackPolicy`, `MediaPlaybackPhase` and `TimelinePosition`, and `use oxml_layout::{...}` (`:9469`) loses `MediaId`, `PageFrame`, `Paint` and `Rect`. They become:

  ```rust
  #[cfg(feature = "render")]
  use oxml_layout::{MediaId, PageFrame, Paint, Rect};
  use oxml_layout::{PositionedElement, walk};
  ```

  ```rust
  #[cfg(feature = "render")]
  use rpptx::{
      HandoutLayout, MediaDiagnostic, MediaFallbackPolicy, MediaPlaybackPhase, TimelinePosition,
  };
  ```

- `mod render_deck_example;` (`:9495-9497`) gets the gate too, which matches the example's own `required-features`.

### Deriving the set

The set is derived mechanically, not chosen by hand, so it is exactly the items the profile cannot hold:

1. Build with `cargo test -p rpptx --no-default-features --features default-template --test integration --no-run --message-format=json`.
2. For each error, gate the top-level item that contains its primary span (`DESIGN/probes/f328_gate.py ... errors`), and split a mixed `use` by hand.
3. Repeat until the build has no error. On the prototype: 229 errors, then 304 after the `rpptx` `use` split exposed its names at each use site, gating 87 items, then 19 errors gating 9, then 6 gating 2, then 0.
4. Then gate each item the build reports as `is never used` or `is never constructed` (`f328_gate.py ... warnings`), and split each `use` reported as unused. Repeat until no warning remains. On the prototype one round gated 121 dead items, and two import splits cleared the last warnings.

The prototype result (`f328-proto.diff`) is 221 added `#[cfg(feature = "render")]` lines: 86 on tests and 135 on other items (101 helper functions, 19 constants, 12 structs, 2 `use` lists and the `mod`). With the 18 tests already gated on `render` and the 12 on `html-import`, the profile holds 342 of the default profile's 458 tests. The set depends on the source, so the implementer re-derives it with the same probes on the claim Base rather than replaying the diff.

### Why item level

Whole-item gating is how the file already gates every feature-specific item. A test that calls one render method among many template assertions is gated whole, so the reduced profile does not run its template half. That half still runs in every default and all-features run. Splitting test bodies with statement-level `cfg` would keep a little more coverage in the reduced profile at the cost of a second gating style inside 86 test bodies, more places to look for no case the default profile misses.

### The gate

`.claude/commands/verify.md`, `.github/workflows/ci.yml` and `scripts/test_sprint_workflow.py`, drafted on top of F-X325 revision 3's gate. The full text is `r2-proto-gate.diff`.

1. Run the profile where reduced-feature tests already run. `/verify` step 7 "The no-default-features path" gains, after its `oxml-layout` sentence:

   ```markdown
      available. Then run the presentation integration suite without `render`:
      `RUST_MIN_STACK=8388608 cargo test -p rpptx --no-default-features --features default-template --test integration`.
      It reads the presentation corpus and runs the pinned python-pptx oracle
      through uv, as the workspace suite does. Run once under `--full`. The plan
      records its
   ```

   The command stays on one line, because the existing policy regex `cargo test -p ([a-z0-9-]+) --no-default-features` (`scripts/test_sprint_workflow.py:10523-10526`) reads `verify.md` without normalizing whitespace.

2. The CI `no-default-features` job (`.github/workflows/ci.yml:565-573`) gains three steps after its `oxml-layout` run. The uv step is the `test` job's, verbatim (`ci.yml:194-198`):

   ```yaml
         - name: Set up uv 0.10.2
           uses: astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d # v10.0.1
           with:
             version: "0.10.2"
             enable-cache: false
         - name: Fetch pinned presentation corpus
           run: python3 scripts/fetch_pptx_corpus.py
         - name: Test presentations with only the default template
           env:
             UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"
             RUST_MIN_STACK: "8388608"
           run: cargo test -p rpptx --no-default-features --features default-template --test integration
   ```

   All three are required. Two tests in the profile run the pinned python-pptx 1.0.2 oracle through `uv` and fail with "No such file or directory" without it (`r2-reduced-minimal-path.log`, 324 passed, 2 failed). `UV_CACHE_DIR` keeps the oracle's cache in the runner's temporary directory, as on the `test` and `msrv` workspace steps. `fx216_two_frozen_corpus_merges_preserve_inputs_counts_and_current_graphs` reads the corpus and stays in the profile, failing with "required frozen F216 corpus" without it (`proto-checks.log`) and passing with it (`proto-reduced-fx216-corpus.log`). Without the 8 MiB stack the run aborts: `added_pictures_carry_a_rectangle_geometry_after_their_transform` (`:19543`) "has overflowed its stack" (`proto-reduced-corpus-stack.log`). The `test` job is not used, because its steps are pinned by the oracle environment contract (`assert_workspace_oracle_environment_contract`).

3. Lint the profile beside F-X325's two reduced lints, so a dead render-only helper fails the gate rather than only warning. F-X325's step 2 sentence lists a third command, `cargo clippy -p rpptx --no-default-features --features default-template --test integration -- -D warnings`, and its closing clause becomes "turns `default-template` and `render` on, so it cannot see code that is dead or broken without them". The CI `clippy` job gains `- run: cargo clippy -p rpptx --no-default-features --features default-template --test integration -- -D warnings` on one line, so F-X325's exact-element check holds.

4. Policy, in `scripts/test_sprint_workflow.py`:
   - `F325_REDUCED_PRESENTATION_LINTS` gains the third command, so F-X325's assertion covers it, including revision 3's refusal of a step-level `if:` in the `clippy` job.
   - A new `assert_default_template_presentation_suite_runs(self, verify: str, ci: str) -> None` and `test_default_template_presentation_suite_runs`, after F-X325's test. The helper requires `RUST_MIN_STACK=8388608 ` plus the command inside step 7, between "7. **The no-default-features path.**" and "8. **The wasm targets.**". In the CI job it requires, through `operative_lines`, exactly one `astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d` step whose `with:` lines are `version: "0.10.2"` and `enable-cache: false` (read with the existing `yaml_steps`, `yaml_step_actions`, `yaml_block` and `yaml_direct_lines`, as `assert_workspace_oracle_environment_contract` reads the `test` job's), the exact `run: python3 scripts/fetch_pptx_corpus.py` and `run: <command>` lines, the uv step and the fetch before the run, and `env:`, `UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"` and `RUST_MIN_STACK: "8388608"` directly before the run. It refuses `continue-on-error`, refuses any `if:` key among the operative lines after `steps:`, and passes those lines through `assert_no_success_short_circuit`. The test rejects thirteen mutations, each applied inside the `no-default-features` block because the `test` job holds identical uv and corpus steps: `verify-step-removed`, `ci-suite-removed`, `ci-suite-commented`, `ci-suite-or-true`, `ci-continue-on-error`, `ci-no-corpus`, `ci-default-stack`, `ci-no-uv`, `ci-unpinned-uv` (`version: "latest"`), `ci-no-uv-cache`, `ci-suite-if-false`, `ci-fetch-if-false` and `ci-setup-if-false` (`if: ${{ false }}`). It then requires F-X325's helper to reject `ci-third-lint-if-false`.
   - `assert_agent_facing_repository_claims` expects `["oxml-layout", "rpptx"]` from the step 7 regex instead of `["oxml-layout"]` (`:10526`). Its `package` mutation still fails, because it renames `oxml-layout`.
   - `assert_workspace_oracle_environment_contract` counts 7 `RUST_MIN_STACK` keys in `ci.yml` instead of 6 (`:2802`), for the new step's stack. No assertion counts `UV_CACHE_DIR` keys or `setup-uv` steps across the workflow, so the new uv step moves no third expectation (the reviewer's check, and the full suite below).

5. Regenerate `.agents/skills/verify/SKILL.md`. Only its `Source SHA-256` line changes.

### Interaction with F-X325 and F-X326

- F-X325 adds the step 2 sentence, the two `clippy` steps and `F325_REDUCED_PRESENTATION_LINTS`. This plan edits those lines, so it lands after F-X325 and re-applies by content. No formal edge is added (Q-F328-3).
- F-X326 edits the issue435 region of the same test file. No issue435 item is gated here, and the hunks are disjoint. F-X326's probes applied on top of this prototype give a file that passes the 20 issue435 tests and leaves no directory in both profiles, with clippy and rustfmt clean (`DESIGN/logs/f326r2-combined-*`). F-X326 was approved at e89969ab and claimed at d4bf89dd, so it is expected to land first. This plan then re-derives its gated set on a claim Base that includes F-X326, and the procedure absorbs any test F-X326 adds. F-X326's guard and new test use only `default-template` APIs, which the combined runs confirm.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| The integration binary compiles and passes with only `default-template` | `cargo test -p rpptx --no-default-features --features default-template --test integration` | `#[cfg(feature = "render")]` on the items the profile cannot hold | Build, lint, run, test list |
| The default and all-features runs are unchanged | `cargo test -p rpptx --test integration`, `--all-features`, the workspace suite | The attributes evaluate true wherever `render` is on | Test lists and outcomes on both sources |
| The profile stays in the gate | `/verify` steps 2 and 7, CI `clippy` and `no-default-features` jobs | `verify.md`, `ci.yml`, policy assertions | Policy tests on the predecessor and fixed gate files |
| Excluded | The `rpptx` lib tests with only `default-template`, which already pass (F-X308 clarification), and test targets without `default-template` | Not in the backlog row | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| A test or helper calling a `render`-gated API | Compiled exactly when `render` is on | The library's `render` gates, `Cargo.toml:28-36` | A1, M1 |
| A helper only gated items use | Compiled exactly when `render` is on, so no dead code in the reduced profile | Rustc `dead_code` | A1, M2 |
| `mod render_deck_example` | Compiled exactly when `render` is on | `Cargo.toml:72-74` | A1 |
| Product source | Unchanged | Test-only diff | A4 |

## Dependency readiness

The backlog declares `**Depends on**: F-X308` (`docs/hld/14-development-backlog.md:9534`). F-X308 is `in-progress` (`docs/sprints/BACKLOG.md:890`), with its local items integrated at e7cc614b, which split `html-import` from `default-template` and added the file's `html-import` gates. This plan relies only on that integrated split. Answered under Q-F328-4: the claim route is the formal F-X308 dependency-prefix checkpoint under `.claude/WORKFLOW.md:38-50`, written once by the INT and cited by both the F-X325 and the F-X328 claims. Answered under Q-F328-3: F-X325 is `pending` and this plan edits its gate lines, so the INT sequences the F-X328 claim after F-X325 integrates, with no new formal edge.

Re-pin at the claim Base by content: the binary still fails in this profile, the library still gates the APIs named in Problem on `render`, and `render_deck.rs` still requires `render`. Then re-derive the gated set with the probes.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `cargo test -p rpptx --no-default-features --features default-template --test integration --no-run`, and `cargo clippy` of the same target with `-D warnings` | Predecessor 229 errors. Fixed 0 errors and 0 warnings, clippy exit 0 | The reduced profile | Build and lint | `/verify --full` step 2 and the CI `clippy` job |
| A2 | The same `cargo test` with `RUST_MIN_STACK=8388608`, the corpus and `uv` on PATH, then `-- --list` in the reduced and default profiles | 326 passed, 0 failed, 16 ignored. Without `uv` 324 passed and the two oracle tests fail. The reduced list equals the default list minus exactly the tests whose attributes require `render` or `html-import`: 458 minus 116 is 342, with nothing missing and nothing extra (`f328_list_check.py`). Every added attribute is attributed by `f328_attribution.py` to an error round, a dead-code warning or a `use` split, none unattributed | The reduced profile | Run, list check and attribution check | `/verify --full` step 7 and the CI `no-default-features` job, with the pinned uv 0.10.2 |
| A3 | `cargo test -p rpptx --test integration -- --list`, the same with `--all-features`, then the default run | Lists identical on both sources, 458 and 472 tests. Default run 433 passed, 0 failed, 25 ignored | Default and all-features | List comparison and run | Workspace suite in `/verify --full` |
| A4 | Controls on the fixed source | `cargo clippy -p rpptx --all-features --test integration -- -D warnings` exit 0, `rustfmt --edition 2024 --check` exit 0, no file outside the test file and the gate changes | Lint, format | `proto-checks.log` | `/verify --full` |
| A5 | Policy over `verify.md` and `ci.yml` | `test_default_template_presentation_suite_runs` fails on F-X325 revision 3's gate files with "'RUST_MIN_STACK=8388608 cargo test -p rpptx --no-default-features --features default-template --test integration' not found", and on revision 1's CI job without uv with "0 != 1" (`r2-policy-base.log`). It passes on the fixed files, rejecting all thirteen mutations and, through F-X325's helper, `ci-third-lint-if-false` (`r2-mutations.log`). `test_agent_facing_repository_claims_resolve_against_the_workspace` fails with "['oxml-layout', 'rpptx'] != ['oxml-layout']" until its expectation moves. The whole policy suite ran 253 tests, OK, 2 skipped (`r2-policy-suite.log`) | The gate | `python3 -m unittest scripts.test_sprint_workflow` in a git worktree | `/verify --full` step 6 |
| A6 | Adapter and prose | `sync_agent_skills.py --check` "26 skills in sync" after regeneration, only the `Source SHA-256` line changed. `prose_check.py .claude/commands/verify.md` 0 violations | Codex adapters, voice rules | Command run | `/verify --full` step 6 |

Semantic predecessor RED: A1 (the 229 errors) and A5. A2 has no predecessor observation because the binary does not build. A3, A4 and A6 are controls.

Backlog promises: render-only test code gated to the features it needs (Approach, A1, M1, M2), the profile compiles and passes (A1, A2), the profile is added to the gate (A5), test-only with no product source change (A4), harness unchanged (Hash harness). Independent review and its own labelled commit come from the intake paragraph under the heading "F-X320, F-X328 and F-X329 intake" in `docs/sprints/CURRENT_SPRINT.md` (line 351 at d4bf89dd, re-pinned by heading at claim) (checklist).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Reduced profile, a gated test ungated | Build fails | M1, the gate removed from `issue431_smartart_frame_is_contextless_and_names_its_cause_once`, observed 2 errors, E0599 `fit_report` and E0425 `add_smartart_theme` (`mutants.log`) |
| T2 | Reduced profile, a dead helper ungated | Lint fails, the run still builds | M2, the gate removed from `decoded_gif_frames`, observed `function decoded_gif_frames is never used`, clippy exit 101, 342 tests still listed. Only the lint in A1 rejects it |
| T3 | Reduced profile, everything gated, or one template-only test gated | Builds and passes, but runs too little | M3, `#![cfg(feature = "render")]` at the top of the file, observed clippy exit 0 and `cargo test` exit 0 with 0 tests. A2's list check rejects it (expected 342, actual 0). M4, `#[cfg(feature = "render")]` added to `issue435_shared_opc_refusal_reaches_presentation_and_stored_file_validation`, which needs no render. A2's attribution check rejects it as unattributed. Both checks run at implementation and at review. After landing no gate counts tests, so a later over-broad gate is a review finding |
| T4 | Default and all-features | Identical test lists and outcomes | A gate that drops a test where `render` is on, for example `not(feature = "render")` |
| T5 | Reduced profile, corpus, stack and uv | The corpus test passes with the corpus, the run aborts without the stack, and the two oracle tests fail without uv | A CI job without the fetch, the stack, the uv step, the uv pin or the uv cache, rejected by `ci-no-corpus`, `ci-default-stack`, `ci-no-uv`, `ci-unpinned-uv` and `ci-no-uv-cache` |
| T6 | Gate files | Policy fails without the step, with a commented step, `\|\| true`, `continue-on-error`, or a step-level `if:` on the suite, fetch, uv or third lint step | The thirteen mutations in A5 and `ci-third-lint-if-false`. Revision 1's helper accepted `ci-suite-if-false` and `ci-fetch-if-false` |

Omitted axes: `system-fonts` is off in this profile and on in the default profile, and both runs pass. `html-import` alone already implies `default-template`, and its 12 tests are already gated. Profiles without `default-template` are not in the backlog row.

## Rejected alternatives

- `#![cfg_attr(not(feature = "render"), allow(dead_code, unused_imports))]` with only the 98 failing items gated. It hides 121 dead helpers in the reduced build and is the blanket allow F-X325 refused.
- `#![cfg(feature = "render")]` on the whole file, or `[[test]] name = "integration"` with `required-features = ["render"]` in the manifest. The profile then compiles and runs nothing (M3), which is not "compiles and passes".
- Statement-level `cfg` inside test bodies. See "Why item level".
- A second integration binary for render tests. CLAUDE.md asks for modules in the existing entrypoint, a new file needs asking first, and it adds a link.
- Running the profile in the CI `test` job. Its steps are pinned by the oracle environment contract, and the `no-default-features` job is the existing home for reduced-feature runs.
- Only `cargo test` in the gate, without the lint. A dead helper would only warn (M2).

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor, own `CARGO_TARGET_DIR`: `cargo test --locked -p rpptx --no-default-features --features default-template --test integration --no-run`. Then the claim Base with only the new policy test added, `python3 -m unittest scripts.test_sprint_workflow.SprintWorkflowTests.test_default_template_presentation_suite_runs` | A1 RED with the error count recorded, A5 RED |
| local scoped | regression | Derive the gated set with the probes, then on the fixed source: `--no-run` and `cargo clippy ... --test integration -- -D warnings` in the reduced profile, then `RUST_MIN_STACK=8388608 RDOCX_PPTX_CORPUS_DIR=<canonical corpus/pptx> cargo test --locked -p rpptx --no-default-features --features default-template --test integration` with `uv` on PATH. Worker worktrees lack the gitignored corpus, so point the variable at the canonical tree's copy, read only. Record the local uv version, and run once with PATH reduced to the toolchain and the system directories to keep the uv RED | A1, A2 GREEN, and the uv RED |
| local scoped | regression | `python3 DESIGN/probes/f328_list_check.py crates/rpptx/tests/integration.rs <default list> <reduced list>` and `python3 DESIGN/probes/f328_attribution.py <diff> <last error-free build JSON> <iter*-gated.txt>`, on the claim Base's own derivation logs | A2 list equality and full attribution |
| local scoped | regression | `-- --list` in the default and all-features profiles on the predecessor and the fixed source, then the default run with the corpus | A3 |
| local scoped | regression | Mutants on the fixed source, each with its sha256 and a verified restore: M1 ungate one gated test, M2 ungate one gated dead helper, M3 add `#![cfg(feature = "render")]`, M4 gate one template-only test | M1 build RED, M2 lint RED only, M3 RED in A2's list check only, M4 RED in A2's attribution check only. All four observed on the design prototype |
| local scoped | regression | `python3 -m unittest scripts.test_sprint_workflow` in a git worktree, after regenerating the adapter | A5, A6 |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rpptx --all-targets --all-features -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`, whose steps 2 and 7 now include the profile, and the CI `clippy` and `no-default-features` jobs | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/15-build-and-toolchain.md`, "CI job matrix", "A dedicated no-default-features job" (lines 1038-1039) becomes "**A dedicated no-default-features job.** It runs `cargo test -p oxml-layout --no-default-features`, which exercises the font-isolation path used by WASM. It then sets up the pinned uv 0.10.2, fetches the pinned presentation corpus and runs the `rpptx` integration suite with only `default-template`, with the 8 MiB Rust test-thread stack and an isolated uv cache, so render-only test code stays gated to `render`."
- `docs/hld/15-build-and-toolchain.md`, "Feature flags": the paragraph F-X325 adds gains the sentence "The clippy job also lints the `rpptx` integration test binary with only `default-template`, so a test helper that only `render` code uses cannot stay ungated."
- `docs/hld/12-testing-strategy.md`, "What CI runs": the `no-default-features` row (line 4509) becomes "`cargo test -p oxml-layout --no-default-features`, then set up uv 0.10.2, fetch the pinned presentation corpus and run `cargo test -p rpptx --no-default-features --features default-template --test integration` with an isolated uv cache and an 8 MiB Rust test-thread stack". The `clippy` row, as F-X325 leaves it, gains "and `cargo clippy -p rpptx --no-default-features --features default-template --test integration -- -D warnings`".
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- No row of `.claude/skills/risk-routing.md` is triggered. No product source, feature, default, dependency, public item, crate edge or binding changes. No file is added.
- The gate edit carries its own checks: the regenerated adapter, prose over `verify.md`, the new policy test and the two existing policy expectations it moves (A5, A6).
- Cost: the CI `no-default-features` job gains a uv setup, a corpus fetch and an `rpptx` test build. The third lint adds an integration-binary check under `--fast` and `--scoped` when `rpptx` or `rpptx-cli` changed, accepted under Q-F328-2. If that ever brings `/verify --scoped` near WORKFLOW.md's 10-minute escalation trigger, the condition narrows to changes under `crates/rpptx/`, and the lint is not dropped.

## Hash harness

Unchanged. The diff is confined to `crates/rpptx/tests/integration.rs` and the gate files, which the harness does not build.

## Implementation checklist

- [x] F-X325 integrated. Cite the one F-X308 dependency-prefix checkpoint the INT writes for both claims. Re-pin the claim Base by content
- [x] Predecessor RED for A1 and A5, own target
- [x] Re-derive the gated set with the probes. Split the mixed `use` lists by hand
- [x] Gate: step 7, the third step 2 lint, the CI `no-default-features` uv, corpus and suite steps and the `clippy` step, the new policy test, the two moved expectations, the extended lint tuple, the regenerated adapter
- [x] GREEN for A1 to A6, including the list and attribution checks, then M1 to M4 with sha256 and restore
- [x] HLD 15 and HLD 12 edits
- [x] Independent `/microscope` review
- [x] One labelled commit `F-X328, compile the rpptx integration tests with only the default template feature`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promise has an entry point and an A-ID: the profile compiles (A1), runs and passes (A2), the default profiles are unchanged (A3), no product file changes (A4), and the profile is in the gate (A5, A6). Every gated item is one the reduced build cannot compile or leaves dead, by construction of the derivation, and A2's attribution check proves it item by item. Each kind has a mutant: a gated test (M1), a dead helper (M2), whole-file over-gating (M3) and single-test over-gating (M4). The one gap after landing, an over-broad gate that no gate counts, is stated in T3. The corpus, stack and uv needs of the profile are observed, not assumed, and the CI job provisions all three with the same pins as the workspace suite. No public item, XML placement, numeric conversion, cache or performance budget is involved.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F328-1 | F-X328 A2, A5, the gate | Where the profile runs | Answered: `/verify` step 7 under `--full` and the CI `no-default-features` job, with the corpus fetch, the 8 MiB stack and D1's pinned uv. Never under `--fast` or `--scoped`, which keep complete suites for the final union. Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F328-2 | F-X328 A1, A5, F-X325's gate | Whether the profile is also linted in F-X325's gate | Answered: yes, under F-X325's existing condition. If its cost ever nears WORKFLOW.md's 10-minute `--scoped` escalation trigger, narrow the condition to changes under `crates/rpptx/` rather than drop the lint. Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F328-3 | F-X328, F-X325 | Landing order | Answered: sequenced after F-X325 by the INT, with no new formal edge. The checklist item "F-X325 integrated" is the operational check. Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F328-4 | F-X328 claim | F-X308 readiness | Answered: the formal F-X308 dependency-prefix checkpoint under `.claude/WORKFLOW.md:38-50`, written once by the INT and cited by both the F-X325 and the F-X328 claims. Blocks the claim, not design approval. Reviewer ruling, adopted by the INT on 2026-11-13 |

## INT approval, 2026-11-13

The claude INT approves the current revision (sha256 bbc94dc7) after 2 independent design contract passes, the last with 0 defects, 0 smells and 3 nitpicks (`.claude/reviews/F-X328-design-contract-pass-2.md`). The pass 2 nitpicks are for the implementer: the `f328_list_check.py` docstring must not claim it catches over-gating like M4, which the attribution check owns, the attribution check runs on the first error-free build JSON before the warning rounds, and the mutation log records the `ci-default-stack` row. F-X328 is claimed after F-X325 and F-X326 integrate, citing the same F-X308 checkpoint.

## INT clarification, structural CI policy assertion, 2026-11-13

Under the F-X325 clarification of the same date, the CI policy assertion pins the `clippy` job's exact operative step tuple and job keys instead of searching for lines. F-X328 extends that expected tuple with its third lint, and pins the `no-default-features` job's step tuple and job keys the same way, so its uv setup, corpus fetch, stack setting and suite step cannot be neutralised by continuation lines, step keys or job-level `env` and `defaults`.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f328-impl-1`, and the worker ticked them in its behaviour commit. The predecessor failed with 229 errors and the fix runs 327 tests with the default and all-features lists unchanged, the list and attribution checks pass, M1 to M4 behaved as planned, and the policy extends the F-X325 structural assertion with 39 named mutations. Independent microscope pass 1 ended at 0 defects and 0 smells and re-derived the 219 gated items independently. Its nitpicks are AS_BUILT notes, and the inherited quoted-scalar residual stays with F-X332.

## Local provider checkpoint, 2026-11-13

The claude INT records the scoped local gate as passed at integration, as the provider for F-X332, which extends the same policy assertion region. It actually passed predecessor RED and fixed GREEN, the list and attribution checks, mutants M1 to M4, 39 named policy mutations, the full policy suite, the agent adapters, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope pass 1 at 0 defects and 0 smells. The source is integrated at `7f8db145`, the squash of the reviewed worker head `7d001811`. The CI clippy and no-default-features jobs with uv 0.10.2 and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
