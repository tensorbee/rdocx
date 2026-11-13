# F-X308, all aspects, pass 2

**Reviewed**: the uncommitted F-X308 work in worker
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x308-claude`, branch
`work/f-x308-claude`, Base `983d8b4e`. That is 28 tracked files, 1,630
insertions and 269 deletions, plus 32 `crates/oxml-layout/fonts/*.ttf.zlib`
assets. The live `git diff` hashes to `ff95ce8446f8bdf4`, equal to
`F-X308-tracked-r1.diff`. Each asset's git blob id matches the id that
`F-X308-full-binary-r1.patch` (`e6ea59b5`) records for it. Against pass 1,
nine files change and four are new to the diff: `crates/rdocx/src/redaction.rs`,
`crates/rdocx/tests/regression_test.rs`, `crates/rpptx/tests/integration.rs` and
`scripts/test_sprint_workflow.py`. `font.rs`, the manifests other than
`crates/rdocx/Cargo.toml`, and HLD 03 and 08 are byte-identical to pass 1.

**Also read**: canonical commits `f95fa0d8`, which assigns the overlay pieces to
F-X286, and `1d0cd644`, which records the rpptx default-template test-binary
debt, at `.claude/plans/F-X308-design.md:586-594`. RUNS.json now has 103 rows.

**Verdict**: 0 defects, 0 smells, 7 nitpicks

## Pass 1 findings, closure

### D1, closed

- **rdocx regression was real and is fixed.** Base `cargo check -p rdocx --no-default-features --tests` passed (run 120). The pass-1 tree failed (runs 304 to 307), so the rdocx break was new with F-X308. Run 308 is the first clean check, and run 332 runs the whole no-default test suite to green: lib 1146, integration 534, regression 2505, with 13, 6 and 6 ignored.
- **Every new gate guards the API it is gated for.** I checked mechanically that each new `cfg(feature = ...)` in `document.rs`, `lib.rs`, `redaction.rs`, `integration_test.rs` and `regression_test.rs` guards a body that calls an API owned by that feature. Some items use one only through a gated helper: `every_conditional_table_region_matches_word` through `f267_assert_render_matches_oracle`, `fx314_font_matching` through `fx314_pdf_fonts`, and the word-attribute writer test through `fx314_writer_routes`. The rest are helpers used only by gated tests: `integration_test.rs:4240`, `:14136`, and `document.rs:83449`, `:83474`. No test is gated for a feature it does not use.
- **Examples.** The two rendering examples now declare `required-features = ["render"]` (`crates/rdocx/Cargo.toml:60-66`). `cargo check --examples` passes with default features (run 312) and with none (run 313). The hash harness still regenerates its samples under default features, and `hash_harness: 49 entries match` at the final diff (run 341).
- **rpptx.**
  - Every `from_html` caller and the scraper-based `fx218` helpers moved to `html-import`. That covers `integration.rs:193`, `:222`, `:278`, `:963`, `:1206`, `:1838`, `:36936`, `:36985`, `:37035`, `:37108`, `:37141`, `:37203`, `:37229` and `:37319`.
  - In the default-template-only check, Base fails with 230 errors (run 121) and the worker with 229 (run 303). Base has 58 error locations in `integration.rs` and the worker 57. None of the worker's errors mentions an HTML API. So no error is new.
  - The library tests pass with default-template only, 117 when the corpus is supplied (run 338).

### S1, closed

- **The guard and its pins.** `assert_exports` (`.github/workflows/ci.yml:672-700`) reads each ordinary package's generated `.d.ts`. It compares the class-method set with exact lists of 14 for `rdocx_wasm`, including `toPdf`, and 5 for `rpptx_wasm`. The workflow test pins both calls (`scripts/test_sprint_workflow.py:4862-4867`) and the `.zlib` inventory step (`:2519-2531`, mutation leg `:3311-3314`).
- **It actually runs in CI.**
  - It sits in the `wasm` job's "Build and install local WASM packages" step, after `verify_package`.
  - That job is selected by the `wasm` path filter, which includes `crates/**`, `Cargo.toml` and `ci.yml` (`ci.yml:99-105`). So any manifest edit that drops `render` selects it.
  - GitHub runs `shell: bash` with `-e`, so a Node `throw` fails the step.
  - The aggregate gate checks the job's result (`ci.yml:1673`, `:1684`).
- **Evidence.**
  - The extracted CI function passes on the ordinary packages (log 320, `CI_EXPORT_GUARD_OK`).
  - It throws on the reduced package (log 321) and on the M12c `default = []` mutant (log `M12c-...`).
  - M13 and M14 fail the workflow tests (2 and 1 failures).
  - I ran the full `python3 -m unittest scripts.test_sprint_workflow` in the worker: 251 tests, OK with 2 skipped. The worker diff hash was unchanged afterwards.

### S2, closed

`.claude/plans/F-X308-design.md:586-590` records that the bound fact, state API,
counters, Native JSON aggregate and PyO3 diagnostic are owned by the F-X286
private overlay. The same record makes that overlay responsible for the
retention guard ahead of `REGISTRY.get_or_init` and the base initializer, and
for any eager provider the census needs. F-X308 completion marks the pieces
pending, not delivered.

### Pass 1 nitpicks

- **HLD 15.** It now says 32 TTFs, six licence files and four notices (`docs/hld/15-build-and-toolchain.md:449-452`). It states the decode admission without over-claiming (`:1509-1514`) and records the archive size and 767,023-byte headroom (`:1516-1519`).
- **Decoder comment.** It now separates host tests, the reviewed wasm32 probe and the final shipping-build decode (`crates/oxml-layout/src/bundled_fonts.rs:504-508`).
- **Evidence currency.** `cargo fmt --all --check` exits 0 at `ff95ce84`. I ran it, run 330 covers an earlier hash, and the only later edit is `integration.rs`. The oxml-layout fx3 tests pass at final source (run 331, 8 passed). Strict clippy with all targets and all features passes at the final diff (run 342).
- **Carried forward.** The cold-child directory nitpick (`crates/oxml-layout/src/font.rs:4868`) and the M11 equivalent-mutant note are unchanged and remain nitpicks.

### A pass 1 miss, now fixed

`rpptx_is_an_explicit_publication_candidate`
(`crates/rpptx/tests/integration.rs:21949`) pins the rpptx feature lists. On the
pass-1 diff it failed in the default configuration. Run 337 shows it failing
beside the pre-existing `ten_slide` failure. Pass 1's `html` filtered runs
(216, 217) never reached it, and I did not flag it. The r1 diff updates the pin
(`:21960-21964`), and run 339 shows only the pre-existing failure remaining.

## Test counts, default and all-features unchanged

- **Gates.** Every new gate names only `render` or `html-import`, and both are default-on in `rdocx` and `rpptx`. All-features is a superset of default. No `#[test]` line was removed, and six were added, all fx308.
- **rdocx integration, default.** 588 passed and 8 ignored, identical to pass 1 run 218 (run 335).
- **rdocx lib and regression, default.** 1209 passed with 13 ignored, and 2531 passed with 7 ignored. Pass 1 recorded neither binary, so equality there rests on the gate argument above.
- **rpptx integration, default.** Base lists 458 tests (run 122, 457 filtered plus 1). The final diff runs 432 passed, 1 failed and 25 ignored, also 458 (run 339).
- **The one remaining failure is pre-existing.** It is `ten_slide_write_api_deck_validates_and_reopens`, and it fails with the identical left hash `5d4936fc…` at Base (run 122).

## cfg_attr scope

- **Where and what.** `crates/rdocx/tests/integration_test.rs:4-7` and `crates/rdocx/tests/regression_test.rs:7-10` allow `dead_code` and `unused_imports` only under `not(all(feature = "render", feature = "html-import"))`.
- **Effect.** It is inert in the default and all-features builds, which are the builds strict clippy (run 342) and CI lint. It covers two lints and one integration-test crate each, and allows nothing in the library.
- **Precision.** Item-level gating would be more precise, but the writer already gates the larger helpers per item. I accept the scope as no broader than needed.

## INT debt ruling

The plan asks that "Changed Native modules and existing carriers require real
no-default/all-features compilation" (`.claude/plans/F-X308-design.md:506`).
`1d0cd644` applies that to the boundaries F-X308 introduces, and the evidence
backs it on four points:
- rdocx no-default now compiles and passes.
- The rpptx `html-import` gates in the integration binary are in place, and none of the 229 remaining errors involves an HTML API.
- The rpptx libraries compile both with no features (run 016) and with default-template only (run 338).
- The `render` boundary in rpptx predates this story, and Base already failed with 230 errors in that configuration.

The ruling is therefore consistent with the plan and the smallest-diff rule.
See the nitpick on where the debt is logged.

## Nitpicks

- `.claude/plans/F-X308-design.md:594` (canonical): the ruling says the rpptx render-gate debt is "logged as a finding for later planning", but there is no `docs/sprints/BACKLOG.md` row or F-ID. As written, the debt lives only inside a completed story's plan.
- `.claude/plans/F-X286-design.md:569`: the F-X286 amendment still calls the overlay pieces normative "in F308". It has no pointer to the F-X308 record at `F-X308-design.md:586-590` that hands them to the F-X286 overlay, so the owning plan does not show the obligation.
- `scripts/test_sprint_workflow.py:4862`: the workflow test pins the two `assert_exports` calls but not the function body (`.github/workflows/ci.yml:672-694`). An edit that neutered the comparison would keep the pins green.
- `crates/rpptx/src/lib.rs:36811`, `:36900`: the two fx220 corpus tests were skipped in every worker run (337, 338) because their `../../corpus` path is canonical-only. They need a run in the canonical tree at integration.
- `.github/workflows/ci.yml:672`: logs `320-ci-guard-default.log` and `321-ci-guard-reduced-control.log` have no RUNS.json rows and no run header with a diff hash. NOTES says they replaced a harness-bug first attempt. M12c carries its own header, but the ordinary-package pass has none.
- `docs/hld/10-bindings-spec.md:4334`: I could not find the +285-byte `rpptx-wasm` attribution or a declared final-debt list in custody files or tracked docs. The final-debt list would cover the shipping wasm32 decode, wasm-opt 125, runtime export properties and the `rdocx-wasm-core` directory and manifest. If they live only in the writer's report, copy them into custody so completion consumes them.
- `crates/rpptx/tests/integration.rs:14827`: outside this story, `ten_slide_write_api_deck_validates_and_reopens` fails at Base with the same hash. It leaves its temporary candidate behind on failure, and I found no tracking record for it. The INT should log it.

## Not found

- **correctness and contract.** `font.rs` and the decoder, registry and metadata code in `bundled_fonts.rs` are unchanged from pass 1 apart from the comment. The pass-1 analysis stands.
- **panics.** No new runtime panic path. `redaction.rs` narrows a test-only hook to `cfg(all(test, feature = "render"))`.
- **ooxml.** No XML reader or writer changed.
- **structure.** No new trait, generic, module or crate. `[[example]]` entries and CI shell functions follow the existing patterns in their files.
- **tests.** Each pass-1 finding has a discriminating control: rdocx no-default compile and run, M12c, M13 and M14, and the corrected manifest pin.
- **prose.** `python3 scripts/prose_check.py` reports 0 violations on HLD 10, 12 and 15.
- **build discipline.** Nothing was built for this pass. I ran only `cargo fmt --check`, the workflow unit tests and `prose_check`. No `/private/tmp/s961-f308-mic2-*` directory was created, and the worker diff hash is unchanged.
