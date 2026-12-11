# F-X328, microscope, pass 1

**Reviewed**: the uncommitted worker diff on `work/f-x328-claude` at
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x328-claude`,
claim Base `5102f756`. It has 7 files, 677 added and 40 removed lines. The
`git diff` sha256 is `ebc7786ff76e1c73751fcc0fbdc5971d53ae85aef78334a90a061b92b32269a0`,
which equals custody `logs/f328-impl.diff`. The test-file diff sha256
`51e07070` equals custody `logs/f328-impl-test.diff`. The worker's
`integration.rs` is `8e43610c`, the hash the writer's mutants log records as fixed.

**Contract read**: `.claude/plans/F-X328-design.md` revision 2, approved at
`37aeb218`, with its INT clarification on the structural CI policy, and the
F-X325 plan's two structural clarifications (`c0c6197d`, `7b318d85`).

**Verdict**: 0 defects, 0 smells, 5 nitpicks

## How this pass ran

I made a `git archive 5102f756` export and applied the custody diff to it, at
`/private/tmp/s961-f328-mic1-export`. Its four gate and test files are
byte-identical to the worker's. A second plain Base export is at
`/private/tmp/s961-f328-mic1-base`. Each build tree had its own target dir
under `/private/tmp/s961-f328-mic1-*`, with toolchain 1.97.1, `--locked
--offline`. A first Base list run that shared the fixed tree's target reused
the fixed binary in 0.09 s. I discarded it and reran the Base on its own
target. The policy runs used a throwaway `git init` copy, with the pinned
Python 3.12.13.

## Defects

None.

## Smells

None.

## Nitpicks

- `.claude/plans/F-X328-design.md:192` says `system-fonts` is off in the
  reduced profile. The test binary has it on.
  `crates/rpptx/Cargo.toml:70` (dev-dependency `rpptx-render` with
  `system-fonts`) and `:67` (`oxml-layout` with its defaults) unify
  `oxml-layout/system-fonts` and `fontdb/fontconfig` into it (`cargo tree -e
  features -i fontdb`). No code or HLD text depends on the claim. It also keeps
  `verify.md` step 7's "the only thing that exercises system font discovery
  being off" true for `oxml-layout`.
- `crates/rpptx/tests/integration.rs:9541-9544` moves `MediaDiagnostic` into
  the gated `use`, although `crates/rpptx/src/lib.rs:817-818` does not gate it
  on `render`. The move is correct as a dead-import split. Its only top-level
  import user, `unsupported_codecs_keep_the_poster_without_attempting_to_decode_the_payload`
  (`integration.rs:25388`), also calls `render_media_timeline_deterministic`
  and is gated anyway. The plan's "render-only names" is loose wording for
  this one name.
- `scripts/test_sprint_workflow.py:9550` applies the inherited
  `working-directory: crates/rpptx` allowance to the new job as well. Probed:
  on the suite step it is accepted and neutral, because cargo resolves the
  workspace and the test runs from the package directory either way. On the
  fetch step it is accepted, and the step then fails loudly because
  `crates/rpptx/scripts` does not exist. Neither case skips anything, but no
  F-X328 control names it.
- `scripts/test_sprint_workflow.py:10281-10303`, the third-lint mutations
  report under F-X325 labels (`F-X325 verify step 2 command`, `F-X325 clippy
  steps`), and `:9460-9461` pins the new job's `if:` line through
  `F325_CLIPPY_JOB_LINES[0]`. Both are correct, because the shared tuple and
  the shared owner-compatibility exclusion are intended. They read as F-X325
  rules to a later editor.
- `docs/hld/15-build-and-toolchain.md:383-385` names only the clippy job for
  the integration-binary lint, while `verify.md` step 2 also runs it. The
  sentence before it already says "`/verify` and the CI clippy job", and the
  wording is the plan's.

## Rulings on the writer's deviations

- **Counts one higher.** Accepted. My Base lists are 459 default and 473
  all-features, and the fixed lists equal them line for line. The extra test,
  F-X326's `issue435_fixture_directories_are_removed_pass_or_fail`, is in the
  reduced list. The plan anticipated re-derivation on a Base that includes
  F-X326 (plan "Interaction with F-X325 and F-X326").
- **Policy refactor.** Accepted. F-X325's protections are unchanged. I wrapped
  `assert_reduced_presentation_profiles_are_linted` and ran F-X325's own test
  on the Base and on the fixed tree. Both trees made 52 calls (baseline, 4
  controls, 47 mutations), 47 were rejected, and every call raised the same
  label sequence in both trees (`clippy steps` 26, `clippy job lines` 5,
  `clippy ascii` 4, `workflow keys` 3, `verify step 2 clause` 3, `workflow env`
  2, `workflow jobs` 2, `clippy block` 1, `verify step 2 command` 1). The
  F-X325 test body is untouched by the diff. The extracted
  `assert_f325_workflow_shape` keeps the check order and messages, and
  `f325_job_steps` only threads the label. The third lint enters
  `F325_CLIPPY_STEPS` through the comprehension at class creation, so
  F-X325's exact step-tuple rule, `if:` refusal included, covers it. The
  third-lint mutations check this, as does my fixed-verify plus Base-ci run,
  which fails with `F-X325 clippy steps`. The refactor follows the INT
  clarification that F-X328 pins its job "the same way".
- **Extra `Run once under --full.` check.** Accepted. It makes the assertion
  stricter, and `verify-full-removed` rejects removing it.
- **Wording.** Accepted. The HLD 12 `no-default-features` row is the plan's
  text verbatim. The `clippy` row turns "A and B" into "A, B and C" instead of
  appending "and C", which reads better. The `verify.md` step 2 reflow keeps
  the policy's whitespace-normalized match, and `verify-third-lint-removed`
  rejects a broken third command.

## Focus 1, gating

- **Independent re-derivation** (`rederive.py`, my own tool, not the writer's
  probes). Starting from the fixed source, I removed all 219 non-`use` added
  gates and kept the two split `use` gates. I then gated the top-level item
  holding each error's primary span until `cargo check` was clean (rounds of
  339, 20, 6 and 0 errors, gating 98, 10 and 2 items). After that I gated each
  item named by a `dead_code` warning (109 in one round, then 0 warnings).
  This gives 219 items, the same set as the worker's, with nothing extra and
  nothing missing. Every gated test therefore fails to compile without `render`,
  directly or through a gated render helper, and every other gated item is
  dead. The closure rules out the circular case the writer's attribution
  could miss, where a template-only test and a template-only helper are each
  justified only by the other's gate.
- **Writer's checks, rerun.** `f328_list_check.py` on my lists: default 459,
  expected 343, actual 343, nothing missing or unexpected. The 5 "gated names
  absent from the default list" are older `m21_*` tests gated on other
  features. `f328_attribution.py` on custody `f328-impl-test.diff` and
  `iter4.json`: error round 98, dead code 121, use split 2, unattributed 0.
- **Placement** follows the plan's convention: 86 gates directly after
  `#[test]`, 101 above `fn`, 19 above `const`, 12 above `struct`, 2 above
  `use`, 1 above `mod render_deck_example`, and none followed by another
  attribute. The use split moves exactly the planned 9 names, with no name
  lost or added.
- **Builds and runs (fixed).** Reduced `--no-run` exit 0. Reduced clippy
  `-D warnings` exit 0. Reduced run with uv 0.11.19 on PATH, the canonical
  corpus read only and the 8 MiB stack: 327 passed, 0 failed, 16 ignored. Both
  python-pptx oracle tests, the F216 corpus test and
  `added_pictures_carry_a_rectangle_geometry_after_their_transform` ran and
  passed. All-features clippy on the test binary exit 0. rustfmt exit 0. No
  file under `crates/rpptx/src`, `Cargo.toml` or `examples` changed. The
  canonical corpus has no file newer than the run.
- **Base RED.** `could not compile rpptx (test "integration") due to 229
  previous errors`.
- **Not rerun.** The 434-passed default run. With `render` on every added
  attribute is true and the use split is name-for-name, so the default and
  all-features binaries hold the same items. The identical lists confirm
  this. The writer's no-uv, no-corpus and no-stack logs agree with the plan
  (325 passed and 2 oracle failures, F216 failure, stack overflow).

## Focus 2, policy

- The new assertion pins the `no-default-features` job's pre-`steps:` lines,
  its exact step tuple (uv step with its `with:` lines, fetch, the suite
  step's `env:` entries in order, and the command), ASCII-only content, the
  block boundary, and through `assert_f325_workflow_shape` the top-level keys,
  the workflow `env` and unique job names. The 39 named mutations are each
  rejected with their label. They cover the plan's 13 plus
  `ci-third-lint-if-false`. Full policy suite: 253 tests, OK, 2 skipped.
- **Predecessor RED.** With the fixed test code, the Base `verify.md` fails on
  `F-X328 verify step 7 command`, and the fixed `verify.md` with the Base
  `ci.yml` fails on `F-X328 no-default-features steps` and `F-X325 clippy
  steps`.
- **New bypasses tried against the new job** (`f328_bypass.py`,
  `f328_replay.py`). These were refused: job `if:` continuation line,
  unterminated double-quoted step name followed by a job key, a column-0 or
  shallow comment then a job or step key, `if :` spaced, `"if":` quoted,
  continuation `| tee`, `|| true` and `continue-on-error` on the
  `oxml-layout` step, an extra `with:` input, a lone CR then a `--skip`
  continuation, a quoted env key with a smaller stack, a YAML anchor on `run`,
  flow-style `steps: []`, step `timeout-minutes: 0`, job `timeout-minutes` and
  `needs`, a key after a comment at indent 4, U+2028 at line start, U+3000, and
  a tab-indented key. These were accepted and are harmless under YAML: trailing
  comments on the run and env lines, CRLF, and `working-directory:
  crates/rpptx` (third nitpick). None becomes a skipped or neutralised step.
- **Accepted residual, inherited.** F-X325's residual applies to this job as
  it does to `clippy`: a double-quoted scalar opened in the previous job and
  closed in a comment line can swallow the job under a lenient loader, and
  strict YAML 1.2 refuses it. It is already routed to F-X332 by the F-X325
  checklist note. PyYAML is not installed for the pinned Python, so loader
  behaviour was reasoned from YAML 1.2, not executed.
- **CI provisioning matches the oracle's needs.** The oracle runs `uv run
  --with python-pptx==1.0.2 python` (`integration.rs:22470-22478`), and the
  job installs the same pinned `setup-uv` and `UV_CACHE_DIR` as the `test` and
  `msrv` jobs. The `test` job does not set `RDOCX_PPTX_CORPUS_REQUIRED`
  either, so the new job matches it. A missing corpus is still caught by the
  F216 test. `ci-gate` requires the job's result.

## Focus 3, mutants

I reran M1 and M2 on my export and got the writer's exact mutant hashes.
- M1 (`26fd1708`): clippy exit 101, E0599 `fit_report` and E0425
  `add_smartart_theme`, list build exit 101.
- M2 (`1579c4ad`): clippy exit 101, `function decoded_gif_frames is never
  used`, while the test build still lists 343 tests.

Both restored to `8e43610c`. For M3 and M4 I inspected the writer's log and
diffs. M3 passes clippy and test with 0 tests and only the list check rejects
it. M4 passes everything but the attribution check, which reports
`issue435_shared_opc_refusal_reaches_presentation_and_stored_file_validation`
as unattributed. My re-derivation rejects the M4 class independently.

The four mutants discriminate the four ways to get the gating wrong:
under-gating a test, a dead helper, whole-file over-gating and single-test
over-gating. T4's `not(feature = "render")` case has no named mutant, but A3's
identical lists reject it. After landing, M1 and M2 stay gated by CI, while M3
and M4 rely on review, as plan T3 states.

## Focus 4, docs

- `docs/hld/15-build-and-toolchain.md:1046-1051` and
  `docs/hld/12-testing-strategy.md:4520` match the job exactly: uv 0.10.2, the
  corpus fetch, the suite command, the isolated cache and the 8 MiB stack.
- `docs/hld/12-testing-strategy.md:4527` lists the three reduced lints in
  `ci.yml` order.
- `docs/hld/15-build-and-toolchain.md:383-385` is the plan's sentence (fifth
  nitpick).
- No other HLD, README, AGENTS.md, CLAUDE.md or risk-routing statement about
  the no-default-features path became false. The "only system-fonts-off path"
  claims stay true for the reason in the first nitpick.
- `sync_agent_skills.py --check` reports 26 skills in sync.
  `prose_check.py` reports 0 violations.

## Not found

- **correctness:** gate set exact by independent derivation, use split exact.
- **contract:** plan rules, gate text, mutation list, HLD impact and the
  structural clarification all implemented. The deviations are ruled
  accepted above.
- **panics:** test-only attributes and policy code, no new indexing on
  untrusted input. `f325_job_steps` indexes `entries[-1]` as before.
- **ooxml:** not applicable, no XML touched.
- **tests:** predecessor RED and fixed GREEN reproduced, mutants M1 and M2
  reproduced, F-X325's 47 mutations unchanged.
- **structure:** no new trait, generic, wrapper, file or feature. The
  extracted helpers have two callers today.
