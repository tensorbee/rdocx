# F-X325, all default aspects, pass 1

**Reviewed**: the uncommitted working tree of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x325-claude`,
branch `work/f-x325-claude`, claim Base 477c34d3. 7 files, 116 insertions and
2 deletions: `crates/rpptx/src/lib.rs` (+2), `.claude/commands/verify.md` (+5),
`.agents/skills/verify/SKILL.md` (1 line), `.github/workflows/ci.yml` (+2),
`scripts/test_sprint_workflow.py` (+99), `docs/hld/15-build-and-toolchain.md`
(+6), `docs/hld/12-testing-strategy.md` (1 line). `git diff | shasum -a 256` in
the worker is cc894d65bb02759471775880f0f1af06de0015b01ed9119295d461120bfec12c,
equal to custody `logs/f325-impl.diff`. Contract: `.claude/plans/F-X325-design.md`
revision 3, approved at a55034b3 (an ancestor of the claim Base). F-X325 is
`in-progress` (`docs/sprints/CURRENT_SPRINT.md:64`).

**Verdict**: 1 defect, 0 smells, 2 nitpicks

## How this pass ran

- Own export: `git archive 477c34d3` plus the custody diff, at
  `/private/tmp/s961-f325-mic1-export`, every edited file `cmp`-equal to the
  worker. Own target `/private/tmp/s961-f325-mic1-target`. Toolchain 1.97.1
  with `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. Policy Python
  cpython 3.12.13. A throwaway `git init` index inside the export served the
  policy suite. Export, target and scratch were removed after the runs.
- The diff also applies cleanly (`git apply --check`) to the current canonical
  head fd236a4d, whose only intervening product edit is F-X326 in
  `crates/rpptx/tests/integration.rs` and an HLD 12 hunk at line 327, far from
  the clippy row.

## Defects

### D1, the CI half accepts a reduced-lint step that no longer lints, fails or runs
`scripts/test_sprint_workflow.py:9449-9458`, `.github/workflows/ci.yml:837-838`,
contract `.claude/plans/F-X325-design.md:151`, `:153`, `:189` and `:223`

The plan's contract row says "No step of the `clippy` job can succeed past a
failure or be skipped by a step-level condition" (plan `:189`), and the
rationale says "Exact `- run:` elements reject a suffix on the new steps"
(plan `:153`). The helper is line-membership, not structural. It requires the
pinned `- run: <command>` line to be present somewhere in the operative lines
(`:9458`), refuses lines whose key starts with the literal `if:` (`:9452`),
refuses the substring `continue-on-error` (`:9449`) and passes step lines
through `assert_no_success_short_circuit`, which only knows `true`, `exit 0`
and `return 0` (`:1808-1821`). It does not pin what follows the pinned line, so
a sibling key or a YAML plain-scalar continuation line changes the effective
step while the pinned line stays verbatim.

Each input below was applied to the fixed `ci.yml` with the fixed
`verify.md`. The helper accepted every one (it rejects all eleven listed
mutations, rerun). PyYAML 6.0.3 shows the effective step GitHub would load, and
cargo on mutant M3 (both gates removed, sha256 dbc0801c, the predecessor
`lib.rs`) shows the effect on the lint.

| Input, inserted after the pinned step line | Effective step | Observed effect on M3 |
|---|---|---|
| continuation `          -A dead_code` under the `rpptx` step | `run: cargo clippy -p rpptx --no-default-features -- -D warnings -A dead_code` | exit 0, no diagnostic |
| continuation `          --cap-lints allow` under the CLI step | `run: ... -- -D warnings --cap-lints allow` | exit 0, no diagnostic |
| continuation `          \|\| echo skipped` under the CLI step | `run: ... -- -D warnings \|\| echo skipped` | `bash -e` exit 0, prints `skipped` |
| continuation `          \| tee /dev/null` under the CLI step | `run: ... -- -D warnings \| tee /dev/null` | GitHub's unspecified shell is `bash -e {0}` without `pipefail`, observed exit 0 |
| `        shell: echo {0}` under the `rpptx` step | `shell: echo {0}` | the custom shell echoes the script path and never runs clippy |
| `        env:` / `          RUSTFLAGS: --cap-lints=allow` under the CLI step | step `env` | `RUSTFLAGS=--cap-lints=allow cargo clippy ... -- -D warnings` exit 0 |
| `        'if': false`, `        "if": false` or `        if : false` under the `rpptx` step | `if: false` in all three | step skipped, job green |
| job-level `    env:` / `      RUSTFLAGS: -A dead_code` above `steps:` | job `env` applies to all three lint steps | as the `RUSTFLAGS` row |
| job-level `    defaults:` / `      run:` / `        shell: echo {0}` above `steps:` | every `run` step echoes | no lint runs |
| `\|\| :` or `\|\| echo skipped` on the workspace step's last folded line (`ci.yml:836`) | `run: cargo clippy --workspace ... -- -D warnings \|\| :` | the workspace lint cannot fail |

The quoted and spaced `if` keys are the invariant of design contract pass 2 D1
failing on a new input. The continuation and sibling-key rows falsify the
"exact element rejects a suffix" premise at plan `:153`. The workspace rows show
the "any step" claim at plan `:153` rests on a token list that misses `:` and
`echo`. Benign controls stay accepted, as they should: `name:` added to a pinned
step, and `working-directory: crates/rpptx`, where `-p rpptx` still resolves
through the workspace.

What closes the class without touching the shared helper's other consumers:
pin structure instead of searching for lines. For example, require each pinned
`- run:` line to be followed in `clippy_lines` by a line that starts with `- `,
or to be the last line, so the new steps are single-key mappings with no
continuation or sibling key. Require the job's direct keys
(`yaml_direct_lines(clippy, 4)`) to be exactly `if`, `name`, `runs-on` and
`steps`, which refuses job-level `env`, `defaults` and `continue-on-error`.
Pin the workspace step's operative lines exactly, followed by `- `. The most
direct form is `assertEqual` on the whole operative step tuple of the `clippy`
job. F-X328's third lint would then extend that tuple, which its draft already
plans to do with `F325_REDUCED_PRESENTATION_LINTS`. Each row above should
become a named `subTest` mutation with its own expected rejection.

## Smells

None.

## Nitpicks

- `.github/workflows/ci.yml:50`, a workflow-level `env: RUSTFLAGS:
  --cap-lints=allow` or a workflow-level `defaults.run.shell` would neutralise
  every clippy step and lies outside the `clippy` block the helper reads. Plan
  `:223` scopes out only the job-level `if:`, as shared by every job. Naming the
  workflow-level `env` and `defaults` in that exclusion would close the contract
  text.
- `scripts/test_sprint_workflow.py:9455-9458`, the short-circuit check runs
  before the exact `- run:` check, so `ci-step-or-true` is decided by the
  short-circuit check, not by the exact element as plan `:153` states
  (observed message `'true' unexpectedly found`). Both still reject it.

## Not found

- **correctness and contract, product.** The two attributes at
  `crates/rpptx/src/lib.rs:23466` and `:23761` match every caller in every
  profile. `git grep` over the worktree finds only `odp.rs:607` (under
  `#[cfg(feature = "default-template")] mod odp`, `lib.rs:154-155`),
  `html.rs:2332` (under `#[cfg(feature = "html-import")] impl Importer<'_>`,
  `html.rs:1910-1911`, and `html-import` enables `default-template`,
  `crates/rpptx/Cargo.toml:25`), the builder call at `lib.rs:23475` and the lib
  test at `:47440-47468`, which already needs `Presentation::new`. No binding,
  WASM or other crate names either helper. The diff is exactly the two lines the
  plan prescribes.
- **Profile matrix, rerun.** Clippy `-- -D warnings` exit 0 with no diagnostic
  on P1 to P12 as the plan defines them, and on P13 `rpptx-cli --all-features`,
  P14 `rpptx-cli --no-default-features --features parallel`, P15
  `digital-signatures`, P16 `agile-encryption`, P17 `default-template,render`,
  P18 `system-fonts` only, P19 `parallel` only, P20 `rpptx-py` and P21 `rdocx`.
  The wasm32 check of `rpptx-wasm` exits 0. P2 and P8 each compiled `rpptx`
  afresh in the logs.
- **Public surface.** `add_unstyled_shape` is `pub(crate)`, the builder is
  private, and neither is re-exported (`lib.rs:153-169`). No public item moves
  in any profile.
- **Mutants M1 to M4, rerun on my export, then restored and `cmp`-verified
  against the worker `lib.rs` (sha256 6a24ffc7).** M1 E0425 on P2 and P8. M2 the
  builder lint on P2 and P8. M3 both lints on P2 and P8, its source byte-equal to
  the predecessor. M4 clean on P2 and P8, E0599 on P3 and on the wasm32 check.
  The set is complete for the attribute space: I added M5, both gates on
  `render`. P2 is clean, P8 fails with both lints, and P3 fails with E0599. That
  is the discriminator showing P8 is not redundant with P2, as plan `:157`
  argues. A `cfg_attr(..., allow(dead_code))` variant is a rejected alternative
  that no gate can see, and the diff does not use it.
- **verify.md.** The sentence sits inside step 2 between "2. **Lint.**"
  (`verify.md:103`) and "3. **Run the affected local tests.**" (`:114`), each
  unique in the file. The anchor holds. A renamed heading raises `IndexError`,
  so the test errors rather than passes. The clause and both commands are
  checked on whitespace-normalised text, so reflowing does not break it.
- **Adapter.** `verify.md` sha256 is ece488fe..., equal to the adapter's
  `Source SHA-256`, the only changed adapter line. `sync_agent_skills.py
  --check` reports 26 skills in sync in the worker and in my export.
- **HLD text.** HLD 15 (`docs/hld/15-build-and-toolchain.md:379-383`) and the
  HLD 12 clippy row (`docs/hld/12-testing-strategy.md:4516`) match the plan's
  HLD impact text verbatim and match `ci.yml:834-838` and the CLI manifest
  (`crates/rpptx-cli/Cargo.toml:45`). No other HLD sentence about the clippy
  gate goes stale.
- **Policy suite.** The focused test passes with eleven of eleven mutations
  rejected, each by the assertion the writer's `f325r3_mutations.py` names. The
  whole `scripts.test_sprint_workflow` suite ran 252 tests, OK, 2 skipped.
- **panics, ooxml.** Not applicable. No runtime code path, XML or numeric
  conversion changes.
- **structure.** No new trait, generic, wrapper, feature, file or module.
- **Hash harness.** Default-feature builds keep both helpers byte-identical,
  and I consumed the writer's `logs/hash-harness.log` (49 entries match)
  without rerunning it. C3 (the helper's own lib test) was consumed from
  `logs/controls.log`, not rerun.
