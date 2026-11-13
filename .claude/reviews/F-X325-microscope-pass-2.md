# F-X325, all default aspects, pass 2

**Reviewed**: the uncommitted working tree of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x325-claude`,
branch `work/f-x325-claude`, claim Base 477c34d3. 7 files. `git diff | shasum -a
256` is 8af678667e09b6488ba517a27ba37f2227b0e73c097a2fa01466bf5daca5e56f, equal to
custody `logs/f325-impl-r2.diff`. Outside `scripts/test_sprint_workflow.py` the
diff is byte-equal to pass 1's. The policy file now adds 311 lines at
`:9430-9740`. Contract: `.claude/plans/F-X325-design.md` revision 3, plus the
section "INT clarification, structural CI policy assertion" recorded at c0c6197d
(plan `:296-298` on canonical).

**Verdict**: 1 defect, 1 smell, 2 nitpicks

## How this pass ran

- Own export `git archive 477c34d3` plus the r2 diff, at
  `/private/tmp/s961-f325-mic2-export`, every edited file `cmp`-equal to the
  worker, with a throwaway `git init` index. Own target
  `/private/tmp/s961-f325-mic2-target`. Toolchain 1.97.1 with `--locked --offline
  --jobs 2`. Policy Python cpython 3.12.13. PyYAML 6.0.3 under the system
  Python 3.14 shows what a YAML loader sees. All scratch was removed afterwards.
- Each attack was run in two ways. First, through
  `assert_reduced_presentation_profiles_are_linted` alone. Second, where the
  helper accepted it, by writing it into the export's `ci.yml` and running the
  whole `scripts.test_sprint_workflow` suite, because the suite is the actual
  gate.

## Pass 1 closure

- **D1, closed.** I reran my pass 1 probe against the new helper. All fifteen
  pass 1 inputs are now rejected: the four continuation lines, `|| :` and
  `|| echo` on the workspace step, step `shell:` and `env:`, the three quoted or
  spaced `if` keys, and job-level `env` and `defaults`. The two benign controls
  are still accepted, a step `name:` and `working-directory: crates/rpptx`. Each
  pass 1 input is also a named mutation in the test with its expected label
  (`scripts/test_sprint_workflow.py:9612-9731`). The writer's
  `ci-workspace-comment-line` mutation is a real extra case, because a `#` line
  inside a `>-` scalar is content.
- **N1, narrowed and retained** as N1 below. Plain workflow-level `env`
  `RUSTFLAGS` and `defaults` `shell` are refused.
- **N2, closed.** The revision 3 helper whose check order it described has been
  replaced.

## Defects

### D1, a job-level `if:` that keeps the owner exclusion text skips the clippy job, and the whole suite passes
`scripts/test_sprint_workflow.py:9542-9551`, `.github/workflows/ci.yml:825`,
contract `.claude/plans/F-X325-design.md:223`

The job-keys check compares key names only. Plan T7 scopes the job-level `if:`
out as "guarded by the existing owner-exclusion assertion". That assertion
(`scripts/test_sprint_workflow.py:3104-3106`) is a substring check that the
exclusion text occurs somewhere in the job block. So the input

```yaml
    if: ${{ false && !(github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true) }}
```

passes both. PyYAML loads it as that `if`, GitHub skips the job, and all three
lint steps are silently skipped. Observed: the whole policy suite ran 252 tests,
OK, 2 skipped, with this `ci.yml`. A skip is quieter than a failure. A failed
job turns the run red, while a skipped job shows grey. This is the same "skipped
by a condition" invariant as design pass 2 D1 and pass 1 D1, failing on a new
input, and the plan's stated guard does not hold. Fix: pin the job's direct
lines with their values, for example `assertEqual(self.yaml_direct_lines(clippy,
4), (...))` with the exact current `if`, `name`, `runs-on` and `steps:` lines.
Add a named mutation `ci-job-if-false-kept-exclusion` that must be RED.

## Smells

### S1, the parser strips Unicode white space that YAML keeps, so a trailing NBSP disables `-D warnings`
`scripts/test_sprint_workflow.py:9471` and `:9478`

`raw.rstrip()` and `line.strip()` use Python's Unicode white-space set. YAML's
white space is only space and tab. Append U+00A0 (NBSP, a common copy-paste
artifact) or U+3000 to a pinned lint line, for example
`- run: cargo clippy -p rpptx-cli -- -D warnings<NBSP>`. The helper accepts it,
and PyYAML loads the run value as `... -D warnings `. Running that command
through `bash -e` on mutant M3 (both gates removed, the predecessor source,
sha256 dbc0801c) gives `warning[E0602]: unknown lint: warnings `, both dead-code
lints as warnings only, and **exit 0**. The control, `-D warnings`, exits 101.

Today the whole suite still fails on this input, but only by accident. All three
lint lines double as mutation anchors (`rpptx_step`, `cli_step`,
`workspace_end`). With an NBSP the anchor no longer matches, so
`assertNotEqual(mutated_ci, ci, name)` fails (`:9604` and `:9733`). A pinned line
that is not an anchor, such as F-X328's planned third lint, would get no such
protection. Fix: strip only ASCII spaces (`rstrip(" ")`, and compute the
indentation the same way), or refuse any non-ASCII character in the `clippy`
block. Then add an NBSP mutation whose anchor is built so that it still applies.

## Nitpicks

- **N1, retained from pass 1.** `scripts/test_sprint_workflow.py:9447-9457` and
  `:9533-9540`. The workflow-level check is a substring denylist.
  - A YAML-escaped key evades it. `"\x52USTFLAGS": --cap-lints=allow` under the
    top-level `env:` loads as `RUSTFLAGS`, and the whole suite stayed green
    (252 tests, OK, 2 skipped). `"\x73hell": echo {0}` under `defaults.run` does
    the same for the shell.
  - An alias form also evades the helper: a top-level `env: *flags` whose anchor
    sits in another job. The suite rejects it today, but only incidentally,
    because the F-X325 mutation anchored on `"\nenv:\n"` no longer applies and
    three unrelated tests fail.
  - These are deliberate encodings, not likely accidents. Pinning the top-level
    `env` entry exactly and requiring `defaults` to be absent would close them.
- **N2, pre-existing, outside the diff.** `.github/workflows/ci.yml:1594` and
  `:1642-1691`, `docs/hld/12-testing-strategy.md:4549-4557`.
  - `ci-gate` reads `CLIPPY_RESULT` only in owner mode, where it must be
    `skipped`. On the ordinary route it checks only the filtered jobs.
  - Ruleset 21823007 requires only the `CI gate` status. I confirmed this with
    `gh api repos/tensorbee/rdocx/rules/branches/main`.
  - So a failing `clippy` job, including F-X325's two new steps, does not block
    a pull request. The CI half of the gate is advisory, and `/verify` is what
    actually enforces the reduced lints.
  - This also applies to `fmt`, `doc`, `no-default-features`,
    `release-regressions` and `package-oxml-layout`. It is worth its own F-ID if
    the INT wants the unfiltered jobs to block merges.

## Not found

- **The constructs the brief names.** I tried each one on the helper and on PyYAML.
  - **Flow-style step** `- {run: ..., continue-on-error: true}`: rejected.
  - **Anchored step** `- &cli run: ...`: rejected.
  - **Merge key** `<<: {continue-on-error: true}` in a step: rejected.
  - **Tag** `run: !!str ...`: rejected.
  - **Tab after the colon**: rejected. PyYAML refuses it too.
  - **`steps: *alias` or a job anchor** `clippy: &c`: rejected, because the
    exact `    steps:` or `  clippy:` line is missing.
  - **CRLF for the whole file**: accepted. That is correct, the content is
    unchanged.
  - **A `...` document-end marker before the job**: accepted by the helper, but
    PyYAML refuses the file, so it is an invalid workflow, not a silent skip.
  - **A second, quoted `"clippy":` job key**: accepted by the helper, and PyYAML
    lets the duplicate replace the job. GitHub's workflow parser refuses
    duplicate keys with "is already defined" as far as I know, but I did not
    verify that against GitHub. If it did accept them, this would be a bypass.
  - **Form feed, then `#`**: accepted by the helper. PyYAML refuses U+000C.
  - **U+2028, then `#`**: accepted, and PyYAML also treats U+2028 as a line
    break and the rest as a comment, so the two agree. A YAML 1.2 loader that
    keeps U+2028 as content would disagree. I did not verify GitHub's loader.
- **Block scalar handling.** Content is kept verbatim. A blank line inside the
  folded scalar, a changed indicator (`>+`, `|`) or a more-indented line all
  change the tuple. A quoted multi-line `name:` cannot hide a key, because the
  parser sees more lines than YAML does, never fewer.
- **Legitimate edits.**
  - Accepted, as they should be: a step `name:` (inline or opening the step),
    `working-directory: crates/rpptx`, a trailing comment on a step line or after
    `run: >-`, CRLF line endings and comment lines between keys.
  - Refused, by design and at the cost of a test edit: action version bumps, a
    job `timeout-minutes`, `permissions` or `env`, a step `id`, and a stricter
    workflow-level `RUSTFLAGS: -D warnings` or `defaults.run.shell: bash`. The
    repository has no Dependabot configuration, so no automated bump trips this.
- **Mutation labels.** Each of the 29 mutations must raise with its own label
  (`:9732-9739`). The four controls must pass (`:9590-9606`). The focused test
  passes, and the whole suite ran 252 tests, OK, 2 skipped, on the unmodified
  r2 tree.
- **Adapter, HLD, product source.** All unchanged since pass 1.
  `sync_agent_skills.py --check` reports 26 skills in sync, and `prose_check.py`
  reports 0 violations in the worker. Pass 1's profile matrix (P1 to P21,
  wasm32) and mutant results M1 to M5 stand, because `lib.rs` is byte-equal
  (sha256 6a24ffc7). I restored the export's `lib.rs` after the NBSP run and
  verified it against the worker.
- **panics, ooxml, structure.** Not applicable, or nothing new. The parser is a
  test-local helper with one consumer today and F-X328 as its declared second.
