# F-X325, all default aspects, pass 3

**Reviewed**: the uncommitted working tree of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x325-claude`,
branch `work/f-x325-claude`, claim Base 477c34d3. 7 files. `git diff | shasum -a
256` is e504487412d736f6df38ee03edcdf1aa6892b76f513fac48aa4f7d37b9678177, equal to
custody `logs/f325-impl-r3.diff`. Outside `scripts/test_sprint_workflow.py` the
diff is byte-equal to passes 1 and 2. The policy file now adds 373 lines at
`:9430-9802`. Contract: `.claude/plans/F-X325-design.md` revision 3, plus the
INT clarification at c0c6197d (plan `:296-298` on canonical 68ccbe50, unchanged
since).

**Verdict**: 0 defects, 0 smells, 3 nitpicks

## How this pass ran

- Own export `git archive 477c34d3` plus the r3 diff, at
  `/private/tmp/s961-f325-mic3-export`, every edited file `cmp`-equal to the
  worker, with a throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14 shows what a YAML loader sees. All
  scratch was removed afterwards.
- 27 inputs were run through `assert_reduced_presentation_profiles_are_linted`
  and PyYAML. They are every pass 2 input, ASCII control characters, job-value
  continuation lines, top-level key variants, and five legitimate edits. The
  inputs the helper accepted were also run through the whole policy suite.

## Pass 2 closure

- **D1, closed.** `F325_CLIPPY_JOB_LINES` (`:9436-9442`) pins the job lines with
  their values (`:9559-9569`). `if: ${{ false && !(...) }}` is rejected with
  "F-X325 clippy job lines", and the named mutation exists.
- **S1, closed.** The parser strips only ASCII spaces (`:9480`, `:9481`,
  `:9487`, `:9490`). The clippy block must be ASCII (`:9553-9558`). Trailing U+00A0 on
  the CLI step and on the workspace step, and trailing U+3000, are all rejected
  with "F-X325 clippy ascii". The protection no longer depends on a mutation
  anchor.
- **N1, closed.** Pinning the top-level keys (`:9434`, `:9455-9465`,
  `:9542-9547`) and the `env` entry (`:9435`, `:9548-9552`) rejects:
  - the escaped `"\x52USTFLAGS"` env key
  - `defaults` with an escaped `shell`
  - an escaped `"\x64efaults"` top-level key
  - the `env: *alias` form, and an anchor on `env:` itself
  - a quoted `"env"`, a duplicate `env`, and the `---` and `...` document markers
- **N2, routed.** It is now F-X332, outside this story, as instructed.

## Defects

None.

## Smells

None.

## Nitpicks

- **N1. The ASCII rule runs after `splitlines()`, so line-break-class characters
  never reach it.** `scripts/test_sprint_workflow.py:1560` and `:9553-9558`.
  - `yaml_block` splits with `str.splitlines()` and rejoins with `\n`. So U+0085,
    U+2028, U+2029 and the ASCII controls U+000B, U+000C and U+001C to U+001E
    become line breaks before the ASCII check sees the block.
  - `- run: cargo clippy -p rpptx-cli -- -D warnings<U+2028># || echo skipped`
    is accepted. The helper reads the tail as a comment line.
  - This is not a demonstrated bypass. PyYAML, a YAML 1.1 loader in the libyaml
    family, also treats U+2028 as a break, so the tail is a comment there too,
    and it refuses U+000B, U+000C, U+001C and U+001D outright. The two would
    disagree only under a loader that keeps U+2028 as content, as YAML 1.2
    specifies. I did not verify which kind GitHub uses.
  - At the suite level this input fails today, but only incidentally. Eight
    tests fail, including this one, because the CLI step's mutation anchor no
    longer matches.
  - Running the character check on the raw `ci.yml` text would make the stated
    rule exact. That means refusing any character that is not printable ASCII,
    `\n` or `\r`.
- **N2. Lines indented 6 or more between the job header and `steps:` are not
  checked.** `scripts/test_sprint_workflow.py:9559-9569`.
  - The job-lines check keeps only lines indented less than 6. The step parser
    starts after `    steps:`.
  - A continuation line `      && false` under the pinned `if:` line is
    accepted, and PyYAML folds it into
    `if: "${{ !(...) }} && false"`. The same applies to
    `name: Clippy` plus `      reduced`. With the `if:` continuation in
    `ci.yml`, the whole policy suite ran 252 tests, OK, 2 skipped.
  - As I understand GitHub's evaluation, a value with text outside `${{ }}` is
    interpolated into a non-empty string, which is truthy. So this cannot skip
    the job. I did not verify that against GitHub.
  - Requiring exactly the four pinned operative lines between `  clippy:` and
    `    steps:` would remove the question.
- **N3. The contract record lags the implementation.**
  `.claude/plans/F-X325-design.md:298` on canonical.
  - The clarification records step-tuple pinning, job key names and refusal of
    workflow-level `env` RUSTFLAGS and `defaults` shell.
  - The test now also pins the job line values, the ASCII-only clippy block, the
    exact top-level key list and order, and the exact `env` entry.
  - Every future workflow-level edit meets these rules, and F-X328 extends the
    same structure. They should be recorded before completion, so the INT
    approves the stricter policy explicitly rather than inheriting it from the
    test.

## Strictness judgement, pinning every top-level key

Acceptable, and I recommend keeping it.
- **Why the pin is needed.** Pass 2 showed that a key or value denylist loses to
  YAML escapes and aliases. An exact key list is the only text-level form I
  found that closes them without a YAML library, and the policy Python has none.
- **The cost.** These legitimate edits are refused, each with a labelled message
  ("F-X325 workflow keys" or "F-X325 workflow env") and a tuple diff that names
  the offending key:
  - a top-level `concurrency:`
  - a `run-name:`
  - a new workflow `env` variable such as `CARGO_INCREMENTAL: 0`
  - a trailing comment on the `env` line, which the step parser would tolerate
  - reordering the top-level keys
- **Why the cost is low.** Top-level workflow keys change rarely. The repository
  has no Dependabot configuration that would touch them. Every refusal forces a
  deliberate edit of `F325_WORKFLOW_KEYS` or `F325_WORKFLOW_ENV` in the same
  diff, where review sees it.
- **Optional.** A set comparison instead of an ordered tuple would allow harmless
  reordering. It is not required.

## Not found

- **Pass 2 residuals, rechecked.**
  - **Tab after a value**: rejected by the step parser. PyYAML refuses it too.
  - **CRLF for the whole file**: accepted, correctly.
  - **A duplicate quoted `"clippy":` job inside `jobs`**: still accepted by the
    helper, and PyYAML lets it replace the job. GitHub refuses duplicate keys
    ("is already defined") as far as I know. I did not verify that. If GitHub
    accepted duplicate keys, this would need a job-name uniqueness check over
    the `jobs` entry.
- **Mutation coverage.** Each of the mutations must raise with its own label
  (`:9632-9801`), and the controls must pass (`:9607-9624`). The focused test
  passes, and the whole policy suite on the unmodified r3 tree ran 252 tests,
  OK, 2 skipped.
- **Adapter, HLD, product source.** All unchanged since pass 1.
  `sync_agent_skills.py --check` reports 26 skills in sync, and `prose_check.py`
  reports 0 violations in the worker. The profile matrix P1 to P21, the wasm32
  check and mutants M1 to M5 from pass 1 stand, because `lib.rs` is byte-equal
  (sha256 6a24ffc7).
- **correctness, contract, tests, structure.** Nothing beyond the nitpicks. The
  new helpers are test-local, with F-X328 as their declared second consumer.
- **panics, ooxml.** Not applicable.
