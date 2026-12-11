# F-X325, all default aspects, pass 4

**Reviewed**: the uncommitted working tree of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x325-claude`,
branch `work/f-x325-claude`, claim Base 477c34d3. 7 files. `git diff | shasum -a
256` is 7d7ba1cd904749882b646365dcd3850d95e706742f88430a9de4b2f00d590157, equal to
custody `logs/f325-impl-r4.diff`. Only `scripts/test_sprint_workflow.py` changed
since pass 3. Its F-X325 hunk now adds 454 lines from `:9430`. Contract: plan
revision 3 with INT clarifications 1 and 2 (`.claude/plans/F-X325-design.md:296-302`
on canonical 7b318d85).

**Verdict**: 1 defect, 0 smells, 1 nitpick

## How this pass ran

- Own export `git archive 477c34d3` plus the r4 diff, at
  `/private/tmp/s961-f325-mic4-export`, every edited file `cmp`-equal to the
  worker, with a throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14 shows what a YAML loader sees.
  All scratch was removed afterwards.
- Each input ran through `assert_reduced_presentation_profiles_are_linted`.
  The accepted ones also ran through the whole policy suite, with the input
  written into the export's `ci.yml`.

## Pass 3 closure

- **N1, closed.** The character check now runs on a raw slice of `ci.yml`
  (`scripts/test_sprint_workflow.py:9569-9581`). Each of these, placed after
  the CLI lint and followed by `# || echo skipped`, is rejected with "F-X325
  clippy ascii": U+2028, U+2029, U+0085, U+000B, U+000C, U+001C and U+001E.
- **U+2028 variants of the slice end and header, all rejected with "clippy
  ascii".**
  - U+2028 after the two leading spaces of a step line.
  - A line opening with U+2028 just before `  fmt:`.
  - `  clippy:` ending in U+2028 instead of `\n`. The header regex finds no
    match, and `assertIsNotNone` fails.
  - The end pattern `\n {0,2}[!"$-~]` cannot end on a non-ASCII, tab or `#`
    first character. Any such line stays in the slice and fails the character
    check.
  - A bare `\r` before `  fmt:` is accepted. That is harmless, because PyYAML
    loads the same job.
- **N2, closed.** A continuation line `      && false` under the clippy `if:` and
  `      reduced` under `name: Clippy` are both rejected with "F-X325 clippy
  job lines" (`:9584-9597`).
- **N3, closed.** INT clarification 2 at 7b318d85 records the job line values,
  the raw ASCII rule, the top-level key and `env` pins, and job-name
  uniqueness (plan `:300-302`).
- **The pass 3 unverified point, closed.** A quoted `"clippy":` and a second
  plain `clippy:` job are both rejected with "F-X325 workflow jobs"
  (`:9553-9568`).

## Defects

### D1, a comment line indented 0 to 2 spaces ends `yaml_block` early, so later clippy job content is unchecked
`scripts/test_sprint_workflow.py:1564-1570` (shared `yaml_block`), consumed at
`:9582`. Contract: plan `:298` and `:302`.

`yaml_block` ends the block at the first non-blank line indented 2 or fewer
spaces, with no exception for comments. YAML ignores comment lines at any
indentation. The F-X325 assertion takes its job lines and step tuple from
`yaml_block`, so anything after such a comment inside the clippy job is never
checked. The new raw slice does not end at a `#` line, so it runs on past the
comment. It only checks characters, though, not structure.

Each input below goes immediately after the CLI lint step line. All of them are
valid YAML under PyYAML, which shows the effect.

| Input | PyYAML effect | Helper | Whole suite |
|---|---|---|---|
| `  # note` then `        if: false` | the CLI lint step gets `if: false` | accepted | 252 tests, OK, 2 skipped |
| ` # note` then `    env:` / `      RUSTFLAGS: --cap-lints=allow` | job `env` caps every lint | accepted | 252 tests, OK, 2 skipped |
| `  # note` then `    continue-on-error: true` | job `continue-on-error: true` | accepted | not run |
| `# note` (column 0) then `    continue-on-error: true` | job `continue-on-error: true` | accepted | 7 unrelated tests fail incidentally |

This is the invariant of pass 1 D1 and pass 2 D1, a lint step skipped or a lint
capped, failing on a new input. Clarification 2 says the assertion "requires
exactly those lines there", meaning before `steps:`, and pins the step tuple.
Both hold only up to the first shallow comment.

A related input, accepted by the helper and by PyYAML but not by a strict
YAML 1.2 reading: a step `name: "x` whose closing quote sits on a line indented
one space (` y"`), followed by `    continue-on-error: true`. Both the raw slice
and `yaml_block` end at ` y"`, and PyYAML continues the job. The
`name: \S.*` exemption (`:9516`) admits the unterminated quote.

Fix, local to F-X325 so the 135 other `yaml_block` callers are untouched:
- Take the job lines and steps from the raw slice instead of `yaml_block`. The
  slice already ends only at a non-comment line indented 2 or fewer spaces.
  Alternatively, assert that the slice's non-comment lines equal `yaml_block`'s.
- Narrow the step `name:` exemption to a plain scalar, for example
  `name: [A-Za-z0-9][\w .,()/-]*`.
- Add the four rows above and the quoted-name case as named mutations.

## Smells

None.

## Nitpicks

- `scripts/test_sprint_workflow.py:1564-1570`, the same early end affects every
  other `yaml_block`-based CI policy in the file. That is pre-existing and
  outside F-X325's diff. If the INT wants the shared helper fixed, it needs its
  own F-ID, because changing it alters 135 call sites.

## Not found

- **Mutations.** The 41 mutations each raise with their own label
  (`:9661-9876`), and the controls pass.
- **Policy suite.** On the unmodified r4 tree it ran 252 tests, OK, 2 skipped.
- **Inputs from earlier passes.** Every pass 1, pass 2 and pass 3 input I
  reran is rejected, apart from the deliberately accepted controls: a step
  `name:`, `working-directory: crates/rpptx`, a trailing comment and CRLF line
  endings.
- **Adapter, HLD, product source.** All unchanged since pass 1. The pass 1
  profile matrix, the wasm32 check and mutants M1 to M5 stand.
- **panics, ooxml, structure.** Not applicable, or nothing new.
