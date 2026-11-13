# F-X325, all default aspects, pass 5

**Reviewed**: the uncommitted working tree of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x325-claude`,
branch `work/f-x325-claude`, claim Base 477c34d3. 7 files. `git diff | shasum -a
256` is 9b6bf3ec9163783c04b53e0ca68e36397949d6e62efbc5764faa722b3e9d9724, equal to
custody `logs/f325-impl-r5.diff`. Only `scripts/test_sprint_workflow.py` changed
since pass 4. The F-X325 helper is `:9430-9616` and the test is `:9618-9921`.
Contract: plan revision 3 with INT clarifications 1 and 2
(`.claude/plans/F-X325-design.md:296-302` on canonical).

Classification follows the INT rule for this final pass. A defect or smell
needs a bypass that a YAML loader GitHub would accept turns into a skipped or
neutralised lint. Anything else is reported as a nitpick or an accepted
residual, with the reasoning.

**Verdict**: 0 defects, 0 smells, 1 nitpick

## How this pass ran

- Own export `git archive 477c34d3` plus the r5 diff, at
  `/private/tmp/s961-f325-mic5-export`, every edited file `cmp`-equal to the
  worker, with a throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14 shows what a YAML loader sees.
  All scratch was removed afterwards.
- On the unmodified r5 tree the whole policy suite ran 252 tests, OK, 2
  skipped. `sync_agent_skills.py --check` reports 26 skills in sync, and
  `prose_check.py` reports 0 violations in the worker.

## Pass 4 closure

D1 is closed as a class. Job lines and steps now come from the raw,
ASCII-checked slice (`scripts/test_sprint_workflow.py:9584-9603`). That slice
ends only at a non-comment line indented 2 or fewer spaces (`:9573`). The
"F-X325 clippy block" cross-check (`:9604-9616`) then requires the slice's
non-comment lines to equal `yaml_block`'s. So content hidden behind a shallow
comment fails one of the two checks.

All five pass 4 inputs are rejected with "F-X325 clippy steps":
- `  # note` then a step `if: false`
- ` # note` then a job `env: RUSTFLAGS`
- `  # note` and `# note` (column 0), each followed by a job
  `continue-on-error: true`
- a step `name: "x` closed on a line indented one space

I also tried two new variants:
- **A 4-space comment then a job `continue-on-error: true`:** rejected with
  "clippy steps", because the parser refuses a non-comment line indented below 8.
- **A column-0 comment inside the folded workspace scalar:** rejected with
  "clippy block". PyYAML refuses it as well.

The step `name:` exemption is now a one-line plain scalar (`:9518`), so a
quoted name can no longer open a scalar. A shallow comment after the last
lint step, with nothing after it, is still accepted, as it should be.

## Defects

None.

## Smells

None.

## Nitpicks

### N1, an accepted residual: a double-quoted scalar opened in the previous job can swallow the whole clippy job under a lenient loader
`scripts/test_sprint_workflow.py:9571-9616`, `.github/workflows/ci.yml:822-838`

The input has two parts:
- After `if-no-files-found: error` in the word-fidelity job's last step (`ci.yml:822`), add
  `        env:` / `          NOTE: "start`.
- After the CLI lint step, add the line `      # end"`.

Results:
- **Helper:** every F-X325 check passes. The header, the slice, the job lines
  and the step tuple are all textually intact. The closing quote sits on a line
  the parser reads as a comment.
- **Whole policy suite:** 252 tests, OK, 2 skipped.
- **PyYAML:** the clippy job is gone. Everything from `  clippy:` to `# end` is
  the content of `NOTE`, and `fmt` follows as normal.
- **Single-quoted variant:** invalid YAML, because the pinned `if:` line's
  `'workflow_dispatch'` closes the scalar early.

Why this is a nitpick under the INT rule:
- The swallowed lines are indented 2 to 6 spaces, inside a scalar whose parent
  mapping is indented 10.
- YAML 1.2 requires continuation lines of a flow scalar in block context to be
  indented at least as far as the enclosing block. So a strict reading refuses
  the file. PyYAML, from the libyaml family, does not enforce this.
- I recall that YamlDotNet, the loader lineage behind GitHub's workflow
  templating, raises "While scanning a multi-line double-quoted scalar, found
  wrong indentation." I did not verify that GitHub rejects this file.
- No strictly valid variant exists. For `  clippy:` at column 2 to sit inside a
  conforming scalar, the scalar's block context would have to be indented 2 or
  fewer spaces. That makes it a top-level or job value, where GitHub requires a
  mapping.

A cheap partial guard, if the INT wants one: refuse `"` in comment lines of
`raw_clippy`. The pinned lines contain no `"`, so a closing quote that keeps the
clippy job textually intact can only sit in such a comment. Otherwise it lies
past `  fmt:`, which swallows `fmt` too. Full closure needs a YAML loader or a
quoted-scalar balance scan over the whole file, which suits F-X332's scope
better than this story.

## Not found

- **Mutations.** 47 mutations at `:9676-9921`, each raising with its own label,
  and the controls at `:9649` pass.
- **Inputs from earlier passes.** Every pass 1 to pass 4 input I reran is
  rejected, apart from the deliberately accepted controls: a step `name:`,
  `working-directory: crates/rpptx`, a trailing comment, CRLF line endings, a
  bare `\r` line and a shallow trailing comment.
- **Adapter, HLD, product source.** All unchanged since pass 1. The pass 1
  profile matrix P1 to P21, the wasm32 check and mutants M1 to M5 stand,
  because `lib.rs` is byte-equal (sha256 6a24ffc7).
- **correctness, contract, tests, structure, panics, ooxml.** Nothing further.
