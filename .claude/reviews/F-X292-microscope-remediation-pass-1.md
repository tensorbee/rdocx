# F-X292, remediation (all aspects), pass 1

**Reviewed**: the uncommitted `--working` diff in worker
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x292-claude`,
branch `work/f-x292-claude`, HEAD and Base `fd05f75c`. One file,
`crates/rdocx/src/comments.rs`, one hunk, 7 lines added and 1 removed. The live
`git diff` hashes to `5fdddf326a30b6934ab7adcdfa86f18e9b0a521e1690f5d86922c9f649217cde`,
identical to the frozen `F-X292-remediation.diff`. The patched file in a fresh
export hashes to `141a8038...`, matching `comments_rs_fixed_sha256` in RUNS.json.

**Contract read**: `.claude/plans/F-X292-design.md` (lines 33, 45, 56, C7 at 93),
CURRENT_SPRINT "F-X292 remediation transfer" (line 294), the investigator report
`s961-f292-rc-1/REPORT.md`, `docs/hld/04-opc-and-packaging.md:1945`,
`docs/hld/03-architecture.md:2952` and `docs/hld/10-bindings-spec.md:2575`.

**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx/tests/regression_test.rs:62885`, the only tracked discriminator
  for the new behaviour is a root-only comment. No tracked test moves a thread
  with replies by literal across a tab or break. Reviewer probe P1 (below) shows
  that combination is correct on the fixed tree, so this is coverage taste, not
  a missing proof.
- `crates/rdocx-py/src/document.rs:16966` and `crates/rdocx-cli/src/commands.rs:1703`,
  the Python run (15 of 15) and the CLI controls use plain-text literals only,
  so they show no regression but do not exercise the zero-width axis. Both are
  pure delegations to the Native method with no transformation of `anchor`, so
  the Native leg covers the shared provider.
- `crates/rdocx/src/comments.rs:998`, the read, `ok_or_else` and message
  duplicate `crates/rdocx/src/document.rs:34482` verbatim. Two call sites do not
  justify a helper under the structural rules, so this is recorded only. The duplicated message is at `comments.rs:1000` and `document.rs:34484`.

## Focus 1, does the projected expected text weaken the placement proof

No. The chain after the change is:

1. `anchor_existing_comment_on_text` (`comments.rs:1805`) places the root pair
   and its literal guard (`comments.rs:1816` to `:1821`) compares
   `comment_literal_range_text` with the caller's literal on the literal axis.
   This guard is unchanged and still refuses any placement whose literal-axis
   text differs from `anchor`. It is the plan's "exact displayed-text check"
   (plan lines 33 and 56), and HLD04:1945 defines that axis as zero width for
   tabs and breaks only for this safeguard.
2. `comment_anchor_text(id)` at `comments.rs:998` reads the rich projection of
   that same freshly flushed placement. No mutation occurs between the guard's
   flush and this read.
3. `restore_comment_reference_run` (`document.rs:34490`) replaces the generated
   start, end and reference with the transported closure.
4. `CommentThreadMove::validate` (`comments.rs:3279`) re-prepares the candidate
   from flushed bytes and checks definition bytes, ownership graph, marker
   cardinality, root projected text against `expected`, and `coherent`.

Both sides of the step 4 text check are not the same read. `expected` is taken
before restoration and the actual side after a fresh prepare, so the check
still catches restoration that alters the root's displayed text. The
thread-completeness proof never depended on `expected`. `coherent`
(`comments.rs:3231` to `:3276`) compares every selected member's projection and
normalized endpoints with the root's own post-restore projection, and every
reference with the root end. That is axis-internal and unchanged. This is the
same sequence the range route has used since F-X292 (`document.rs:34481` to
`:34486`, consumed at `comments.rs:890` and `:891`).

What the fix gives up relative to 64d0cdd9 is only the extra requirement that
rich projection equal the literal. That requirement was new at 64d0cdd9,
contradicts HLD04:1945, and is not in the plan. The pre-F-X292 literal route
ran no rich comparison at all. The literal guard remains the discriminator for
wrong text: `regression_test.rs:63175` to `:63218` still refuses `AB` across a
field result with "its range would show" and asserts unchanged bytes. That
refusal fires before the changed lines.

Reviewer probe P2 confirms the projected spelling is not a back door: moving
by literal `"A\t\nB"` refuses with "has no occurrence 0" and leaves bytes
unchanged, because the literal axis has no tab or newline.

## Focus 2, callers and other literal routes

- Native callers of `move_comment_to_text`: the unit tests in `comments.rs`
  (4662, 5217, 5369, 5690, 5778, 5842, 6137, 6225, 6243, 6736) and 14 uses in
  `regression_test.rs`. All plain text except the target test.
- Python `crates/rdocx-py/src/document.rs:16958`, stages a clone, calls the
  Native method, then publishes Conservatively. No literal handling of its own.
- CLI `crates/rdocx-cli/src/commands.rs:1694`, opens, calls the Native method,
  publishes. No literal handling of its own.
- `CommentThreadMove::validate` has exactly two callers, `comments.rs:891`
  (range) and `comments.rs:1002` (literal). Both now pass a projected text.
- The only other literal route is `add_comment_on_text` (`comments.rs:1758`).
  It shares the guard but runs no rich comparison, so it never had this bug.
  Probe P4 shows it splits `B` in `A<tab/><br/>B` to show `"\t\nB"`, identical
  to the literal move in probe P3, so the two literal routes now agree.
- No other `pub fn *_on_text` or `*_to_text` exists in `crates/rdocx/src`.

## Focus 3, the None error path

`comment_anchor_text` returns `None` only for a known orphan or a reply without
its own markers (`comments.rs:3745`). At `comments.rs:998` the root has just
been given a start, end and reference by `anchor_paragraph_range`, and the
guard at `comments.rs:1816` has already read that pair as `Some` from the same
flushed source, since an empty `shown` cannot equal a non-empty `anchor`
(`comments.rs:1829`). `None` is therefore reachable only if the snapshot reader
and `CT_P::comment_range_text_from_source` disagree about pair existence. It is
a defensive arm, not a user-reachable state. The message
"comment move lost the destination skeleton" at `comments.rs:1000` matches `document.rs:34484`
verbatim. Both this arm and an `Err` from the read return before
`commit_staged_mutation` at `comments.rs:1004`, on the staging clone created at
`comments.rs:990`, so the refusal is atomic. The new read happens at the same
lifecycle stage as the range route's, so it adds no refusal surface the range
route lacks, and the 265 recorded controls show no new refusal.

## Focus 4, tests prove the story

- RED on Base: `logs/base/1-target.log`, exit 101, the zero-width case refused
  with "comment move did not place the complete thread at its destination",
  from a `git archive fd05f75c` export with its own target.
- GREEN on the fix: `logs/fixed/1-target.log`, 1 passed. The assertions at
  `regression_test.rs:63006` to `:63018` require anchor text `"A\t\nB"` live and
  after reopen, unchanged comment identity and text, clean ownership, and no
  consumed ID. This rejects both the 64d0cdd9 refusal and a fix that placed
  the root on different text.
- Mutant M1 (`MUTANT-M1.diff`) restores `anchor` as the expected text and goes
  RED with the same message (`logs/mutant/meta.txt`), restored file hash
  verified. The changed argument is the discriminated line.
- Negative leg retained: the field-result refusals at `regression_test.rs:63175`
  pin the unchanged literal guard and byte atomicity.
- Controls inspected by result line: 79 lib comment (1 ignored Word test),
  22 lib fx292, 92 regression comment, 11 integration comment, 13 CLI comment,
  29 lib move, 49 regression move, 20 integration move, 265 distinct. These
  include the multi-thread literal moves at `comments.rs:5842` and `:6225`.
- Python: dev wheel, installed `.so` equals the wheel member, 15 passed on the
  F-X292 selection (`logs/python/meta.txt`). fmt, clippy with
  `--all-targets --all-features -D warnings` on `rdocx`, and prose exit 0.

### Reviewer probe

One build, to discharge the combination the tracked test collapses (thread
plus zero-width literal). Fresh `git archive fd05f75c` plus the frozen diff
under `/private/tmp/s961-f292-mic1-src` with its own `CARGO_TARGET_DIR`,
toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. One
untracked example only, no tracked file touched. Both directories were removed
with `rm -r` afterwards (3.4G target, 130M source). Source and output are kept
in `reviews/mic1-probe/`. `run-1.log` is from the probe before P4 was appended,
and `run-2-p4.txt` records the P4 line from the example-only rebuild.

| Probe | Input | Result |
|---|---|---|
| P1 | Root, reply, grandchild on `SOURCE`, move by literal `AB` to `A<tab/><br/>B` | Ok. All three anchors `"A\t\nB"` live and reopened. Ownership valid. Removing the old paragraph keeps ids 0, 1, 2 and parents |
| P2 | Same thread, literal `"A\t\nB"` | Refused "has no occurrence 0", bytes unchanged |
| P3 | Thread moved to `A`, then `B`, then back to `SOURCE` | `"A"`, then `"\t\nB"` for root and reply, then `"SOURCE"` |
| P4 | `add_comment_on_text("B")` on the same paragraph | `"\t\nB"`, identical to P3 |

## Contract

The change is the investigator's candidate fix verbatim, mirrors the range route
and changes no public signature, plan acceptance row or HLD statement. HLD04:1945
already records the axis rule, so the RUNS.json "No change" HLD decision holds.
No plan contradiction found. The plan's literal-route statements (lines 33, 45,
56, C7) are satisfied, not altered.

## Not found

- `correctness`: nothing beyond the analysis above.
- `contract`: nothing. The diff does only what the remediation transfer names.
- `panics`: nothing. No new `unwrap`, `expect`, indexing or arithmetic.
- `ooxml`: nothing. No serialization, child order or namespace handling changed.
- `tests`: nothing beyond the first nitpick.
- `structure`: nothing. No new type, trait, generic, wrapper, file or flag.
