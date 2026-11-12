# F-X286 Related slice scoped local verification

Actual local gate for this slice: pass. F-X286 as a whole: not complete.
Worker Base after the user-approved claim transfer: `68517c2c44fee8d97cb85bca1bf7708ec647ffe3`.
The original codex claim, Base `305417fc`, branch `work/f-x286-codex` and its
opaque-export-held worktree remain untouched. This is the Claude INT
verification receipt, not an independent microscope.

`SLICE.patch` `b4671ad4` in `/private/tmp/s961-f286-slice-1` equals the held
seven-path diff `ec040fe8` apart from placement, recorded in `COMPOSE.json`,
plus the review nitpick fixes in `nitpick-1/PASS1_TO_PASS2.diff`.

## Scope

Only the ordinary Related story-item paragraph text route in direct body table
cells now publishes through the checked story operation, giving the same bytes
as Native `edit_story_paragraph` with one callback and atomic refusals. Body and
Cell routes stay on the direct publisher.

## Evidence

- Embedded diagnostic RED and GREEN (runs 5 and 7) confirmed the 878 versus
  1180 byte difference before the installed runs. They are diagnostics only.
- Installed wheels, independently admitted controller
  `/private/tmp/s961-f286-installed-preparation-1` (admission review 0 defects,
  0 smells): RED on an export with only `paragraph.rs` reverted to canonical
  `6c3d87fe`, a genuine AssertionError at `test_core.py:23419` after setup,
  then all ten GREEN cases on the guarded worker wheel, 17 children, outer exit
  0.
- Native fx286 related and issue437 tests, fx297, fx296, f295 and fx237
  regressions, `cargo fmt --all --check`, check and strict Clippy on rdocx and
  rdocx-py pass (runs 3 and 9 to 19).

## Independent review chain

- `F-X286-related-slice-pass-1.md`, 0 defects, 1 smell.
- `F-X286-related-slice-pass-2.md`, 0 defects, 0 smells.
- `F-X286-installed-admission-pass-1.md`, controller admission, 0 defects, 0 smells.

## Still open for F-X286

The LocalCell 302-byte delta on Body and Cell routes, the 28 BindingPieces
differences, the private overlay rebuild, NativeAll and PythonAll, admission,
equivalence, calibration, history, last-owner and RSS obligations all remain
open. No F-X286 failure other than this Related route is claimed fixed. Harness
is deferred to the final sprint gate, expected unchanged.
