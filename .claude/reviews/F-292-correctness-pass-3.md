# F-292, correctness, pass 3

**Reviewed**: Working tree diff on `sprint/s99` over `efa13928e` (12 files changed, 5177 insertions, 58 deletions, 5235 lines touched).
**Verdict**: 1 defect, 0 smells, 2 nitpicks

## Pass 2 verification

The implementation and HLD fixes for Pass 2 defects D7 to D10 and Nitpick 1 are in place, except that the D7 regression test does not execute the D7 code path (recorded below as D11):

- D7 implementation resolved at `crates/rdocx/src/revision.rs:2727-2740`: `has_move_range_overlap` now resolves `story` via `self.owning_story_root(owner)` and scans `self.elements[story].start..self.elements[story].end`, covering both `StoryKind::TableCell` move ranges and enclosing outer-story move ranges. However, its regression test at `crates/rdocx/tests/regression_test.rs:441448-441471` is vacuous (see D11).
- D8 resolved at `crates/rdocx/src/document.rs:2433-2447`, `62730-62735`, `62842-62847`, and `62919-62937`: `Paragraph`, `Numbering`, and `Run` property revisions refuse atomically on paragraphs carrying paragraph-mark `w:moveFrom`/`w:moveTo` markers, and `Run` also refuses runs inside `w:moveFrom`/`w:moveTo` wrappers or overlapping move ranges while still permitting edits on unrelated runs in inline-move paragraphs. Regression coverage at `crates/rdocx/tests/regression_test.rs:441478-441564` verifies both `moveFrom` and `moveTo` whole-paragraph owners with `"pending move"` error assertions and covers inline `moveTo` runs.
- D9 resolved at `crates/rdocx/src/document.rs:2973-2978`: `tracked_structural_edit` inserts paragraph-mark track-change markers at `parent.open_end` inside `w:pPr/w:rPr` per ECMA-376 `CT_ParaRPr`, with self-closing `<w:rPr/>` handled by `tracked_property_insertion` (`crates/rdocx/src/document.rs:2711-2714`). Regression coverage at `crates/rdocx/tests/regression_test.rs:441358-441404` verifies `w:moveFrom` and `w:moveTo` appear before `<w:b/>` and both accept and reject preserve `<w:rPr><w:b/></w:rPr>`.
- D10 resolved at `docs/hld/02-scope-and-non-goals.md:309` (`DOCX-042` kept at `Layout: P | Render: P`) and `docs/hld/02-scope-and-non-goals.md:326` (`DOCX-059` set to `Python: B`, matching `DOCX-058` and the matrix legend at line `243`). `python3 scripts/prose_check.py` passes with 0 violations on all four modified HLD files.
- Pass 2 Nitpick 1 resolved at `crates/rdocx-py/tests/test_core.py:29705`, `29883`, and `29923` (narrowed from `Exception` to `(ValueError, RdocxError)` and `RdocxError`).

## Defects

### D11, D7 table-cell overlap regression test fails on self-overlap before calling `has_move_range_overlap`
`crates/rdocx/tests/regression_test.rs:441448-441471`, `crates/rdocx/src/document.rs:63557-63564`, `crates/rdocx/src/document.rs:63686`

The D7 regression assertion at `crates/rdocx/tests/regression_test.rs:441449-441471` calls `cell_move.move_tracked_runs` with `source = cp[1]` `run_index 0..1` and `destination = cp[1]` `run_index 1`, checking only `.is_err()`. Because both endpoints address the same paragraph (`src_first.full == dst_item.full`) and `destination.run_index (1)` falls within `source.start.run_index..=source.end.run_index` (`0..=1`), `move_tracked_runs` exits immediately at the self-overlap guard (`crates/rdocx/src/document.rs:63557-63564`, `"tracked run move cannot overlap its own source range"`) before `XmlTree::parse` (`63568`) and before `has_move_range_overlap` (`63633`, `63686`) is ever reached.

Reverting the D7 fix in `crates/rdocx/src/revision.rs:2727-2740` does not cause this test to fail, leaving `StoryKind::TableCell` overlap detection and outer-story enclosing move-range overlap detection untested. Move an ordinary run from a different paragraph in the cell (for example `cp[0]` `0..1` to `cp[1]` `1`, whose destination offset lands at `moveTo.start` inside `moveToRangeStart..moveToRangeEnd`) and assert the returned error contains `"overlaps an existing move range"`, and add a check for a table-cell move inside an enclosing outer-story move range so both branches of D7 fail if reverted.

## Smells

Zero smells found.

## Nitpicks

- `crates/rdocx/tests/regression_test.rs:441547-441563`, the D8 inline-move `Run` refusal check asserts only `.is_err()`. Asserting `err.contains("pending move")` (matching lines `441509`, `441522`, and `441541`) makes the test explicitly prove the refusal came from the pending-move guard rather than an index or validation error.
- `crates/rdocx/src/revision.rs:2882-2887`, retained from Pass 1 and Pass 2: when a partial `RevisionScope::Author` or `RevisionScope::DateRange` match expands into `RevisionScope::Ids`, an unrelated imported revision in the same part reusing the same `w:id` under a different author or date would also be selected.

## Not found

- `correctness`: Production logic for D7, D8, and D9 is sound, and no new logic regressions were introduced by the Pass 2 remediation.
- `contract`: All Rust and Python signatures, `.pyi` stubs, and HLD updates (`02-scope-and-non-goals.md`, `08-rendering-spec.md`, `10-bindings-spec.md`, `12-testing-strategy.md`) match `.claude/plans/F-292-design.md`.
- `panics`: No reachable `unwrap`, `expect`, out-of-bounds index or slice, or arithmetic overflow on untrusted OOXML input was found across the diff.
- `ooxml`: D9 resolves the `CT_ParaRPr` child-order violation, and no other schema child-order, namespace, or opaque-subtree regressions were found.
- `structure`: No new traits, generics, `Box<dyn>`/`Arc<dyn>`, forwarding wrappers, feature flags, crates, or files were introduced, and `paragraph_has_pending_move_mark` (`crates/rdocx/src/document.rs:2433-2447`) cleanly shares the pending paragraph-move check across `Paragraph`, `Numbering`, and `Run`.
- `hygiene`: `git status -uall` shows only the 12 modified tracked files and prior review reports in `.claude/reviews/`, no editable `.so` remains in `crates/rdocx-py/python/rdocx/`, and no new tests or helpers write temporary files to disk.
