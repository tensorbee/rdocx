# F-292, correctness, pass 4

**Reviewed**: Working tree diff on `sprint/s99` over `efa13928e` (12 files changed, 5222 insertions, 58 deletions, 5280 lines touched).
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Pass 3 verification

Pass 3's defect D11 and Nitpick 1 are resolved, and only `crates/rdocx/tests/regression_test.rs` (+45 insertions, 0 deletions) changed since Pass 3:

- D11 resolved at `crates/rdocx/tests/regression_test.rs:441448-441515`:
  - The `StoryKind::TableCell` overlap check (`crates/rdocx/tests/regression_test.rs:441449-441474`) moves `cp[0]` `0..1` to `cp[1]` `1`. Because `src_first.full != dst_item.full`, it bypasses the self-overlap guard (`crates/rdocx/src/document.rs:63557-63564`), lands at `moveTo.start` inside `moveToRangeStart..moveToRangeEnd`, reaches `has_move_range_overlap` (`crates/rdocx/src/document.rs:63686`, `crates/rdocx/src/revision.rs:2727-2817`), asserts `"overlaps an existing move range"`, and verifies the document bytes remain equal to `cell_before`.
  - The enclosing outer-story check (`crates/rdocx/tests/regression_test.rs:441476-441515`) wraps a table in `<w:moveFromRangeStart w:id="500" .../>` and `<w:moveFromRangeEnd w:id="500"/>`, attempts `move_tracked_runs` from `enc_cp[0]` `0..1` to `enc_cp[1]` `0`, reaches `has_move_range_overlap` on the source span (`crates/rdocx/src/document.rs:63633`, `crates/rdocx/src/revision.rs:2736-2740`), asserts `"overlaps an existing move range"`, and verifies the document bytes remain equal to `enc_before`. Reverting either `self.owning_story_root(owner)` or the enclosing story scan range in `crates/rdocx/src/revision.rs:2736-2740` would allow the corresponding call to succeed and fail the test.
- Pass 3 Nitpick 1 resolved at `crates/rdocx/tests/regression_test.rs:441589-441609`: the D8 inline-move `Run` property refusal check now asserts `inline_run_err.contains("pending move")` and verifies unchanged bytes against `cell_before`.
- All three scoped F-292 Rust regression tests (`s99_property_changes_restore_each_physical_owner`, `s99_move_pairs_resolve_atomically_and_preserve_unrelated_story`, and `s99_revision_moves_reject_stale_or_invalid_owner_pairs`) pass on the reviewed working tree.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

- `crates/rdocx/src/revision.rs:2882-2887`, retained from Passes 1 to 3: when a partial `RevisionScope::Author` or `RevisionScope::DateRange` match expands into `RevisionScope::Ids`, an unrelated imported revision in the same part reusing the same `w:id` under a different author or date would also be selected.

## Not found

- `correctness`: Production logic in `crates/rdocx/src/document.rs`, `crates/rdocx/src/revision.rs`, and `crates/rdocx-py/src/document.rs` is unchanged since Pass 3 and remains sound across all property families, move-pair overlap checks, and pending-move property guards.
- `contract`: All Rust and Python public signatures, `.pyi` stubs (`crates/rdocx-py/python/rdocx/_rdocx.pyi:1667-1694`), and HLD updates (`docs/hld/02-scope-and-non-goals.md:309,326`, `docs/hld/08-rendering-spec.md`, `docs/hld/10-bindings-spec.md`, `docs/hld/12-testing-strategy.md`) match `.claude/plans/F-292-design.md`, and `python3 scripts/prose_check.py` passes with 0 violations on the modified HLD files.
- `panics`: No reachable `unwrap`, `expect`, out-of-bounds index or slice, or arithmetic overflow on untrusted OOXML input exists across the production diff (`selected.first().unwrap()` and `selected.last().unwrap()` at `crates/rdocx/src/document.rs:63632` are guarded by the non-empty range checks at `crates/rdocx/src/document.rs:63552` and `63574-63576`).
- `ooxml`: Schema child order (including `CT_ParaRPr` track-change placement at `crates/rdocx/src/document.rs:2973-2978`), namespace handling, whitespace preservation, and opaque subtree retention remain clean.
- `tests`: Pass 3 D11 and Nitpick 1 are closed. Both `StoryKind::TableCell` overlap detection and enclosing outer-story overlap detection now execute `has_move_range_overlap` and fail if D7 is reverted, and the D8 inline-move `Run` test asserts `"pending move"`.
- `structure`: No new traits, generics, `Box<dyn>`/`Arc<dyn>`, forwarding wrappers, feature flags, crates, or files were introduced.
- `hygiene`: `git status -uall` shows only the 12 modified tracked files and the `.claude/reviews/F-292-correctness-pass-*.md` review reports, no editable `.so` remains in `crates/rdocx-py/python/rdocx/`, and no new code or tests in the diff write temporary files to disk.
