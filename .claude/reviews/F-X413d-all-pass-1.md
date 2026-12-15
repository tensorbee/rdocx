# F-X413d, all, pass 1

**Reviewed**: working tree diff in `work/f-x413d-gemini` (`8 files changed, 1638 insertions(+), 294 deletions(-)`)
**Verdict**: 2 defects, 0 smells, 0 nitpicks

## Defects

### D1, Panic risk in f64::clamp bounds on narrow or very short pages
`crates/rdocx-layout/src/engine.rs:20113-20119`

`apply_word_comment_margin_and_balloons` calls `.clamp(origin_x, band_x0 - 2.0)`, `.clamp(sx0, band_x0 - 2.0)`, `.clamp(band_y0 + 2.0, band_y1 - 8.0)` and `.clamp(sy0 + 4.0, band_y1 - 2.0)`. On an unusually narrow or very short custom page size (or non-finite anchor coordinates), `min > max` causes `f64::clamp` to panic at runtime. Guard upper bounds with `.max(lower)` and sanitize non-finite coordinates before clamping.

### D2, Unchecked gridSpan addition in table comment anchor collection
`crates/rdocx-layout/src/paginator.rs:2825-2837`

`record_table_row_comment_anchors` computes `col_idx + span` and `col_idx += span` directly from `cell.grid_span`. On malformed or extreme `grid_span` values (especially on 32-bit `wasm32-unknown-unknown`), unchecked addition can overflow or panic in debug builds. Use `col_idx.checked_add(span)` for slicing `col_widths` and `col_idx.saturating_add(span)` for advancing the column cursor.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: checked comment anchor character-to-line mapping, thread numbering (`Commented [InitialsN]:` and `Commented [InitialsNRm]:`), resolved comment `#BFBFBF` dimming, Word right-hand `#F2F2F2` markup band paint order behind scaled page content, non-overlapping card stacking and overflow back-shift, left-margin `0.72 pt` revision change bar geometry, and restart-cache bypass for commented tracked documents. No additional defects found.
- `contract`: checked `.claude/plans/F-X413d-design.md`, `docs/hld/08-rendering-spec.md` and `docs/hld/10-bindings-spec.md`. `Q-S962-09` (`--revision-view accepted` default on CLI) is preserved, `RevisionStyle::Plain` and `RevisionStyle::Legal` contracts stay intact, and clean/accepted pages remain unscaled (`49/49` hash harness and `7/7` golden PNG baselines unchanged).
- `ooxml`: no OXML parser or serializer files were modified.
- `tests`: checked `comment_balloons_scale_page_and_draw_non_overlapping_cards` and `tracked_changes_render_revision_bars_author_colors_and_merged_breaks` in `crates/rdocx/tests/regression_test.rs`, plus `fx232_legal_revision_paint_preserves_stored_formatting`, `rdocx-cli` revision integration tests and full `rdocx-layout` lib suite (`459/459`).
- `structure`: checked `AGENTS.md` structural rules and SemVer discipline. `LayoutInput` is unchanged (`Engine::set_comments` is purely additive), and zero new traits, generics, crates, modules, files or feature flags were introduced.
- `hygiene`: checked `git status --untracked-files=all`, `/tmp` and both new regression tests. Zero untracked or leftover ad hoc PDF/PNG/scratch files exist in the worktree or `/tmp` (only active `/tmp/neurotic_docx_bench` retained for open `F-X413e` and `F-X413`). Both new tests operate purely in memory with zero disk writes.
