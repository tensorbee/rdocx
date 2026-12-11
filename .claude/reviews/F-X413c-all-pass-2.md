# F-X413c, all, pass 2

**Reviewed**: working tree diff in `work/f-x413c-gemini` (`17 files changed, 1658 insertions(+), 203 deletions(-)`)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

Pass 1 findings verified closed:
- **D1** (`crates/oxml-pdf/src/image.rs:106-135`): `decode_tiff` now configures explicit `tiff::decoder::Limits` (`64 MiB` decoding and intermediate buffers, `1 MiB` IFD value cap), rejects `width == 0 || height == 0`, caps `pixel_count` at `MAX_TIFF_PIXELS` (`16_777_216`) before decoding, and `fx413c_decode_tiff_rgb_and_classify_drawn` verifies safe rejection of truncated/invalid TIFF headers.
- **D2** (`crates/rdocx-layout/src/engine.rs:15849-15895`): `layout_inline_drawing` now guards inline `wps:wsp` textbox recursion with an RAII `InlineShapeDepthGuard` (`MAX_INLINE_SHAPE_DEPTH = 4`), clears positioned field markers inside inline groups (`clear_positioned_field_markers`), and `fx413c_clean_word_layout_regressions` exercises both an inline `PAGE`-field textbox and an 8-deep nested inline textbox.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: re-verified all 14 layout, font-metric, table, TIFF and inline-shape changes plus D1/D2 remediations. Zero defects found.
- `contract`: re-verified against `.claude/plans/F-X413c-design.md`, `docs/hld/08-rendering-spec.md` and `docs/hld/12-testing-strategy.md`.
- `panics`: re-verified `decode_tiff` checked arithmetic, limits and slice bounds, plus RAII recursion guard in `layout_inline_drawing` and `place_floating_table` pagination termination. Zero defects found.
- `ooxml`: re-verified `rdocx-oxml/src/drawing.rs`, `run_properties.rs` and `table.rs`.
- `tests`: re-verified all 6 `fx413c_*` synthetic regression tests and full `442/442` `convert_1000` clean-subset scoring.
- `structure`: verified against `AGENTS.md` structural rules.
- `hygiene`: verified zero untracked ad hoc files in the worktree (only `.claude/reviews/F-X413c-all-pass-1.md` and `pass-2.md`), zero leftover PDFs/PNGs in `/tmp`, and pure in-memory unit tests.
