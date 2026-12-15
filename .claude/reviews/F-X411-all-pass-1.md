# F-X411, all, pass 1

**Reviewed**: working tree diff on `work/f-x411-gemini` against `ceec3d02c`, 6 files changed, 115 insertions, 9 deletions
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: checked `crates/rpptx-layout/src/context.rs:773`, `:1398` and `crates/rpptx/src/lib.rs:30814-30817`. Both `resolve_shape` and `unresolved_shape_fallback` now share `connector_transform_values` (`transform_values_with_degenerate_line(_, true)`), accepting one zero extent side while still rejecting both-zero and negative extents, and `render_source_shape_has_bounds` applies `render_connector_transform_has_bounds` strictly to `ShapeTreeChild::Shape` while leaving `Picture`, `GraphicFrame` and `AlternateContent` unchanged.
- `contract`: matches `.claude/plans/F-X411-design.md` A1 to A3, C1 to C2 and exact `## HLD impact` files (`docs/hld/05-drawingml-model.md`, `docs/hld/06-presentationml-model.md`).
- `panics`: verified `rpptx-render` path drawing and `both_zero_negative_shapes_and_degenerate_pictures_remain_unbounded` produce no panic, NaN or division by zero.
- `ooxml`: read/layout-only change, zero serializer or `xsd:sequence` regressions, unmodelled XML untouched.
- `tests`: genuine old-source RED observed on both `zero_height_custom_geometry_shape_renders_its_line` and `zero_width_shape_renders_its_vertical_line` (0 dark pixels before fix), all 3 tests pass after fix (`3 passed, 0 failed`), strict Clippy `-D warnings` and `cargo fmt --all --check` and `prose_check` pass with 0 violations.
- `structure`: zero new traits, generics, wrappers, feature flags or files.
- `hygiene`: zero untracked or ad hoc files in the worktree, no separate `target/` directory created inside the worker worktree (`CARGO_TARGET_DIR` shared), and all new tests run purely in memory without writing temporary files to disk.
