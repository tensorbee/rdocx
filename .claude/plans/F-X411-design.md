# F-X411, Render zero-height and zero-width shapes as degenerate lines in PowerPoint

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: none

## Problem

In PresentationML decks (PR #458, `hameddavodi`, head `4318e0915ed73a7905e990bf37f327ed6db93aec`), a `p:sp` ordinary shape whose `a:ext` has one zero side (commonly a horizontal accent line or underline with `<a:ext cx="1800225" cy="0"/>` and an `a:ln` outline, or a vertical rule with `cx="0"` and `cy > 0`) is silently dropped instead of drawn. PowerPoint and LibreOffice render its outline.

Two sites reject any extent with `cx <= 0` or `cy <= 0` for ordinary shapes:
1. `crates/rpptx-layout/src/context.rs:649`, `:760` (`ResolveCtx::resolve_shape` and `unresolved_shape_fallback`) call `transform_values` (`crates/rpptx-layout/src/context.rs:3200`), which passes `allow_degenerate_line = false` to `transform_values_with_degenerate_line` (`crates/rpptx-layout/src/context.rs:3210-3223`).
2. `crates/rpptx/src/lib.rs:30809-30817` (`render_source_shape_has_bounds`) checks `ShapeTreeChild::Shape(shape)` with `render_transform_has_bounds` instead of `render_connector_transform_has_bounds`, so relaxing only `rpptx-layout` would fail render verification with `dropped bounded source shape`.

Connectors already accept one-zero-side extents via `connector_transform_values` (`transform_values_with_degenerate_line(transform, true)`) and `render_connector_transform_has_bounds`.

## Spec reference

- `docs/hld/05-drawingml-model.md`, "Shape transforms and geometry".
- `docs/hld/06-presentationml-model.md`, "Shape trees and bounds".
- `docs/hld/12-testing-strategy.md`, "The hash harness".

## Approach

No new crate, module, trait, feature flag or public API change is introduced.
1. In `crates/rpptx-layout/src/context.rs`, switch `ResolveCtx::resolve_shape` and `unresolved_shape_fallback` to use `transform_values_with_degenerate_line(transform, true)` (same rule as connectors: accept `cx == 0 && cy > 0` or `cx > 0 && cy == 0`, while still returning `None` when `cx < 0`, `cy < 0` or `cx == 0 && cy == 0`).
2. In `crates/rpptx/src/lib.rs:30814-30817`, switch the `ShapeTreeChild::Shape(shape)` arm in `render_source_shape_has_bounds` to `render_connector_transform_has_bounds` (matching `ShapeTreeChild::Connector`). Keep `Picture`, `GraphicFrame` and `AlternateContent` (chart) arms strictly on `render_transform_has_bounds`.
3. Verify `rpptx-render` strokes the outline of degenerate horizontal and vertical `p:sp` shapes (both custom geometry `a:custGeom` and preset `a:prstGeom` lines) without division by zero, NaN coordinates or filled-area artifacts.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Degenerate-line `p:sp` extent admission | `ResolveCtx::resolve_shape`, `unresolved_shape_fallback` (`rpptx-layout`), `render_source_shape_has_bounds`, `Presentation::render_slide`, `Presentation::to_pdf` (`rpptx`, `rpptx-cli`, `rpptx-py`, `rpptx-wasm`) | `transform_values_with_degenerate_line(_, true)` and `render_connector_transform_has_bounds` own the single rule shared between `p:sp` and `p:cxnSp` | Slide resolve, bounded-shape audit, PNG raster render, PDF vector export |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `p:sp` `a:xfrm/a:ext` with one zero side | `cx > 0, cy == 0` and `cx == 0, cy > 0` resolve and draw their `a:ln` outline at the exact offset and length. `cx == 0, cy == 0`, `cx < 0` and `cy < 0` still resolve to `None` and emit no bounds | PR #458 (`hameddavodi`, head `4318e0915ed73a7905e990bf37f327ed6db93aec`), `crates/rpptx-layout/src/context.rs:3210-3236` and `crates/rpptx/src/lib.rs:30809-30836` | Local RED/GREEN tests covering horizontal (`cy=0`), vertical (`cx=0`), both-zero (`cx=0, cy=0`), negative (`cx=-1`), plus unchanged picture/chart refusal |

## Dependency readiness

- `Depends on`: `none`.
- Ready for implementation as soon as approved.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `p:sp` with `<a:ext cx="1800225" cy="0"/>`, custom geometry path and 2 pt `a:ln` outline | Slide renders without `dropped bounded source shape` error and rendered PNG pixels show the stroked horizontal line at the expected row | `rpptx-layout`, `rpptx-render`, `rpptx` | `zero_height_custom_geometry_shape_renders_its_line` | 49-entry hash harness unchanged |
| A2 | `p:sp` with `<a:ext cx="0" cy="1800225"/>` and 2 pt `a:ln` outline | Rendered PNG pixels show the stroked vertical line at the expected column without NaN or panic | `rpptx-layout`, `rpptx-render`, `rpptx` | `zero_width_shape_renders_its_vertical_line` | 49-entry hash harness unchanged |
| A3 | `p:sp` with `cx="0" cy="0"` or negative `cx`/`cy`, plus `p:pic` and `p:graphicFrame` with one zero side | Both-zero and negative `p:sp` still resolve to `None` and are skipped. `p:pic`, `p:graphicFrame` and charts keep strict positive-area bounds (`render_transform_has_bounds`) | `rpptx-layout`, `rpptx` | `both_zero_negative_shapes_and_degenerate_pictures_remain_unbounded` | Existing `rpptx` suite green |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | `p:sp` (`cy=0`, `cx=0`, `cx=cy=0`, `cx<0`) across PNG and PDF render | Horizontal and vertical draw stroked outline pixels. both-zero and negative draw nothing and do not error | Relaxing `<= 0` to `< 0` without rejecting `cx == 0 && cy == 0` |
| C2 | `p:sp` vs `p:pic` vs `p:graphicFrame` with `cy=0` | `p:sp` draws line. `p:pic` and `p:graphicFrame` stay skipped | Changing `render_transform_has_bounds` globally instead of only the `ShapeTreeChild::Shape` arm |

## Rejected alternatives

- **Relaxing `render_transform_has_bounds` for all shape tree children**: rejected because zero-height pictures, tables and charts cannot render valid media or table grids and must stay rejected.

## Test plan

**Test gate**: `regression` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `zero_height_custom_geometry_shape_renders_its_line` (`crates/rpptx/tests/integration.rs`) | Old-source RED (drops horizontal line), fixed-source GREEN on rendered row pixels |
| local scoped | regression | `zero_width_shape_renders_its_vertical_line` (`crates/rpptx/tests/integration.rs`) | Vertical `cx=0` line renders at expected column |
| local scoped | regression | `both_zero_negative_shapes_and_degenerate_pictures_remain_unbounded` (`crates/rpptx/tests/integration.rs`) | Rejects `0x0`, negative extents, and degenerate pictures/graphic frames |
| final sprint | harness | `python3 scripts/hash_harness.py --check` | All 49 entries unchanged |

## HLD impact

- `docs/hld/05-drawingml-model.md` (note one-zero-side degenerate line extent support for `p:sp` alongside `p:cxnSp`)
- `docs/hld/06-presentationml-model.md` (note `p:sp` degenerate-line bounds parity with connectors)

## Risk routing

- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`): verify deterministic font mode and confirm 49 hash baselines are unchanged.
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): pins PR #458 (`hameddavodi`, head `4318e0915ed73a7905e990bf37f327ed6db93aec`) and adds vertical plus negative/zero refusal discriminators beyond the PR's horizontal case.

## Hash harness

Expected to be unchanged across all 49 entries.

## Implementation checklist

- [x] Update `ResolveCtx::resolve_shape` and `unresolved_shape_fallback` in `crates/rpptx-layout/src/context.rs` to use degenerate-line transform resolution.
- [x] Update `ShapeTreeChild::Shape` in `render_source_shape_has_bounds` (`crates/rpptx/src/lib.rs:30814-30817`) to use `render_connector_transform_has_bounds`.
- [x] Verify no division-by-zero or NaN in `rpptx-render` custom/preset path rendering when width or height is `0.0`.
- [x] Add RED/GREEN tests to `crates/rpptx/tests/integration.rs`.
- [x] Update `docs/hld/05-drawingml-model.md` and `docs/hld/06-presentationml-model.md`.
- [x] Run `/microscope F-X411 --working` (including `hygiene`) and `/verify --scoped F-X411`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | - | No blocking product choices remain. Scope matches PR #458 with vertical and invalid-extent refusal controls. | Closed |
