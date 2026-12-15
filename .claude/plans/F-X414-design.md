# F-X414, Expose chart axis log scaling, crossing position, rounded corners, fonts and legend placement

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

Issue #457 (`rscarson`, items 1 to 5) identified five chart authoring gaps in `oxml-chart` (re-exported by `rdocx` and `rpptx`) where the underlying ChartML model already supports or nearly supports the XML element, yet callers cannot configure them through `ChartData` (`crates/oxml-chart/src/lib.rs:231-238`):

1. **Log axes**: `Scaling.log_base` (`crates/oxml-chart/src/lib.rs:7521`) parses and serializes, yet `ChartData` has no `x_log_base` or `y_log_base` fields and `crates/oxml-chart/src/lib.rs:1672` hard-errors when `axis.scaling.log_base.is_some()` in native chart geometry.
2. **X-axis crossing position**: authored charts omit `<c:crosses>`, so Word places the x-axis at `y = 0` (the top of the plot) when all data values are negative. On parse, `c:crosses` currently falls into raw unmodelled children, so adding a typed field must claim `c:crosses` on parse to avoid duplicating it on round-trip.
3. **Rounded chart border**: authored `chartSpace` omits `<c:roundedCorners val="0"/>`, causing Word to draw rounded chart borders by default.
4. **Axis title, tick label and legend fonts**: authored charts emit no `txPr` on `CT_Title`, axes or legend, causing Word to render axis titles at ~18 pt defaults.
5. **Legend position**: `LegendPosition` (`crates/oxml-chart/src/lib.rs:7722`) exists, yet `ChartData` cannot set `legend_position`, and authored legends need `<c:layout/><c:overlay val="0"/>` so bottom legends reserve plot space rather than overlapping the x-axis title.

## Spec reference

- `docs/hld/05-drawingml-model.md`, "Chart model and serialization".
- `docs/hld/09-charts-spec.md`, "Chart authoring, axes and legends".
- `docs/hld/10-bindings-spec.md`, "Chart authoring API".
- `docs/hld/12-testing-strategy.md`, "The hash harness".

## Approach

All additions are additive ahead of `F-X415` and `F-X321` (`0.18.0`/`0.16.0`). Note that `ChartData` currently has public fields without `#[non_exhaustive]`, so adding fields is a SemVer-minor/breaking struct-literal change landed deliberately before `F-X321` (see `Q-S962-04`).

1. **New concrete types in `crates/oxml-chart/src/lib.rs`** (re-exported by `rdocx` and `rpptx`):
   - `pub enum Crosses { AutoZero, Min, Max }` with `as_str()` (`"autoZero"`, `"min"`, `"max"`) and `parse(&str)`.
   - `pub struct ChartFont { pub name: Option<String>, pub size_pt: Option<f64>, pub color: Option<RgbColor> }` (`Default`, `Clone`, `Debug`, `PartialEq`), validated for finite positive `size_pt` (`0.1..=4000.0`).
2. **Fields on `ChartData`** (all defaulting to `None` via `Default`):
   - `pub x_log_base: Option<f64>` (validated finite, `>= 2.0` and `<= 1000.0` per ECMA-376 `ST_LogBase`, applied to `valAx` x-axis on Scatter charts and rejected with a clear error on category-axis kinds if set on non-value x-axis)
   - `pub y_log_base: Option<f64>` (validated `2.0..=1000.0`, applied to value y-axis in `authored_axes`)
   - `pub crosses_x_axis: Option<Crosses>` (emitted as `<c:crosses val="min|max|autoZero"/>` on the value y-axis in strict `xsd:sequence` position. parse side claims `c:crosses` into typed `Axis::crosses: Option<Crosses>` so round-trip never duplicates it)
   - `pub rounded_corners: Option<bool>` (default `Some(false)` or `None` emitting `<c:roundedCorners val="0"/>` before `<c:chart>` per `Q-S962-05`)
   - `pub axis_title_font: Option<ChartFont>`, `pub tick_label_font: Option<ChartFont>`, `pub legend_font: Option<ChartFont>` (wired into `CT_Title` text body `a:defRPr`, `axis.tx_pr` and legend `txPr` in strict `xsd:sequence` order)
   - `pub legend_position: Option<LegendPosition>` (emitted as `<c:legendPos val="..."/>` plus `<c:layout/><c:overlay val="0"/>` in strict `xsd:sequence` order)
3. **Native log-axis geometry (`crates/oxml-chart/src/lib.rs:1672`)**:
   - Replace the hard error on `axis.scaling.log_base.is_some()` with log-space coordinate mapping (`log(v) / log(base)` for positive finite values, rejecting non-positive values cleanly if log scaling is enabled on a series containing `<= 0.0`).
4. **Bindings exposure (`rdocx`, `rpptx`, `rdocx-py`, `rpptx-py`)**:
   - Re-export `ChartFont` and `Crosses` alongside `ChartData` and `LegendPosition` in `crates/rdocx/src/lib.rs` and `crates/rpptx/src/lib.rs`.
   - Expose matching optional keyword arguments / attributes on Python chart authoring helpers in `crates/rdocx-py` and `crates/rpptx-py` with updated `.pyi` stubs.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Log axis, crosses, rounded corners, chart fonts, legend placement | `oxml_chart::authored_chart_parts`, `oxml_chart::ChartData`, `Document::add_chart` (`rdocx`), `Slide::add_chart` (`rpptx`), Python `add_chart` (`rdocx-py`, `rpptx-py`), native PDF/PNG chart render | `oxml-chart` owns XML parse, schema-ordered write and native geometry. `rdocx` and `rpptx` consume the same `ChartData` | Author, XML schema order, round-trip reopen, native render |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `c:scaling/c:logBase` | `Some(10.0)` writes `<c:logBase val="10"/>`. values outside `2.0..=1000.0` or non-finite fail validation. native render projects `1, 10, 100` to equidistant ticks | ECMA-376 Part 1 section 21.2.3.25 (`ST_LogBase`: `2 <= val <= 1000`), Issue #457 item 1 | Local integration + render test comparing linear vs log10 tick positions and invalid base refusal |
| `c:crosses` | `Crosses::Min` writes `<c:crosses val="min"/>` in strict `CT_ValAx` sequence order. parse claims `c:crosses` into typed field so save/reopen emits exactly one `<c:crosses>` element | ECMA-376 Part 1 `CT_ValAx` / `CT_CatAx` `xsd:sequence`, Issue #457 item 2 | Local round-trip test verifying single `<c:crosses val="min"/>` and no raw duplicate |
| `c:roundedCorners` | Emitted inside `<c:chartSpace>` immediately before `<c:chart>` (slot order matching `crates/oxml-chart/src/lib.rs:12339`) | ECMA-376 Part 1 `CT_ChartSpace` `xsd:sequence`, Issue #457 item 3 | Local XML order assertion |
| `ChartFont` (`txPr`) | Emits `<a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="..." .../></a:pPr><a:endParaRPr/></a:p>` in `CT_Title`, `axis.txPr` and `c:legend/c:txPr`. `size_pt` converts to hundredths of a point (`(pt * 100.0).round() as i32`) | ECMA-376 Part 1 `CT_TextBody`, Issue #457 item 4 | Local XML assertion verifying font name, size (`10.0 pt` -> `sz="1000"`), RGB color and round-trip |
| `c:legendPos` + `c:overlay` | `legend_position: Some(LegendPosition::Bottom)` emits `<c:legendPos val="b"/><c:layout/><c:overlay val="0"/>` in schema order | ECMA-376 Part 1 `CT_Legend` `xsd:sequence`, Issue #457 item 5 | Local XML + render test confirming bottom legend reserves plot height without overlapping axis title |

## Dependency readiness

- `Depends on`: `none`.
- Lands ahead of `F-X415` and `F-X321`. Approval requires answering `Q-S962-04` and `Q-S962-05`.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `ChartData` with `y_log_base: Some(10.0)` (and Scatter with `x_log_base: Some(10.0)`) | Emits `<c:logBase val="10"/>`, renders natively without error with equidistant log positions. `log_base = 1.0` or `NaN` fails validation | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_log_axis_authoring_round_trips_and_renders_natively` | Hash harness unchanged |
| A2 | `ChartData` with `crosses_x_axis: Some(Crosses::Min)` on all-negative series | Emits single `<c:crosses val="min"/>` in schema order. reopen + re-serialize produces zero duplicate `<c:crosses>` elements | `oxml-chart`, `rdocx`, `rpptx` | `chart_crosses_min_serializes_once_and_claims_on_parse` | Schema order verified |
| A3 | Authored chart with default / explicit `rounded_corners` | Emits `<c:roundedCorners val="0"/>` before `<c:chart>` per `Q-S962-05` without breaking existing hash baselines | `oxml-chart`, `rdocx`, `rpptx` | `chart_rounded_corners_emits_before_chart_in_schema_order` | 49-entry hash harness verified |
| A4 | `ChartData` with `axis_title_font`, `tick_label_font`, `legend_font` | Emits `txPr` with exact `sz`, `latin typeface` and `srgbClr` on title, axes and legend, and round-trips cleanly | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_fonts_serialize_into_title_axes_and_legend_txpr` | Typing/stubs check in final gate |
| A5 | `ChartData` with `legend_position: Some(LegendPosition::Bottom)` | Emits `<c:legendPos val="b"/><c:layout/><c:overlay val="0"/>` and native layout reserves legend space below x-axis title | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_legend_position_emits_overlay_zero_and_reserves_space` | Hash harness unchanged |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | `log_base` (`None`, `Some(2.0)`, `Some(10.0)`, `Some(1.0)`, `Some(f64::NAN)`) on Bar/Line vs Scatter | Valid bases serialize and render log positions. `< 2.0` or non-finite fail | Leaving hard error in native geometry or accepting `log_base = 1.0` (divide by zero) |
| C2 | Imported chart with `<c:crosses val="min"/>` parsed and re-saved vs authored chart with `Crosses::Min` | Exactly one `<c:crosses>` element after round-trip | Leaving `c:crosses` in raw children while also emitting typed `c:crosses` (duplicate element rejected by Word) |
| C3 | Default `ChartData::default()` vs styled `ChartData` with fonts and bottom legend | Default output stays compatible with existing baselines. styled output emits valid schema-ordered `txPr` and `legend` | Breaking existing hash baselines when new fields are `None` |

## Rejected alternatives

- **Using builder-only methods while leaving `ChartData` fields private**: rejected because `ChartData` already exposes public fields across `oxml-chart`, `rdocx` and `rpptx`, and `F-X321` is an explicit minor bump (`0.18.0`/`0.16.0`).

## Test plan

**Test gate**: `integration` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | integration | `chart_log_axis_authoring_round_trips_and_renders_natively` (`crates/oxml-chart/src/lib.rs`) | Log XML, round-trip, native geometry without error, invalid base refusal |
| local scoped | integration | `chart_crosses_min_serializes_once_and_claims_on_parse` (`crates/oxml-chart/src/lib.rs`) | Single `<c:crosses>` element across parse and serialize |
| local scoped | integration | `chart_rounded_corners_emits_before_chart_in_schema_order` (`crates/oxml-chart/src/lib.rs`) | `<c:roundedCorners val="0"/>` placement before `<c:chart>` |
| local scoped | integration | `chart_fonts_serialize_into_title_axes_and_legend_txpr` (`crates/oxml-chart/src/lib.rs`) | Exact `txPr` XML and `sz` conversion |
| local scoped | integration | `chart_legend_position_emits_overlay_zero_and_reserves_space` (`crates/oxml-chart/src/lib.rs`) | `<c:legendPos>`, `<c:layout/>`, `<c:overlay val="0"/>` and non-overlapping layout |
| final sprint | harness + bindings | `hash_harness.py --check`, `rdocx-py` and `rpptx-py` tests + `mypy --strict` | Zero unexplained harness delta and binding parity |

## HLD impact

- `docs/hld/05-drawingml-model.md` (document typed `c:crosses`, `c:roundedCorners`, `ChartFont` and `c:logBase`)
- `docs/hld/09-charts-spec.md` (document native log-axis geometry and authored legend overlay/fonts)
- `docs/hld/10-bindings-spec.md` (document `ChartData` additions across Rust and Python)

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`): enforce `xsd:sequence` order and claim `c:crosses` on parse to prevent duplicate serialization.
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): lands ahead of `F-X321` (`0.18.0`/`0.16.0` bump). verify `cargo publish --dry-run` and SemVer policy at final gate.
- **WASM or PyO3 bindings** (`docs/hld/10-bindings-spec.md`): verify `cargo check --target wasm32-unknown-unknown` and Python `.pyi` stubs.
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): maps Issue #457 items 1 to 5 to A1 to A5.

## Hash harness

Expected to be unchanged if `rounded_corners` defaults to `None` (no emission unless set) or explicitly declared if `Q-S962-05` chooses unconditional `<c:roundedCorners val="0"/>` on authored charts (note: hash harness tests render pre-existing or authored decks, so any delta on authored-chart baselines will be verified and declared explicitly).

## Implementation checklist

- [x] Add `Crosses`, `ChartFont` and new optional fields on `ChartData` in `crates/oxml-chart/src/lib.rs`.
- [x] Claim `c:crosses` into typed `Axis::crosses` on parse and serialize in strict `xsd:sequence` order.
- [x] Wire `x_log_base`, `y_log_base`, `crosses_x_axis`, `rounded_corners`, fonts and `legend_position` into `authored_chart_parts` and `authored_axes`.
- [x] Implement native log-axis scaling in `oxml-chart` geometry (replacing the hard error at line 1672).
- [x] Re-export `Crosses` and `ChartFont` in `rdocx` and `rpptx`, and wire optional kwargs/stubs in `rdocx-py` and `rpptx-py`.
- [x] Add integration tests, update HLDs, run `/microscope F-X414 --working` and `/verify --scoped F-X414`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-04 | `F-X414` A1 to A5, `F-X415` A1 to A4, `F-X321` | Add the new fields directly on `ChartData` (and replace or extend `series` in `F-X415`) as part of the `0.18.0`/`0.16.0` minor bump (`F-X321`), updating workspace callers and documenting the change in release notes (Recommended for `F-X414` fields, see `Q-S962-06` for `ChartData::series` in `F-X415`) vs keeping `ChartData` frozen and adding a second builder struct. | Answered 2026-12-11 by user: Recommended (add new fields directly on `ChartData` ahead of `F-X321`). |
| Q-S962-05 | `F-X414` A3 | Emit `<c:roundedCorners val="0"/>` by default in every newly authored `chartSpace` with `rounded_corners: Option<bool>` allowing opt-in `Some(true)` (Recommended, matches Issue #457 item 3 and PowerPoint/Word clean corporate defaults, verify any hash delta) vs emitting `<c:roundedCorners>` only when `rounded_corners` is `Some(...)`. | Answered 2026-12-11 by user: Recommended (emit `<c:roundedCorners val="0"/>` by default in newly authored `chartSpace`, with `rounded_corners: Option<bool>` allowing opt-in `Some(true)`). |
