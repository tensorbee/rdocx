# F-X415, Add typed per-series chart styling, markers and native trendlines

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: F-X414

## Problem

Issue #457 (`rscarson`, items 6 and 7) notes that `ChartData::series` (`crates/oxml-chart/src/lib.rs:233`) is currently `Vec<(String, Vec<f64>)>`, leaving no place to specify per-series line color, line width, dash pattern, marker style or native Word/Excel trendlines:
1. `series_shape` (`crates/oxml-chart/src/lib.rs:1374`) can only pick a flat palette color by index, with no per-series override for color, line width (`pt`), dash style or markers (`<c:marker>`). In ChartML, `<c:marker><c:symbol val="none"/></c:marker>` (explicitly hiding markers) is semantically distinct from omitting `<c:marker>` (inheriting Word's default).
2. There is no typed `<c:trendline>` representation on chart series for linear or polynomial (`order 2..=6`) fits.
3. Both `<c:marker>` and `<c:trendline>` have strict OOXML `xsd:sequence` positions inside `CT_LineSer` / `CT_ScatterSer` / `CT_BarSer` (`spPr`, then `marker`, then `dPt`/`dLbls`/`trendline`), and violating child order makes Word/PowerPoint refuse the file.

## Spec reference

- `docs/hld/05-drawingml-model.md`, "Chart model and serialization".
- `docs/hld/09-charts-spec.md`, "Series styling, markers and trendlines".
- `docs/hld/10-bindings-spec.md`, "Chart authoring API".
- `docs/hld/15-build-and-toolchain.md`, "SemVer and release process".

## Approach

Concrete types live in `crates/oxml-chart/src/lib.rs` and are re-exported by `rdocx` and `rpptx` (no new crate, trait or generic parameter):
1. **Series styling types**:
   - `pub enum MarkerSymbol { None, Circle, Square, Diamond, Triangle, Plus, Star, X, Dash, Dot, Auto }` (`as_str()`/`parse()`)
   - `pub enum LineDash { Solid, Dash, Dot, DashDot, LongDash, SysDash, SysDot }` (`as_str()`/`parse()`)
   - `pub struct MarkerStyle { pub symbol: MarkerSymbol, pub size_pt: Option<u8>, pub color: Option<RgbColor> }` (validated `size_pt` in `2..=72` per ECMA-376 `ST_MarkerSize`)
   - `pub struct SeriesStyle { pub color: Option<RgbColor>, pub line_width_pt: Option<f64>, pub line_dash: Option<LineDash>, pub marker: Option<MarkerStyle> }`
   - `pub enum Trendline { Linear, Polynomial(u8) }` (validated `order` in `2..=6` per ECMA-376 `ST_Order`)
   - `pub struct ChartSeries { pub name: String, pub values: Vec<f64>, pub style: Option<SeriesStyle>, pub trendline: Option<Trendline> }`
2. **Compatibility choice on `ChartData` (`Q-S962-06`)**:
   - Option A (additive): keep `ChartData::series: Vec<(String, Vec<f64>)>` for existing callers and add `pub series_styles: Vec<Option<SeriesStyle>>` + `pub trendlines: Vec<Option<Trendline>>` (or a `pub styled_series: Vec<ChartSeries>` field), preserving 100% source compatibility with existing `0.17.0` callers.
   - Option B (clean breaking replacement ahead of `0.18.0`/`0.16.0`): replace `ChartData::series` with `Vec<ChartSeries>` plus `ChartSeries::new(name, values)` convenience constructor, matching Issue #457 item 6 cleanly across `oxml-chart`, `rdocx`, `rpptx`, `rdocx-py` and `rpptx-py`.
3. **Strict `xsd:sequence` serialization & parse**:
   - Emit `<c:spPr>` (using `SeriesStyle` color, line width in EMUs `pt * 12_700`, `a:prstDash`), then `<c:marker>` (only when `marker` is `Some`. `MarkerSymbol::None` emits `<c:marker><c:symbol val="none"/></c:marker>`), then `<c:trendline><c:trendlineType val="linear|poly"/>[<c:order val="N"/>]</c:trendline>` in exact OOXML `CT_LineSer` / `CT_ScatterSer` / `CT_BarSer` child order.
   - Claim `<c:marker>` and `<c:trendline>` on parse so round-tripping never duplicates elements.
   - Honour per-series color, line width, dash and marker visibility in native `oxml-chart` rendering (Word computes trendline fits on open, and native rendering draws linear/polynomial least-squares fit or documents native scope cleanly).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Per-series style, marker (`None` vs absent) and trendline | `oxml_chart::authored_chart_parts`, `rdocx::Document::add_chart`, `rpptx::Slide::add_chart`, `rdocx-py`, `rpptx-py`, native chart renderer | `oxml-chart` owns XML parse/write, schema order and series shape assembly | Author, XML schema order, round-trip reopen, native render |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `MarkerStyle` (`MarkerSymbol::None` vs `marker: None`) | `marker: None` emits no `<c:marker>` element. `marker: Some(MarkerStyle { symbol: MarkerSymbol::None, .. })` emits `<c:marker><c:symbol val="none"/></c:marker>`. `size_pt` outside `2..=72` returns validation error | ECMA-376 Part 1 `CT_Marker` / `ST_MarkerSize` (`2..=72`), Issue #457 item 6 | Local XML test comparing absent marker vs `MarkerSymbol::None` vs `MarkerSymbol::Circle` |
| `Trendline` (`Linear` vs `Polynomial(order)`) | `Linear` emits `<c:trendline><c:trendlineType val="linear"/></c:trendline>`. `Polynomial(2)` emits `<c:trendline><c:trendlineType val="poly"/><c:order val="2"/></c:trendline>`. `Polynomial(1)` and `Polynomial(7)` return validation error. Rejected on unsupported kinds (e.g. Pie/Doughnut) | ECMA-376 Part 1 `CT_Trendline` / `ST_Order` (`2..=6`), Issue #457 item 7 | Local XML + schema-order + validation refusal test |
| `xsd:sequence` order | Inside `c:ser`: `idx`, `order`, `tx`, `spPr`, `marker`, `dPt`, `dLbls`, `trendline`, `errBars`, `cat`/`xVal`, `val`/`yVal`, `smooth` | ECMA-376 Part 1 `CT_LineSer`, `CT_ScatterSer`, `CT_BarSer` | Local element-index ordering assertions across Line, Scatter and Bar charts |

## Dependency readiness

- `Depends on`: `F-X414` (pending, approved). Both extend `ChartData` and `crates/oxml-chart/src/lib.rs`.
- Approved in topological order after `F-X414` (`Q-S962-06` answered). Implementation waits for `F-X414` completion.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Line/Scatter chart with per-series color, `line_width_pt: Some(2.5)`, `line_dash: Some(LineDash::Dash)` | Emits `a:ln w="31750"` + `a:prstDash val="dash"` + `srgbClr` inside `c:ser/c:spPr`, overrides palette color cleanly | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_series_style_emits_color_width_and_dash_in_sppr` | Hash harness unchanged |
| A2 | Two series: one with `marker: None`, one with `MarkerSymbol::None`, one with `MarkerSymbol::Circle` `size_pt: Some(6)` | First omits `<c:marker>`, second emits `<c:marker><c:symbol val="none"/></c:marker>`, third emits symbol + `<c:size val="6"/>` + `spPr`. `size_pt = 1` or `73` fails | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_series_marker_distinguishes_none_symbol_from_absent` | Round-trip produces zero duplicate `<c:marker>` |
| A3 | Series with `Trendline::Linear` and `Trendline::Polynomial(3)` | Emits `<c:trendline>` after `<c:marker>` and before `<c:cat>`/`<c:xVal>`. `Polynomial(1)`, `Polynomial(7)` and Pie chart trendline fail validation | `oxml-chart`, `rdocx`, `rpptx`, Python | `chart_series_trendline_emits_in_schema_order_and_validates_order` | Round-trip produces zero duplicate `<c:trendline>` |
| A4 | Cross-binding authoring in `rdocx`, `rpptx`, `rdocx-py` and `rpptx-py` | All four surfaces accept per-series styling, markers and trendlines and produce valid packages | `rdocx`, `rpptx`, `rdocx-py`, `rpptx-py` | Binding tests in `rdocx`, `rpptx` and Python test suites | `mypy --strict` + `stubtest` + SemVer review ahead of `F-X321` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | `marker: None` vs `MarkerSymbol::None` vs `MarkerSymbol::Diamond` on Line and Scatter | Distinct XML presence vs `val="none"` vs styled marker | Collapsing `MarkerSymbol::None` into omitting `<c:marker>` |
| C2 | Combined `spPr` + `marker` + `trendline` on Line, Scatter and Bar charts, then save and reopen | Strict `xsd:sequence` element order preserved with zero duplicate children on round-trip | Emitting `<c:trendline>` before `<c:marker>` or failing to claim parsed `<c:marker>`/`<c:trendline>` |
| C3 | Invalid `Polynomial(1)`, `Polynomial(7)`, `size_pt = 0`, `line_width_pt = -1.0`, trendline on Pie | Explicit validation error before writing XML | Silently clamping or writing schema-invalid order values |

## Rejected alternatives

- **Accepting raw XML strings for markers and trendlines**: rejected because typed structs prevent `xsd:sequence` violations and invalid `ST_Order`/`ST_MarkerSize` values.

## Test plan

**Test gate**: `integration` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | integration | `chart_series_style_emits_color_width_and_dash_in_sppr` (`crates/oxml-chart/src/lib.rs`) | Exact `spPr` width, dash and RGB color |
| local scoped | integration | `chart_series_marker_distinguishes_none_symbol_from_absent` (`crates/oxml-chart/src/lib.rs`) | Absent vs `symbol="none"` vs styled marker + bounds check |
| local scoped | integration | `chart_series_trendline_emits_in_schema_order_and_validates_order` (`crates/oxml-chart/src/lib.rs`) | Schema child order, linear/poly XML, order bounds and Pie refusal |
| final sprint | bindings + semver | `rdocx-py`/`rpptx-py` tests, `mypy --strict`, `cargo publish --dry-run` | Full binding + SemVer parity ahead of `F-X321` |

## HLD impact

- `docs/hld/05-drawingml-model.md` (document typed `SeriesStyle`, `MarkerStyle` and `Trendline` serialization)
- `docs/hld/09-charts-spec.md` (document per-series styling, markers and trendlines)
- `docs/hld/10-bindings-spec.md` (document `ChartSeries` / series styling API across Rust and Python)

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`): enforce `xsd:sequence` order and round-trip preservation without duplicate children.
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): breaking vs additive choice settled in `Q-S962-06` ahead of `F-X321` (`0.18.0`/`0.16.0`). verify `cargo publish --dry-run` and SemVer checks.
- **WASM or PyO3 bindings** (`docs/hld/10-bindings-spec.md`): verify `wasm32-unknown-unknown` build and Python `.pyi` stubs.
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): maps Issue #457 items 6 and 7 cleanly.

## Hash harness

Expected to be unchanged across all 49 entries.

## Implementation checklist

- [x] Add `MarkerSymbol`, `LineDash`, `MarkerStyle`, `SeriesStyle`, `Trendline` and `ChartSeries` in `crates/oxml-chart/src/lib.rs`.
- [x] Apply `Q-S962-06` decision on `ChartData` and update `authored_chart_parts` and `series_shape`.
- [x] Claim and serialize `<c:marker>` and `<c:trendline>` in strict `xsd:sequence` order across Line, Scatter and Bar charts.
- [x] Wire re-exports and bindings across `rdocx`, `rpptx`, `rdocx-py` and `rpptx-py`.
- [x] Add tests, update HLDs, run `/microscope F-X415 --working` and `/verify --scoped F-X415`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-06 | `F-X415` A1 to A4, `F-X321` | Keep `ChartData::series: Vec<(String, Vec<f64>)>` backwards-compatible and add optional parallel/companion fields (`styled_series: Vec<ChartSeries>` or `series_styles`/`trendlines`) (Option A, additive) vs replacing `ChartData::series` with `Vec<ChartSeries>` (with `ChartSeries::new(name, values)`) cleanly as part of the `0.18.0`/`0.16.0` minor bump in `F-X321` (Option B, Recommended for a clean single series representation matching Issue #457 item 6). | Answered 2026-12-11 by user: Recommended (Option B, replace `ChartData::series` with `Vec<ChartSeries>` plus `ChartSeries::new(name, values)` ahead of `F-X321`). |
