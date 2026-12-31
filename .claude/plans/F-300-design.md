# F-300, Charts at arbitrary Word insertion points

**Status**: completed
**Sprint**: S100
**Size**: M
**Depends on**: F-158, F-255, F-253, F-297

## Problem

`Document::add_chart` appends a body paragraph. `add_chart_after` requires a direct body paragraph. Story-scoped picture authoring already has a checked physical run boundary and a staged owning relationship.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-300 acceptance and test gate.
- `docs/hld/09-charts-spec.md`, ChartML model and editable native charts.
- `docs/hld/04-opc-and-packaging.md`, relationship ownership.

## Approach

Introduce `Document::insert_chart_at(&mut self, &StoryRunPosition,
ChartKind, Length, Length, &ChartData) -> Result<ChartOccurrence>` and an
owner-checked `set_chart_data(&mut self, &ChartOccurrence, &ChartData)
-> Result<ChartOccurrence>`. Chart kind, placement and explicit dimensions
remain unchanged by `set_chart_data`. Add
`Document::story_charts(&self) -> Result<Vec<ChartOccurrence>>` to obtain
occurrences after reopen. Enumerate the accepted story projection in
source order. Return a checked occurrence scoped
by the drawing location, its unique drawing ID, the relationship ID and
owner part. Reopen and enumerate to obtain fresh occurrences. Existing
`add_chart`, `add_chart_after`, `charts` and body legend operations retain
their current signatures and selection rules.

Split the private `add_chart_package` transaction into package preparation
and publication at the original body location or at the requested checked
story run boundary. Resolve the chart reference from the physical owner XML
and its part-local relationships, then resolve the embedded workbook from
the selected chart part. Require positive dimensions and validate both the
series and worksheet before publication. Use `authored_chart_parts` for
the editable workbook and matching caches. When data editing targets a
shared chart part, isolate the selected occurrence and its workbook before
committing. Preserve unrelated chart XML and reject a data edit where the
authored cache and workbook columns cannot be mapped without loss. Compare
a supported direct-body control and each legal related story with native
Word. Keep ordinary read or serialized preservation of imported,
unsupported chart forms outside this setter's accepted domain.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| Body chart APIs, typed story locations, ChartML cache, embedded workbook, and the Word layout chart projection | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

### Authoring placements and native evidence

Admit checked positions in body paragraphs, table cells, headers,
footers, footnotes, endnotes, and text boxes. Resolve from the actual
XML part containing the run. Table cells and text boxes inherit their
containing OPC part. Refuse comment authoring before staging. In the
modern comment editor Word disables Chart and SmartArt while the draft
has focus. Preserve imported comment content through ordinary reads
and unrelated edits.

Word for Mac 16.118.1 (16.118.26121929) saved each admitted placement.
The body and header control uses different chart directions. The
header's `rId1` points to its chart, and the main part's identically
spelled ID points to styles. The cell and text-box charts resolve from
the main part. In the text-box fixture, the modern choice and legacy
fallback both contain the same chart reference. Treat that pair as one
logical authored occurrence. When the existing story locator identifies
a paired box, update both branch references in one staged edit if a
shared chart must be isolated. Keep unselected opaque branches
unchanged when the locator cannot identify a modeled pair.

The chart-part clause identifies the main document as the explicit
relationship source. The Word header clause lists Chart among the
relationships available to that story. The Microsoft Open XML SDK
exposes chart-part collections on header and footnotes parts. The
Word-produced package establishes the lookup behavior for this API.
All seven chart parts in the placement fixtures resolve their
`c:externalData` IDs to internal workbook relationships. Each target
is a readable ZIP containing `xl/workbook.xml`.

| Local fixture under `target/s100-word-reference/` | Relationship source | SHA-256 |
|----------------------------------------------------|---------------------|---------|
| `s100-native-body-header-charts.docx` | `document.xml` and `header2.xml` | `e9a303927d6c32dd62ab9ce9d400be56971f67c5a7b357d8b97a372bc234b434` |
| `s100-native-cell-chart.docx` | `document.xml`, chart run inside a cell | `a80cce78bfd27d4e6c453a4347e8651804ed1fccfc36962712a71967b9d9d9e6` |
| `s100-native-footer-chart.docx` | `footer2.xml` | `17dd78442b1ebab68d07165f7dfdc5df5c0295c4b95b340a325bb6f077a04b8c` |
| `s100-native-footnote-chart.docx` | `footnotes.xml` | `c6dfd892f2d853d4e92f6bc94b7d59a5251bb3a8c930b8534959ce632d0024b5` |
| `s100-native-endnote-chart.docx` | `endnotes.xml` | `7dad8238da6f472dc0f1fab73cc85f5e37daac8240776745dfa2b807462cb80b` |
| `s100-native-textbox-chart.docx` | `document.xml`, both text-box compatibility branches | `9f584b9cbf0b381c7985567b0e9914d220ab0defdf1f86833922bb6b649e960b` |

The local comment control is
`s100-native-comment-placement-control.docx`, SHA-256
`ec4dfdd4d2fbb6cda2ec11d2608e6db7950e3ba6b3526520e90e89a47cc35aa1`.
It is the source document for the disabled-command observation.
Native reopen, resave, editable workbook and layout comparisons on
library-authored output remain implementation verification gates.

References: [ISO/IEC 29500 chart-part clause](https://ooxml.info/docs/14/14.2/14.2.1/),
[Word header-part clause](https://download.microsoft.com/download/e/1/4/e14fb96f-83b8-4a2a-84db-7fa8acbe061a/Office%20Open%20XML%20Part%201%20-%20Fundamentals.pdf#page=53),
[SDK header part](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.headerpart?view=openxml-3.0.1),
and [SDK footnotes part](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.footnotespart?view=openxml-3.0.1).

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | `Document.insert_chart_at(position: StoryRunPosition, chart_type: int, chart_data: object, width: int, height: int) -> ChartOccurrence`. Send chart type and data through the existing `checked_chart_inputs` conversion. Width and height use the current Python chart length conversion. Preserve `add_chart(..., after=...)` behavior. |
| WASM | `WasmDocument.insertChartAt(position: WasmStoryRunPosition, chart: WasmChartOptions): WasmChartOccurrence`. The typed options contain the chart kind, positive EMU dimensions and a `WasmChartData` value. `WasmChartData` contains the same category, ordered series and style inputs admitted by the native writer. Chart input validation must occur before the owning part or workbook can change. |

Use the F-297 checked story position contract in both bindings. Use the
same Rust transaction from native, Python and WASM. Test positions from a
different document or an old generation and verify that an invalid input
leaves the serialized DOCX unchanged. Expose the new inventory as
`Document.story_charts() -> tuple[ChartOccurrence, ...]` and
`WasmDocument.storyCharts(): WasmChartOccurrence[]`. Each binding
occurrence carries the physical owner, the chart kind, and its issuing
document snapshot. Keep the existing body inventory API.

Use the seven native chart kinds. Typed WASM chart values carry required
ordered categories and series. Series carry name, numeric values, and
optional color, line width, dash, marker, and trendline. Chart-level
options carry number format, axis titles, palette, log bases, crossing,
rounded corners, axis title, tick and legend font, and legend position.
Represent RGB as three integer bytes and font sizes and line widths in
points. Validate count agreement, finite values, single-series pie and
doughnut, finite numeric scatter categories, and the existing native
style and axis rules before publishing either the chart or workbook.

Expose `Document.set_story_chart_data(occurrence, chart_data) ->
ChartOccurrence` and `WasmDocument.setStoryChartData(occurrence, data: WasmChartData):
WasmChartOccurrence` as the owner-checked data mutation. The JS data
argument carries categories, series and the same supported styles. Explicit
appearance fields edit their selected ChartML properties. Omitted fields
retain source formatting. Ambiguous imported formatting that cannot be
edited while retaining its unrelated markup refuses atomically. Generated
chart and text properties follow the physical part's Strict or Transitional
namespace dialect. A retained property with conflicting namespace authority
or a Strict text color without an editable RGB value refuses atomically. The
existing PowerPoint data-only replacement remains unchanged. The setter
has no insertion position or dimensions. Require the same basic data fields
in both bindings. Empty or non-finite series that the native validator
rejects must fail without changing a serialized document.

## Dependency readiness

F-158, F-255 and F-253 are done. Reuse the current chart data and transaction rules.

F-297 provides the checked WASM position API. Its verified implementation
checkpoint is required before this binding consumer starts.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | Body cell and header share the same apparent relationship ID, each with different chart data | Owner-local chart resolution and matching cached and workbook values | Named native paths | `word_chart_uses_physical_story_owner` | Backlog gate |
| A2 | Body, nested table, header, footer, notes and a supported text box sent through the same story insertion route, plus a refused comment position | Application reopens valid placements with editable chart and declared data. Both box branches agree. A comment leaves serialized bytes unchanged. | Named native paths | `word_chart_reopens_supported_insertion_points` | Backlog gate |
| A3 | Invalid series data or stale position with otherwise valid dimensions | Refuse without adding parts or changing existing references | Named native paths | `word_chart_invalid_data_is_atomic` | Backlog gate |
| A4 | Two selected occurrences share one chart part before a data edit | The edited occurrence sees new series and workbook values. The other occurrence keeps its original XML and workbook bytes. | Native and both binding setters | `word_chart_edit_isolates_shared_part_and_workbook` | Editable Word reopen |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Insert contrasting editable charts into a body cell and a header using each language. Compare relationship ownership, cached values and workbook values. Reject an invalid series shape without changing serialized bytes. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Owner-local chart resolution and matching cached and workbook values | Globally routing by relationship ID or writing all relationships to document.xml |
| C2 | A2 | Application reopens valid placements with editable chart and declared data | Coercing every story to a body paragraph or treating two distinct owners as one |
| C3 | A3 | Refuse without adding parts or changing existing references | Publishing a workbook before chart data or insertion boundary validation |

| C4 | A4 | Only the selected occurrence changes | Editing the shared ChartML part and workbook in place |
| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_chart_uses_physical_story_owner` in the existing `rdocx` `regression_test` suite.
- `word_chart_reopens_supported_insertion_points` in the existing `rdocx` `regression_test` suite.
- `word_chart_edit_isolates_shared_part_and_workbook` in the existing `rdocx` `regression_test` suite.
- `word_chart_invalid_data_is_atomic` in the existing `rdocx` `regression_test` suite.

Differential. Equivalent charts at every valid insertion point must match Word package ownership and rendering.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-067.
- `docs/hld/10-bindings-spec.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/08-rendering-spec.md`
- `docs/hld/09-charts-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

At the first completion record, reconcile its capability row and the
expected active-owner inventory in the existing
`test_every_incomplete_modern_docx_row_has_one_live_owner` policy test.
Record the actual implementation coverage. Keep final native and
package evidence pending until its real observations pass. Run that
policy assertion and the closed-classification evidence assertion at
the affected source and metadata boundaries.

Public API, typed chart data, cross-consumer workbook agreement, schema placement and native oracle. Check package metadata and relationships after edit, reopen and removal.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

New authored fixtures are scoped. Existing body chart outputs should stay unchanged.

## Local provider checkpoint

Integrated source `7ac04a7f1` preserves the reviewed chart
implementation. The independent Pass 6 reported zero findings.
Focused Rust, installed Python and typing, Node WASM, and the installed
npm API passed. The direct body, related story and paired text-box
controls verify physical chart and embedded workbook relationships.

Word recognized the distinct editable header and cell charts and
produced equal print pixels after the owner-local ID substitution.
The cell edit retained the header chart and workbook bytes. The exact
wheel reproduced the Word-observed package parts. Word receipt SHA-256
`09a360252544044a615a0c388512c49daf45b5c931dac26f721d0a01147df5e9`. The installed browser package exercised the checked
position, chart graph, and combined appearance edits. Browser receipt
SHA-256 `59ec582ec470b4b7b27279daaf01e5734e571c2ad6d5d3a6380ff41ef86ea58d`.

The chart authoring provider is ready for dependent layout work. Final
integrated workspace, deterministic output, native rendering, browser
and package verification remain due.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

## Open questions

No outstanding placement or maintainer decision. Approval follows
closure of the F-297 checked position provider.
