# F-301, SmartArt and diagram authoring in Word

**Status**: completed
**Sprint**: S100
**Size**: L
**Depends on**: F-219, F-220, F-255, F-297

## Problem

Word drawing parsing already reads diagram-drawing relationships and projects group fallback through `rdocx-oxml::drawing`. The typed SmartArt producer in `crates/rpptx/src/diagram.rs` supplies a reference for data, layout, colors and styles. Word needs its own story-scoped package authoring route.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-301 acceptance and test gate.
- `docs/hld/05-drawingml-model.md`, shared DrawingML and diagram variants.
- `docs/hld/04-opc-and-packaging.md`, typed part graph and preservation.

## Approach

Share the schema implementation for `CT_DiagramData`,
`CT_DiagramLayoutDefinition`, `CT_DiagramStyleDefinition`,
`CT_DiagramColorsDefinition`, `CT_DiagramDrawing` and their public value types
in the approved `oxml-drawing::diagram` module. Instantiate those definitions
for Word in that module and keep the released nominal definitions and
`DGM_NS` path in `rpptx_oxml::diagram` from the same source. The Word and
PowerPoint types have separate identities and use the same XML schema,
parsers and writers. Keep `DiagramRelationshipIds` and its exact XML
remapping in the PowerPoint format facade. Its inherited-scope parser
remains an internal consumer of `graphic_frame.rs`. The separate
`CT_DiagramData::remap_drawing_relationship` implementation moves with
the shared data model. It rewrites the relationship ID in the data
model's drawing extension. The Word writer allocates that ID in the
physical story's relationship table.

Share neutral namespace scope and normalized attribute extraction through
the existing DrawingML namespace module. Preserve explicit default
namespace resets, unqualified attribute handling, ordered namespace
output, and existing Strict and Transitional matching behavior. Keep
format-specific prefix policy with each writer. The shared module uses
DrawingML and lower-layer primitives. Verify the extraction separately with
the existing schema, alias and exact-remap controls and deterministic hash
harness. The release check also verifies the PowerPoint definitions against
the published default and all-features API baselines.

`Document::insert_diagram_at(&mut self, &StoryRunPosition, &DiagramSpec)
-> Result<DiagramOccurrence>` and
`Document::set_diagram_node_text(&mut self, &DiagramOccurrence, &str, &str)
-> Result<DiagramOccurrence>`. `DiagramSpec` carries validated ordered
nodes and connections, layout and style selectors, and color values.
Create the owning drawing and its four role relationships in one candidate.
Write `dm`, `lo`, `qs` and `cs` on `dgm:relIds` for the data,
layout, quick style and colors, respectively. Write a fifth relationship
of type `diagramDrawing` from the same physical story part. Store its
ID in the data part's `dsp:dataModelExt/@relId`. Resolve the cache through
the story owner used to reach the data part. Add a header control in
which the same ID in the main document targets a chart. Qualify the
Word layout consumer's cache lookup with owner-scoped identity as well
as the package writer. Both the authoritative and cached parts must
resolve on native reopen.
Reject unknown node IDs, duplicate IDs, unsupported layout choices and absent
or ambiguous role relationships without publishing changes. The setter changes
text only at the selected node, with unknown imported extensions retained.
Build an editable template from a checked Word diagram occurrence or
from caller-supplied parts. Expose
`DiagramTemplate::from_parts(CT_DiagramData, CT_DiagramLayoutDefinition,
CT_DiagramStyleDefinition, CT_DiagramColorsDefinition, CT_DiagramDrawing)
-> Result<DiagramTemplate>`. Verify one recognized layout family,
required quick-style and color part types, and an unambiguous
point-to-cache mapping before returning a template. A template keeps the admitted layout definition, quick
style, colors, and the cache's structural shape mapping. It owns
parsed values, with no source paths or relationship IDs carried into
the destination. The native Basic Block List
template pinned below is the reference for the initial list-family
evaluator. The shared type constructor supports caller-authored
layout, quick-style and color definitions in that qualified family.
Validate the complete model and cached shape mapping and allow the
corresponding editable slot counts. A preset name by itself does not
qualify a layout program.
Keep unsupported imported diagrams readable and preserved. Native
ownership tests cover body and header and each other accepted drawing
story under the F-297 owner check. A stale source, comment position,
or unqualified model refuses before package mutation.

Each `DiagramSpec` supplies an owned `DiagramTemplate`, width and
height in positive EMUs, and an ordered nonempty list of caller keys
and node text. Each key is unique, case-sensitive and nonempty.
Use the template's data order and typed connections to model the
selected topology, with deterministic drawing and model IDs. For
the template route the input node count must match its qualified
editable slots. Strictly resolve each slot to one data model point
and one or more cache text shapes. Retain ancillary points and
connections. Build the cached drawing at the template's own logical
extent and scale it through the existing Word drawing transform.
When replacing node text, update the selected data point and every
corresponding cached shape in one candidate. Reuse the shared
node-text edit for the data model. Keep the old node/shape mapping
unchanged, copy opaque siblings literally, and refuse missing or
ambiguous cache mapping. An identical text replacement is a no-op.

The existing PowerPoint native corpus pins one resource each for list,
hierarchy, cycle, relationship, matrix, and pyramid. Keep those paths
qualified as they are. The Word template reader consults its own role
and layout validation. Test a renamed or unrecognized layout with
otherwise equivalent parts so a family name cannot qualify it.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| Word story writer, `extract_diagram_drawing_rel_id`, `parse_diagram_drawing`, and the existing native diagram renderer | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | `Document.insert_diagram_at(position: StoryRunPosition, diagram: DiagramOptions) -> DiagramOccurrence` and `Document.set_diagram_node_text(occurrence: DiagramOccurrence, node_id: str, text: str) -> DiagramOccurrence`. The diagram value must cover native data, layout, colors and styles. |
| WASM | `WasmDocument.insertDiagramAt(position: WasmStoryRunPosition, diagram: WasmDiagramOptions): WasmDiagramOccurrence` and `WasmDocument.setDiagramNodeText(occurrence: WasmDiagramOccurrence, nodeId: string, text: string): WasmDiagramOccurrence`. Each token identifies the physical owner and diagram drawing in its issuing document. |

Use the F-297 checked story position contract in both bindings. Use the
same Rust transaction from native, Python and WASM. Test positions from a
different document or an old generation and verify that an invalid input
leaves the serialized DOCX unchanged. Add
`Document::diagrams(&self) -> Result<Vec<DiagramOccurrence>>` and
`Document::diagram_template(&self, &DiagramOccurrence) -> Result<DiagramTemplate>`.
Expose `diagrams` and `diagram_template` in Python and `diagrams` and
`diagramTemplate` in WASM. Return an owned immutable template that
can be passed to another document. Occurrences remain scoped to the
issuing document. Python `DiagramOptions` and `WasmDiagramOptions`
take an owned template, two positive integer EMU dimensions and
ordered pairs of key and text. Bindings also expose
`DiagramTemplate.from_parts(data, layout, quick_style, colors, drawing)`
and `WasmDiagramTemplate.fromParts(data, layout, quickStyle, colors, drawing)`
with five byte inputs. Route each through the corresponding shared typed
part parser before template validation. Require one complete XML root
of the named role, with bound namespaces, well-formed attributes and no
trailing elements. The XML bindings preserve admitted opaque typed-part
children and refuse malformed inputs before returning a template.
A differently ordered layout and distinct color values are part of the
source-built authoring control. Keep unknown imported values opaque on
read. Absence or wrong role of a required part prevents a new template
or text edit without removing the imported drawing.

### Native Word ownership preflight

Word for Mac 16.118.1 (16.118.26121929) inserted Basic Block List from the
native gallery. In the saved body fixture the data model references
`rId8`, which resolves in `word/_rels/document.xml.rels`. In the header
fixture the data model references `rId6`, which resolves to the diagram
drawing in `word/_rels/header2.xml.rels`. In that fixture the main
document's `rId6` resolves to a chart. Neither package has a
data-part relationship item for that cached drawing. The body fixture's
layout is `urn:microsoft.com/office/officeart/2005/8/layout/default`,
its quick style ends in `/quickstyle/simple1` and its colors end in
`/colors/accent1_2`.

The local fixtures are under `target/s100-word-reference/`.
`s100-native-smartart-list.docx` has SHA-256
`27c254c436db39bf928409d026b66a2e922afccdcb3816d6b63c71fcb02422eb`.
The header fixture's first save is
`s100-native-header-smartart-first-save.docx`, SHA-256
`c6ec9cda0f5fad439d425461f262a8ae02794b29be6636e4c1018ef7da87aa21`.
Its second save is `s100-native-header-smartart.docx`, SHA-256
`b17e7848bc3335670e3be627e8d350f9a6501a445f4cac6ff0f4eebbf76459e2`.
The four role references and the cache relationship agree across saves.
The modern comment editor disables the SmartArt command while a
comment draft has focus. Preserve imported comment payloads and refuse
new SmartArt there. These observations qualify ownership in the body
and header. Editing,
fallback geometry, and the remaining authoring inventory are pending.

### Native Word node-edit preflight

The native before and after files in `target/s100-word-reference/`
retain all four structural role relationships and a stable data and
cache shape identity when a populated list node's text changes.
A cache `dsp:sp/@modelId` names the presentation point. Its
`dgm:prSet/@presAssocID` points at the authoritative data point's
`modelId`. Use this qualified mapping to select the cached text.
Compare the byte identities of the layout, quick style and color parts
across the operation. Each remained unchanged in the native probe.

`s100-native-smartart-node-before.docx` has SHA-256
`0eb3690521089894b9916f891964a38b6199c03a43b5abd2dd45929918c5ad18`.
`s100-native-smartart-node-after.docx` has SHA-256
`b087c18f18cc7b9b76ecd287ad14fa3d27c01ed477eb30245a198b76aff8faa7`.
The local receipt records the point and shape identities. Library
authoring and rendering parity remain verification gates.

### Existing consumer preflight

The pre-move control
`duplicated_smartart_remaps_the_complete_diagram_relationship_graph`
passed at the S100 base using the exact integration test. Retain the
same test after extraction. Include the existing raw relationship
preservation and namespaced XML controls before running Word authoring.

## Dependency readiness

F-219, F-220 and F-255 are done. The typed diagram model exists in the PowerPoint format crate. The approved shared module and source-move parity evidence are required before Word authoring uses it.

F-297 provides the checked WASM position API. Its verified implementation
checkpoint is required before this binding consumer starts.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | A pinned Word template adopted into a new document with distinct node text, a layout definition, quick style, colors and cached drawing | Native reopen, correct owner relations and deterministic fallback geometry | Named native paths | `word_diagram_author_reopen_edit` | Backlog gate |
| A2 | Known data edit alongside an unfamiliar extension payload | Retain extension bytes and update only the modeled data and dependent drawing | Named native paths | `word_diagram_preserves_unknown_extension` | Backlog gate |
| A3 | A requested relation target belongs to another story or has wrong content type | Refuse without publishing a partial diagram graph | Named native paths | `word_diagram_rejects_invalid_role_graph` | Backlog gate |
| A4 | Existing PowerPoint diagram parts with source-defined prefixes and owned relationship identifiers | Old import paths remain callable, and untouched bytes and exact relationship rewrites agree before and after the move. | PowerPoint model and shared model | Existing diagram regressions and deterministic hash harness | Byte-identical source-move control |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Use both bindings to add and edit the same representative two-node diagram. Compare the native graph and reopened fallback, and retain an unsupported extension through an unrelated supported edit. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Native reopen, correct owner relations and deterministic fallback geometry | Saving only the cached drawing or confusing the color and style targets |
| C2 | A2 | Retain extension bytes and update only the modeled data and dependent drawing | Regenerating every imported diagram part from a reduced model |
| C3 | A3 | Refuse without publishing a partial diagram graph | Validating target names without validating graph roles |

| C4 | A4 | Source-move output matches the old implementation | Rebinding aliases, remapping unrelated attributes or silently normalizing opaque XML during extraction |
| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_diagram_author_reopen_edit` in the existing `rdocx` `regression_test` suite.
- `word_diagram_preserves_unknown_extension` in the existing `rdocx` `regression_test` suite.
- `word_diagram_rejects_invalid_role_graph` in the existing `rdocx` `regression_test` suite.

Differential. Source-built Word SmartArt must reopen, render and preserve unsupported extensions like a pinned native Word reference.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-068.
- `docs/hld/10-bindings-spec.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/05-drawingml-model.md`
- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

At the first completion record, reconcile its capability row and the
expected active-owner inventory in the existing
`test_every_incomplete_modern_docx_row_has_one_live_owner` policy test.
Record the actual implementation coverage. Keep final native and
package evidence pending until its real observations pass. Run that
policy assertion and the closed-classification evidence assertion at
the affected source and metadata boundaries.

Public API, crate boundaries, multi-part parser and writer, native diagram rendering. Check relationship ownership, deterministic output, package publication and unknown-data preservation.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Imported corpus should remain unchanged outside separately validated intentional drawing fixes.

## Local provider checkpoint

Standalone extraction `68d340f9d` retained the public PowerPoint import
paths and exact remapping. The existing 13 SmartArt cases and exact
PowerPoint graph remap passed, and all 49 deterministic hashes matched.

Integrated Word source `2a983c470` preserves the reviewed editable
list authoring implementation. Independent Word authoring Pass 3
reported zero findings. Focused native and installed Python and npm
cases exercised physical relationships, edited node text and cached
drawing, alternate layout and colors, and failure atomicity.

Word recognized distinct header and table cell diagrams from the
alternate binding template. Exact Python and browser outputs reproduce
the Word-observed package parts. Receipt SHA-256 `a4a04ff024e98fc5aaf942d752d413976f717ad44c09cca7f49cf4a6740ab2d4`.
The header collision control confirms that the native renderer reaches
the local cache even when the main chart has the same relationship ID.

The provider supports dependent layout work. Final integrated native,
workspace, deterministic output, browser and package checks remain due.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.
- Q-S100-02, answered by the maintainer. Move the existing SmartArt models
  into `crates/oxml-drawing/src/diagram.rs` and keep the PowerPoint-facing
  import paths. Word and PowerPoint both consume the shared module.

## Open questions

No open maintainer decision. Verify each qualified native template and
the authored data and cache edits at reopen before accepting native
rendering parity.
