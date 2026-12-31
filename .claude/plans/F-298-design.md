# F-298, Shapes, text boxes, groups, and connectors in Word

**Status**: completed
**Sprint**: S100
**Size**: L
**Depends on**: F-253, F-297

## Problem

`add_text_box_to_story` creates a plain text box in one append call. Imported shapes and groups already reach layout via `CT_Shape` and `CT_GroupShape`. The native authoring surface lacks typed rich text, group and connector construction at a checked story boundary.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-298 acceptance and test gate.
- `docs/hld/05-drawingml-model.md`, shared shape properties and text.
- `docs/hld/04-opc-and-packaging.md`, part ownership.

## Approach

Keep `add_text_box_to_story(&StoryId, &str, TextBoxOptions) -> Result<()>`
behavior. Add `Document::insert_drawing_at(&mut self, &StoryRunPosition,
DrawingOptions) -> Result<()>` sharing the F-297 checked drawing transaction.
The new typed value has Shape, TextBox, Group and Connector alternatives.
Shape uses typed DrawingML preset geometry and paint, TextBox owns ordered
Word paragraphs and runs, and Group owns an ordered child list plus its
local and child coordinate frames. Connector preserves its geometry and
local endpoint references. All use F-297's compatible placement semantics.
An attached end uses the sibling preset site after child flips and rotation.
A free end keeps its point from the submitted transform. A grouped straight
connector can span one collapsed axis. Point connectors are refused.
Root connectors keep the positive wrapper and transform extents. The
Word wrapper controls the painted span of a root connector. Bent
connector presets require two positive dimensions in the existing Word path
evaluator.

Use the existing `CT_Shape` and `CT_GroupShape` render projections. Family
wrappers own Word-specific shape, group, connector and text-box markup. A
connector may be free at an end, or reference a unique caller key and
connection-site index on a shape in the same authored group. Map keys to
reserved drawing IDs before writing, use the geometry's admitted connection
sites, and reject duplicate keys or missing targets before package
publication. A caller key is never serialized as a guessed drawing ID.

Keep group children in input order. Require positive group and child
coordinate extents and allow signed offsets. Reuse the existing nesting
bound used by the native group reader. The empty admitted rich text box
carries one empty paragraph. Retain rich run order, text, allowed breaks
and styles. Read-time preservation of existing imported unknown text box
blocks is separate from authoring new typed paragraphs.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| `Document::add_text_box_to_story`, shared DrawingML shape properties, WordprocessingDrawing parser and renderer | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | `Document.insert_drawing_at(position: StoryRunPosition, drawing: DrawingOptions) -> None`. Expose the typed shared payload for plain shapes, rich text boxes, groups and connectors. Use existing Python paragraph/run types or their value equivalents for rich text and keep supported group children in input order. |
| WASM | `WasmDocument.insertDrawingAt(position: WasmStoryRunPosition, drawing: WasmDrawingOptions): void`. Expose typed value constructors for the same native variants, including rich text and connectors. Reject children of an unsupported type and endpoints outside the submitted drawing before the owner changes. |

Use F-297's checked story position contract in both bindings. Each
binding delegates authoring and publication to the same Rust transaction.
Test positions from a different document or old WASM generation. Verify
malformed option objects fail without changes to the document. The payload inventory below applies to all three public surfaces.

### Public values and Word content

`DrawingOptions` carries required width and height in EMUs, optional
anchor, drawing name, description, title, decorative flag, and one
`DrawingPayload`. Use F-297's extent, offset and wrap units and validation.
Expose these payload values in all three languages.

| Value | Required and optional inputs |
|-------|------------------------------|
| Shape | Required typed preset and child transform. Optional unique endpoint key, fill, line and outer shadow. |
| TextBox | An ordered list of paragraphs, each with an optional alignment and ordered runs. Runs carry text or an explicit tab or line break, with optional bold, italic, underline, font name, size and color. An empty list writes one empty paragraph. |
| Group | A group transform with positive outer and child extents, both offsets, and ordered shape, box, connector or group children. Refuse empty groups and a ninth group on a path. |
| Connector | Required line or supported bent-connector preset and transform. Optional stroke and optional start and end. A missing end is free. An attached end carries a nonempty key and a zero-based site index within the qualified preset. |

Expose shape, box, group and connector as typed constructor values in
the existing Python module and WASM export module. No automatic string
to number conversion or use of a caller key as a drawing ID. A root
connector can only have free ends. Validate all keys in the candidate
before reserving IDs. An endpoint may resolve only against a sibling
shape within its immediate group.

For a root group, the inline or anchored Word wrapper controls placement
and outer extent, and the group transform preserves its authored offset.
For nested groups, the group transform offset positions them in their
parent child frame. Apply child flips and rotation before the parent's
independent X and Y scales. Controlled Word Mac 16.118.1 exports show
a 20 pt anchor move and a 10 pt nested move for 20 pt authored offsets
at 1:2 horizontal scale. A root DrawingML offset edit leaves the paint
unchanged.

Insert one run-owned `mc:AlternateContent` with a namespace-resolvable
choice using the appropriate Word extension. Shapes, groups and connectors
carry only the modern choice. Rich root text boxes keep their modeled
VML fallback. Shape and text box use `wps:wsp`, group uses `wpg:wgp` and nested
group uses `wpg:grpSp`. A connector uses the WordprocessingShape
connector nonvisual property branch and real DrawingML connection ends.
Use `wps:cNvSpPr` or `wps:cNvCnPr` as the branch discriminator.
A directly wrapped `wps:wsp` takes its ID from `wp:docPr`. A grouped
shape requires its own `wps:cNvPr` ahead of the nonvisual branch.
See [CT_WordprocessingShape](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/69190647-27d1-4890-8089-a8aca57becb9)
and the [WordprocessingGroup schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/fbe733bf-85e2-46f9-b548-9292b44670ce).
Keep the text box's `w:p` children in its own `w:txbxContent`.
Reuse the supported placement and owner check from F-297 and the
existing text-box compatibility wrapper. Keep unknown imported drawable
or text-box content opaque. F-299 supplies the explicit compatibility
policy without changing the F-298 signatures.

### Binding discriminators

A checked Python cell story item and a WASM paragraph snapshot must each
author a text box in that physical cell. Tests distinguish the visible
body text and the internal text box story after reopen. For connectivity,
use two group children with intentionally nonsequential caller keys.
Reorder their description without changing the indicated endpoint targets.
A standalone free connector accepts coordinates but no detached endpoint
reference. Retain old shape-text parsing for imported connector content.

## Dependency readiness

F-253 is done. F-297 passed its scoped provider checkpoint before F-298 started.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | An anchored group and a nested group under scale, with two distinct shapes and a connector | Apply wrapper placement and nested local translation, reopen in child order, and keep endpoints on the intended sites | Named native paths | `word_group_order_and_connector_identity`, `word_group_places_root_and_nested_frames` | Backlog gate |
| A2 | Rich text box with two paragraphs and different run formatting embedded in a header | Round trip the text box ownership, paragraph order and run properties | Named native paths | `word_textbox_retains_story_runs` | Backlog gate |
| A3 | Connector endpoint outside the current typed drawing tree | Refuse before mutating the owning part or IDs | Named native paths | `word_group_refuses_external_endpoint` | Backlog gate |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Author a group with a rich text box and connector from Python and JS and compare the reopened shape order, per-owner text story, geometry and endpoint references to native output. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Reopen in child order and place both endpoints on the painted sites under unequal scales | Resolving endpoints by current vector index or applying the parent scales before the child rotation |
| C1a | A1 | Anchor offsets move the root, nested offsets move through parent scale, and root DrawingML offsets round trip with unchanged paint | Moving root paint with its DrawingML offset or ignoring the nested offset |
| C2 | A2 | Round trip the text box ownership, paragraph order and run properties | Flattening rich content or moving it into the body |
| C3 | A3 | Refuse before mutating the owning part or IDs | Accepting an otherwise valid ID with the wrong owner |

| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_group_order_and_connector_identity` and
  `word_group_places_root_and_nested_frames` in the existing `rdocx`
  `regression_test` suite. `word_group_admits_free_straight_connectors_along_either_axis`
  checks both orientations after save and reopen and refuses point, collapsed
  bent, and other invalid geometry without allocating an identity.
- `word_textbox_retains_story_runs` in the existing `rdocx` `regression_test` suite.
- `word_group_refuses_external_endpoint` in the existing `rdocx` `regression_test` suite.

Differential. Public-created Word shapes must reopen with the pinned reference geometry, text story, relationships and rendering.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-065.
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

Public API, nested XML, shared rendering semantics and native comparison. Run the packaging gate and verify transform and endpoint provenance across author, reopen and render.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Preserve the existing hash baseline unless the integrated gate observes
the intentional Word group correction. With unequal parent scales, a rotated
child now rotates in group coordinates before the parent scale on each
axis. This also applies to imported drawings. The pinned Word comparison
at 144 DPI gives a 48 × 152 px fill for the rotated child where the old
projection gave 96 × 76 px. Check the corrected raster, the unchanged
placement controls, and the integrated deterministic manifest. Review any
observed manifest delta against this scope before recording a baseline.

## Local provider checkpoint

Integrated source `95861993d` preserves the reviewed worker tree for
the drawing implementation. The focused Rust tests qualify group child
order, nested and anchored placement, siblings and attached paint,
straight connector spans, rich header text, and atomic refusal before
allocating drawing IDs. Exact installed Python and npm checks, typed
Python calls, Node WASM, and scoped strict Clippy passed. The independent
third microscope pass reported zero findings.

The local Word control compares the package-authored anchored group
and attached connector against Word 16.118.1. The exact reviewed wheel
reproduced the prior rdocx-authored DOCX and rdocx raster byte for byte.
Word and rdocx matched the three painted color bounds. The successor
receipt SHA-256 is
`868290f0a4be4f234e255770e8ee1731f7fc139b32d75305ccc62623fbed03c6`.

F-299 may use the checked drawing insertion and the WordprocessingShape
or WordprocessingGroup choice. Final integrated Word comparison, wheel
and npm package gates, browser qualification, workspace verification,
and deterministic hashes remain pending.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

## Open questions

No open design choice. Qualify the extension hierarchy and native
rendering on authored output at verification.
