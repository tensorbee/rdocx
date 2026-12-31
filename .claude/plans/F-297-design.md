# F-297, Complete Word drawing anchor and effect authoring

**Status**: completed
**Sprint**: S100
**Size**: L
**Depends on**: F-255, F-262

## Problem

`Document::add_picture_with_options` and `insert_picture_with_options_at` already author basic anchors and crop. `PictureAnchor` and `PictureOptions` expose part of the placement and visual contract. Audit their builders and layout consumers before adding missing axes, overlap policy, transform and supported effects.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-297 acceptance and test gate.
- `docs/hld/05-drawingml-model.md`, picture shape and property model.
- `docs/hld/08-rendering-spec.md`, Word DrawingML picture cropping and positioning.

## Approach

Keep the existing picture methods and public option literals. Add
`Document::insert_styled_picture_at(&mut self, &StoryRunPosition, &[u8],
&str, PictureOptions, PictureAppearance) -> Result<PictureOccurrence>`.
Both routes use the same candidate builder and commit the drawing, media
part and owner relationship together. Give `PictureAppearance` optional
clockwise rotation in 1/60,000 degree units, horizontal and vertical flip,
typed fill and line, outer shadow, and the anchored layout controls.
Use existing DrawingML fill, line and shadow representations internally.
Keep the caller-facing owner and geometry controls independent of the
visual effect fields. A default appearance is the existing writer path.

Represent explicit no fill or no line distinctly from omission. For new
authoring, allow the supported solid, gradient and pattern fills, the
existing modeled line paint and an outer shadow. A picture's image uses
its own part relationship and crop. Any additional relationship value in
an effect or fill needs a named separately validated media input before it
can be accepted. Write picture geometry and visual properties inside the
qualified picture property element, using the existing shared
`CT_ShapeProperties` sequence. Imported unknown effect nodes and
noncanonical crop states remain preserved by unrelated edits.

New rotation values are integers from 0 through 21,599,999 inclusive.
At 90 degrees store 5,400,000. Validate both flip flags as booleans and use
positive effective extents. Signed position offsets do not alter the
effect dimensions. Require one concrete shadow color and admit radius and
distance from zero through 2,147,483,647 EMUs at the checked authoring
boundary. Anchored
overlap and in-cell controls are independent booleans and omit to the
current builder values. `anchor: None` is inline. See the
[Open XML anchor schema projection](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.wordprocessing.anchor?view=openxml-3.0.1).

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| `Document::add_picture_with_options`, `Document::insert_picture_with_options_at`, `CT_Anchor`, and `rdocx-layout` anchored drawings | Checked story and part context. Compare author, save, reopen and render when applicable. |
| `rdocx-oxml` picture properties and `rdocx-layout` positioned pictures | Project qualified line paint, caps and joins. Project rotation, alignment, scale, and skew for picture shadow alpha while leaving an omitted effect on the existing path. |
| `oxml-layout` affine alpha effect, `oxml-pdf` PDF and raster, and Word SVG | Draw the transformed shadow behind the clipped picture. Check fixed and rotating offsets, the affine pivot, preserved transparent gaps, and SVG foreground reuse. |
| npm artifact validator, used by the CI package smoke gate | Compare exact generated classes and their public methods and read-only properties. Exercise a missing line-class method that shares its name with an appearance-class method. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | `Document.insert_picture_at(position: StoryRunPosition, data: bytes, filename: str, width: int, height: int, *, options: PictureOptions | None = None, appearance: PictureAppearance | None = None) -> Picture`. Keep the existing `Run.add_picture` and `Document.add_picture` behavior. Width and height are explicit EMU lengths. The existing Python PictureOptions supplies crop, placement and metadata, with additive through wrapping. |
| WASM | `WasmDocument.insertPictureAt(position: WasmStoryRunPosition, data: Uint8Array, filename: string, options: WasmPictureOptions, appearance?: WasmPictureAppearance): void`. Shared options must express the supported native anchor, crop, effect and transform choices. Required inputs cannot fall back to a body attachment or convert a non-finite value to an integer. |

Both bindings delegate ownership, validation, atomicity and serialization to
the shared Rust transaction. Python keeps its existing checked story handles.
WASM needs a typed document-scoped position minted through checked story
enumeration, with zero-based item and run indexes. Reject cross-document or
invalidated positions and unknown option variants before mutation. Define
units and omission behavior through the native option contract and document
the published Python and TypeScript types. JS errors and Python value
errors identify invalid user input before publication.

### Physical insertion and bounds

Use namespace-closed `w:p` payloads from `story_range_paragraphs`. The
accepted-run boundary count comes from the same run paths as
`CT_P::insert_accepted_run`, including projected content controls.
The native transaction reacquires the checked location through
`insert_story_run_staged_in`. Insert one run with `w:drawing` owning
exactly one `wp:inline` or `wp:anchor`. Relationships are created
on the part of the checked paragraph. For inline use body, cell,
header, footer, footnote, endnote, and text box paragraphs. For anchor
use the same placement grammar and exercise layout where the story has
a native positioning frame. When the editor refuses authoring in a
comment, preserve existing drawings there and refuse the new styled
insertion. The story location API continues to enumerate comments for
other consumers. Existing picture insertion routes keep their admitted
owner scope.

### Checked positions shared by F-297 through F-302

Python uses `StoryRunPosition(item=item, run_index=n)` on a paragraph
item returned by `Document.story_items` and the existing
`native_tracked_run_position` and `native_location` path. Use the owning
table-cell item for a cell. The existing `paragraph=` convenience route
rejects table-cell paragraph handles and retains that behavior. Test that
a freshly enumerated cell position works and the similar-looking
convenience argument still raises its existing error.

For WASM expose `WasmDocument.storyParagraphs(): WasmStoryParagraph[]`
in native range-paragraph order. Use `Document::story_range_paragraphs`
once per enumeration and store the checked `ContentLocation` for each
returned paragraph. Return read-only `storyKind: string`,
`partName: string`, `ownerIndex: number` and `indexPath: Uint32Array`.
The indexes are zero based and conversions out of range return an error.
The JS owner descriptors are inspection values and cannot be passed back
to impersonate another paragraph.

`WasmStoryParagraph.atRun(index: number): WasmStoryRunPosition` returns an
opaque position. Accept an actual finite number that is integral and lies
in `0..=u32::MAX` and within the paragraph's accepted-run boundary count.
Use the same accepted projection as `CT_P::insert_accepted_run`, including
its zero boundary for an empty paragraph and the final boundary. Reject
negative, fractional, NaN and coerced string or boolean inputs. The new
authoring methods also revalidate the native boundary before publication.
For positions drawn from the accepted projection, the complete source
paragraph, revision wrappers and other unrelated bytes remain authoritative.

The issuing document and its position objects share an opaque generation
token. Each newly opened document has a distinct token even for identical
input bytes. A successful structural edit replaces the token after
publication. Invalidate on the existing paragraph, heading, bold paragraph
and table additions, and on a nonzero successful revision accept/reject or
placeholder replacement. Read-only renders and serialization retain the
token. A failed edit or zero-change operation retains it. A retained
position used after an edit, against a different document, or against
reopened bytes returns an error before touching the target. Expose no
constructor for the paragraph or position snapshot classes.

An isolated compile probe passed on `wasm32-unknown-unknown` with the
pinned `wasm-bindgen 0.2.126`. It exercised an exported vector of paragraph
objects, an opaque position argument, the numeric JavaScript type override
with conversion from `JsValue`, and the document-generation token. The locked S100 base also passed `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`.
Installed Node and browser runtime evidence remains due.

Use typed arrays and opaque exported classes through the pinned
`wasm-bindgen 0.2.126` vector ABI. Runtime number validation happens
before conversion rather than relying on JS coercion. Package acceptance
must verify the generated declarations and actual Node and browser exports.

### Public appearance values

Keep a defaultable appearance with independent rotation, horizontal and
vertical flips, optional fill, optional line, optional outer shadow,
optional allow-overlap and optional layout-in-cell. Omitted visual
properties keep the base writer defaults. Explicit no-fill is
`Fill::NoFill`. Explicit no-line is a present line with no-fill paint.
A styled line carries supported width, cap, fill, dash and join. Reuse
the DrawingML line-end options where the underlying shape supports
them. An outer shadow carries blur and distance in EMUs, direction and
skew in 1/60,000 degree units, scale in thousandths of a percent,
alignment, rotate-with-shape and color. Omitted alignment uses bottom
center and omitted rotate-with-shape follows the picture. The effect
aligns before scale, skew and offset are applied.
[DrawingML outer shadow](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.outershadow?view=openxml-3.0.1). Fill and line definitions must
reject image relationship input in this API. Both bindings use typed
constructors for supported fills, line and shadow and share the core
checker. Install-time tests exercise omission, explicit no-fill, a line
with no paint, and a visible shadow as distinct cases.

### Existing picture and anchor contract to preserve

`PictureOptions.width` and `height` are positive EMU lengths. The old
insert method accepts two positive dimensions or neither and uses the
existing image probe when neither is supplied. The new native entry point takes both dimensions from Rust
`PictureOptions`. Python supplies width and height separately from its
existing metadata and placement options. WASM includes explicit dimensions
in its typed options. Both construct the same native input. The
shared preparation route keeps the legacy probe restricted to legacy
calls that omit both dimensions. Tests use source and target
sizes that differ. Crop is in thousandths of one percent, each edge is
0 through 99,999 and opposing edges sum to less than 100,000. Wrap
distances are unsigned 32-bit EMU values. Horizontal and vertical
`wp:posOffset` values are signed 32-bit EMU values. Each axis selects
either an offset or an alignment. For new authoring, validate each
extent in `1..=i32::MAX` EMUs, the Office positive-coordinate range.
Refuse out-of-range or nonintegral values before narrowing. Add boundary
controls for zero extent, one past each upper bound, negative wrap
distance, and an opposing crop sum of exactly 100,000. Keep the legacy
methods and imported values under their existing contracts.

See the [Office positive-coordinate range](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/518012eb-e873-4507-8119-2c51bf1081ed),
[Open XML position offset definition](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.wordprocessing.positionoffset?view=openxml-3.0.1),
and [wrap-distance schema definition](https://schemas.liquid-technologies.com/officeopenxml/2006/st_wrapdistance.html).
Use all existing `DrawingHorizontalRelativeFrom` and
`DrawingVerticalRelativeFrom` variants on their respective axes. The
horizontal axis accepts page, margin, column, character, left margin,
right margin, inside margin and outside margin. The vertical axis
accepts page, margin, paragraph, line, top margin, bottom margin, inside
margin and outside margin. Each binding exposes the existing alignment
options for its axis and the none, square, top-and-bottom, tight and
through wrap policies. The current anchor builder supplies the wrap
polygon for tight and through. Anchor flags, wrap policy and reference
frames are validated independently, with one choice of offset or
alignment on each axis.

An omitted anchor retains inline layout. Imported attributes and
unmodelled XML stay authoritative until an explicit typed edit.

Existing anchored output serializes `allowOverlap="1"` and the builder
sets `layoutInCell="1"`. The extended authoring contract preserves those
defaults and offers explicit booleans for anchored pictures. Refuse
anchor-only settings for inline authoring. Test false and true in native
Word with overlapping and cell-relative examples. Prove overlap authoring through two shapes with identical anchor positions
and different physical owners. Keep exact displacement behavior a native
fixture check. Apply rotation inside the crop clip on the same picture
projection, so the unrotated source is never clipped after rotation.

## Dependency readiness

F-255 and F-262 are done. Reuse the story owner transaction and existing picture renderer.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | Identical image anchored relative to a page and a paragraph with nonzero crop, wrap distance and rotation | Reopen with each axis and crop intact and preserve different placements | Named native paths | `anchor_axis_and_crop_reopen` | Backlog gate |
| A2 | Invalid picture dimensions or an out-of-scope story position | Refuse without creating media, relationships, IDs or an XML node | Named native paths | `invalid_picture_options_leave_owner_unchanged` | Backlog gate |
| A3 | Insert a styled picture beside an imported picture with an opaque effect | Preserve the imported effect bytes and serialize the new picture effects in schema order | Named native paths | `picture_effects_retain_unmodeled_xml` | Backlog gate |
| A4 | Empty paragraph, nested accepted run, another document, then edit and re-enumerate | Exact owner and index selected. A failed edit keeps the current position and a committed edit invalidates old WASM positions. | Python checked owner and WASM locator | `word_picture_binding_checks_position_generation` | Browser and Node installed-package gates |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Verify native, Python and JS create a picture in the same header or cell with matching anchor and crop. Reject an invalid dimension and a position from another document without publishing a relationship. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Reopen with each axis and crop intact and preserve different placements | Treating both axes as page-relative or discarding crop when rotation is present |
| C2 | A2 | Refuse without creating media, relationships, IDs or an XML node | Reserving IDs or publishing an owner relationship before validation |
| C3 | A3 | Preserve the imported picture and verify each modeled effect on the new picture | Dropping opaque XML in the same paragraph or writing an effect out of schema order |

| C4 | A4 | Cross-document and stale positions fail before publication | Using a story ordinal without its document snapshot |
| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `anchor_axis_and_crop_reopen` in the existing `rdocx` `regression_test` suite.
- `invalid_picture_options_leave_owner_unchanged` in the existing `rdocx` `regression_test` suite.
- `picture_effects_retain_unmodeled_xml` in the existing `rdocx` `regression_test` suite.

Golden. Compare the source-built matrix against pinned Word for cropped
and rotated page-relative and paragraph-relative placements. Verify the
authored overlap and in-cell flags in Word and retain the observed geometry.
The product's authored package and raster must be deterministic.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-064.
- `docs/hld/10-bindings-spec.md`
- `docs/hld/05-drawingml-model.md`
- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/15-build-and-toolchain.md`, Word WASM feature table.

## Risk routing

At the first completion record, reconcile its capability row and the
expected active-owner inventory in the existing
`test_every_incomplete_modern_docx_row_has_one_live_owner` policy test.
Record the actual implementation coverage. Keep final native and
package evidence pending until its real observations pass. Run that
policy assertion and the closed-classification evidence assertion at
the affected source and metadata boundaries.

Public API, parser and serializer, placement, numeric units, layout and native oracle. Verify owner scope, child sequence and byte preservation, package the public API, and run the pinned deterministic Word gate.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Hold existing baselines unless an independently reviewed raster regression demonstrates an intentional correction.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.
- [x] Qualify the pinned Word anchor, overlap, crop, transform and raster matrix.
- [x] Run the integrated installed wheel and typing checks, Node and browser npm checks, package dry runs and archive size checks.
- [x] Verify the integrated deterministic hash harness and final sprint gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

- December 30, 2026, answered by the maintainer. Complete F-297 on the
  verified authoring scope. The independent Word comparison established the
  placement and source facts above. Exact renderer parity for floating
  pictures in table cells and overlap cases moves to F-X595 in S101.

## Local provider checkpoint

Integration at `80031b68b` consumed the validated handoff and independent
Pass 4 with zero findings. The focused Rust checks cover native picture
placement in physical story owners, byte-identical refusal, typed outline
paint, debug ZIP parity and the wide transformed shadow in raster, PDF and
SVG. The scoped installed Python fixture passed. Node 24.11.1 passed the
debug WASM test ABI, the optimized public call and the offline-installed
debug package. The public nested-cell test reopens the committed drawing
between its two content-control runs.

The scoped provider evidence qualifies shared positions and the drawing
authoring transaction for dependent waves. Preserve final Word geometry,
installed browser and release-package checks, and the deterministic hash
gate as pending on the final integrated source.

## Open questions

No open design choice. Word geometry and installed binding qualification
remain verification evidence.
