# F-299, AlternateContent, VML, and SVG compatibility authoring

**Status**: completed
**Sprint**: S100
**Size**: L
**Depends on**: F-298

## Problem

`add_text_box_to_story` privately builds one modern and VML pair. The checked picture and watermark APIs have separate authoring flows. Callers need a typed compatibility choice for supported shapes, text boxes, watermarks and SVG images.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-299 acceptance and test gate.
- `docs/hld/05-drawingml-model.md`, Word DrawingML and legacy projections.
- `docs/hld/04-opc-and-packaging.md`, relationships and unmodelled XML.

## Approach

Retain existing writer defaults. Add a typed `DrawingCompatibility`
selector on the F-297/F-298 and watermark authoring routes. It chooses
`ModernOnly` or `ModernWithFallback`. Omission preserves the behavior
of the existing caller. Use the native schema wrapper even when
there is no optional legacy representation. The WordprocessingShape and
WordprocessingGroup extensions use a run-owned AlternateContent choice and
a legacy picture fallback for admitted compatibility requests. Keep the
namespace-resolvable choice for both modes. The default rich root box
keeps its existing fallback. Choice-only WPG was confirmed in Word and
remains the default for groups and connectors. An explicit required
fallback for either kind is refused. For an explicit supported shape fallback, emit the one
modeled choice before the modeled legacy fallback. Declare the required
choice prefix where it actually resolves.

For SVG, Office uses a raster image in the ordinary `a:blip` and a
separately related SVG image in the `asvg:svgBlip` extension. Write a
validated PNG preview into the ordinary image slot and retain the SVG
relationship in the extension. Both modes require that fallback preview
for this SVG path. Preserve that relationship layout when the author
opts out of an optional VML fallback. See
[WordprocessingML extensions](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/6aaf2ba5-6974-4560-9982-3fcd7fead7cb),
[WordprocessingShape](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1ba79d37-c640-41dc-ba4e-9180ed31651e),
[WordprocessingGroup](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d97ae943-93d6-47ff-a261-6fca341fc5a8),
and [Office picture extensions](https://learn.microsoft.com/hu-hu/openspecs/office_standards/ms-odrawxml/7e1f1524-1569-4aa2-a6c9-aab2d855bd48).

Use the existing Word text-box DrawingML/VML pair as the first control.
For shapes and watermarks, the corresponding typed modern and legacy
producers must agree on the shared placement and paint properties that
each producer actually supports. The admitted shape is an unrotated rectangle
with explicit, untransformed solid sRGB fill and a positive basic solid
sRGB outline. It uses an unaligned page-relative anchor with no wrap
distances or layering overrides. Explicit rich horizontal text boxes
reuse the existing paragraph producer and support inline placement or
the same bounded page anchor. Refuse flipped text.
For SVG use the authored SVG and a caller-provided, decodable single-frame
PNG preview in either mode. Associate both assets with the physical part
receiving the picture. Reject unsupported pairs before altering any owner or relationship.
Imported wrappers keep their original unknown branches and order during
unrelated edits. Generated wrappers use the new typed contract and expose
no raw wrapper input.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| Story picture and shape insertion, text-box and watermark authoring, `parse_alternate_content`, modern and legacy consumers | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | Expose the compatibility mode as a typed optional setting on the new Python picture, drawing and watermark routes where supported. Omission uses the native default. A caller can explicitly request a modeled fallback with no raw wrapper input. |
| WASM | Expose the same optional compatibility selector on the corresponding `WasmDocument` methods. Document each supported modern or compatibility value in the npm TypeScript API. Missing fallback data and an unknown mode must produce a JS error before mutation. |

Use F-297's checked story position contract in both bindings. Each
binding delegates authoring and publication to the same Rust transaction.
Test positions from a different document or old WASM generation. Verify
malformed option objects fail without changes to the document. The entry points and selector rules below define the public contract.

### Public selector and scoped edits

Add an optional selector to the new F-297 appearance and F-298 drawing
values, retaining their call signatures. Existing add-picture, text-box
and watermark methods keep their defaults. Add
`Document::insert_svg_picture_at(&mut self, &StoryRunPosition, svg: &[u8],
preview_png: &[u8], PictureOptions, PictureAppearance) -> Result<PictureOccurrence>`
and matching `insert_svg_picture_at` in Python and
`insertSvgPictureAt` in WASM. Data inputs are bytes in Python and
`Uint8Array` in WASM. Width and height follow the F-297 binding
convention. The paired route requires both byte inputs and accepts only
the indicated media identities. An explicit mode never removes the
PNG image from the ordinary blip.

Add `Document::set_drawing_fallback_at(&mut self, &ContentLocation,
ordinal: usize, DrawingFallback) -> Result<()>` for a modeled
replacement of one existing fallback. The Python route takes an owned
paragraph story item and zero-based drawing ordinal. WASM takes a
`WasmStoryParagraph` and ordinal. Resolve the accepted occurrence
before reading its compatibility branch, and reject offsets outside the
qualified paragraph. Within a run, retained drawing siblings retain their
physical order even when they share the same typed child boundary. Only a
supported rectangle or box fallback with matching payload kind can replace
that branch. A box fallback must have one VML textbox and one Word text
story. It must correlate uniquely with retained
source in the checked paragraph. Replacement values use the existing typed
shape and rich text-box inputs and must agree with the existing transform.
The edit touches only the rectangle's explicit fill and outline values or
the modeled Word story inside the legacy textbox. Other attributes,
producer types, comments and compatibility choices keep their literal
source in its original order. Unmodeled markup inside the requested
story replacement causes refusal. Reopened typed stories remain editable
with their rich run formatting and qualified Word names. The VML story
opening determines the effective Word namespace for the replacement.
Do not expose raw wrapper XML.

Expose text and image watermark compatibility on additive
`set_compatible_text_watermark_for` and
`set_compatible_image_watermark_for` methods. Use the existing
`set_drawingml_*_watermark_for` parameter lists plus the selector.
Bindings take the section index, header variant, and same typed text or
image options, with EMU sizes. Return an ordinary error for a stale or
unsupported owner, unrepresentable required fallback, or invalid
input. Publish both branches and any owner-local relationships together.
Explicit paired text uses the Word `_x0000_t136` type with the admitted
0.5 opacity. A conflicting external type in the physical header refuses
the new branch. Explicit paired image authoring admits a decodable
single-frame PNG. Its original image stays on the modern blip. The
fallback uses an owner-local PNG with its original straight color samples
and per-pixel alpha multiplied by the requested opacity. Modern-only
and older watermark routes keep their existing inputs and defaults.
The paired modern occurrence participates in ordinary picture inventory.
Use the dedicated watermark setter to resize or replace an exact
source-qualified pair. Ordinary pictures elsewhere stay editable.

### Compatibility matrix to qualify

| Subject | Modern route | Compatibility route | Discriminator |
|---------|--------------|---------------------|---------------|
| Shape | Typed Word DrawingML shape | Admitted typed VML shape | Distinct fill and outline colors and matching geometry |
| Text box | DrawingML with an internal rich Word story | VML text box using the corresponding content | Two paragraphs with distinct run styles |
| Watermark | Existing section-owned DrawingML authoring | Admitted section-owned legacy projection | Identities for separate first and default headers |
| SVG image | SVG relationship in the physical owner | Explicit raster preview in the same owner | Different preview bytes and a foreign relationship with the same apparent ID |

Qualify the generated output with the modern native Word reference and
the pinned compatibility renderer before accepting parity.

### Native fallback preflight

The local Word text-box chart fixture has a run-owned drawing choice
and VML picture fallback. A derived compatibility control changes
only the choice's supported namespace requirement to a test namespace
unknown to Word. Both inputs reopened in Word for Mac 16.118.1
(16.118.26121929) with identical chart text and identical page rasters
at 150 DPI using Poppler 26.01.0. This isolates compatibility selection.
The separate library-authored and legacy-renderer checks remain due.

`s100-word-textbox-legacy-control.docx` is retained under
`target/s100-word-reference/` with SHA-256
`fbb1ad76e29fd851a53efbd6f70776d434b1a9289f32c57d9e39f0889ecbb18a`.

### Native SVG owner preflight

Word for Mac saved the generated SVG in a document header with the
PNG target on `a:blip/@r:embed` and the SVG target on the nested
`asvg:svgBlip/@r:embed`. Both IDs resolve through that header's
relationship table. The original DOCX and exact part receipt are local.
The source reference is `s100-native-header-svg.docx` with SHA-256
`54467c4d74897e7bdff85936575088df251834059aa454ed0c9b0ebd34e08a75`. This checks native owner and packaging
behavior. Authoring, reopen and render comparisons remain due.

## Dependency readiness

F-298 passed its local provider checkpoint before F-299 started.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | SVG picture whose SVG and preview bytes are visibly different but the same geometry | Modern and fallback select the intended content under the same owner | Named native paths | `word_alternate_choice_and_fallback_same_owner` | Backlog gate |
| A2 | Imported AlternateContent with unfamiliar choice edited through a supported typed fallback | Retain the unsupported choice, preserve choice order, and write the modeled payload in its required slot | Named native paths | `word_legacy_projection_preserves_unknown_sibling` | Backlog gate |
| A3 | Explicit fallback requested for a choice with no supported projection | Refuse atomically or use the approved typed fallback policy | Named native paths | `word_fallback_requires_modeled_payload` | Backlog gate |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Use the same SVG and fallback bytes from both bindings and native. Inspect modern and fallback targets, verify physical owner scope, and prove that encoding rejects a missing fallback and preserves imported unknown branches. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Modern and fallback select the intended content under the same owner | Pointing the fallback at SVG or reusing a relationship from another part |
| C2 | A2 | Retain the unsupported choice, preserve choice order, and write the modeled payload in its required slot | Replacing the imported wrapper or sorting child choices |
| C3 | A3 | Refuse atomically or use the approved typed fallback policy | Emitting empty or dangling fallback markup |

| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_alternate_choice_and_fallback_same_owner` in the existing `rdocx` `regression_test` suite.
- `word_legacy_projection_preserves_unknown_sibling` in the existing `rdocx` `regression_test` suite.
- `word_fallback_requires_modeled_payload` in the existing `rdocx` `regression_test` suite.
- `word_fallback_repeats_styled_edits_in_physical_namespace_scope` and
  `word_paired_watermark_resize_guard_uses_physical_header_owner` in that suite.

Round-trip. Every choice and fallback pair must be schema ordered, relationship complete and accepted by pinned modern and compatibility oracles.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-066.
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

Public API, parser and serializer, compatibility modes, XML ordering and several render consumers. Verify both native choice and compatibility selection, unknown-content preservation, and exact part reachability.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Existing imported and default writer paths should stay unchanged.

## Local provider checkpoint

Integrated source `13e78c817` preserves the reviewed compatibility
implementation. Nine focused Rust cases passed, with exact installed
Python tests and typing, Node WASM and the installed npm API. The fourth
independent microscope pass reported zero findings.

Word and LibreOffice selected the intended SVG or PNG and the modeled
rectangle paint. Both native renderers observed the matching text color
and image opacity in the paired watermark controls. The exact wheel
reproduced the ZIP parts in the native-tested inputs. Its receipt
SHA-256 is `3284083465e36845dee00073b3c85b40bb3ce76c196bec33461c46deb1a42cd9`.
The installed Chrome control exercised successive fallback edits and
picture insertion around a paired watermark. Its receipt SHA-256 is
`e7ba80d784fd1a22a28c62767ca15827332936a61a90f5ec29ae7c9bdef9bc97`.

The compatibility authoring contract is ready for dependent layout
work. Final integrated native, browser, package, workspace, and
deterministic output checks remain pending.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

## Open questions

No open scope decision. Native and compatibility output comparison
remains verification evidence.
