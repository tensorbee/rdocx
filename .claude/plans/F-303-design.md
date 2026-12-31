# F-303, Drawing and embedded-content layout completion

**Status**: completed
**Sprint**: S100
**Size**: L
**Depends on**: F-297 through F-302

## Problem

Independent object writers do not prove combined layout across all Word story owners. `Document::layout_deterministic`, `AnchoredDrawing`, and renderer projections need a single composed validation for authored drawings, charts, diagrams, text boxes, icons and compatibility choices.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-303 acceptance and test gate.
- `docs/hld/08-rendering-spec.md`, Word anchored drawing placement and deterministic raster output.
- `docs/hld/12-testing-strategy.md`, native Word differential provenance.

## Approach

Use the existing public layout and renderer entry points with a combined source-built DOCX. Project known authored object metadata from each owner into the existing layout and provenance types. Extend renderer paths only where independent fixtures demonstrate a missing or incorrect projection. Retain the deterministic font baseline and avoid adding public render entry points.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| `Document::layout_deterministic`, native drawing placement, rendered PDF, page raster, source ranges and accessibility projection | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | Exercise Python composition with the new S100 story authoring methods and existing `Document.to_pdf()` and serialization APIs. Use existing inspection or diagnostics for owner and source checks. Use the native inspection checks on the DOCX emitted by the installed binding for the owner and metadata observations. |
| WASM | Exercise the same matrix with new `WasmDocument` authoring and existing `toDocxBytes()`, `fromBytes()` and `toPdf()`. Validate the installed Node and browser entry points and the published TypeScript shape. Rendering retains its existing feature and font conventions. |

F-303 adds no new binding signature in this design. The composed cases
exercise the exact signatures agreed in F-297 through F-302. Use their
shared checked placement contract and existing PDF and DOCX APIs.

### Integrated fixture and environment

Use document-owned drawings in the body, a nested table and separate
header and footer instances, plus a note and a text box for the supported
nested cases. Pin a distinct source label, an alternative-text/decorative
case and owner-relative placement for each class. Collect bounds in points,
story and package identities, drawing stacking order and the raster at
matched DPI. Test hidden or unsupported fallback branches as preservation
cases separately from the visible authored graph.

Mac Word 16.118.1 build 16.118.26121929 is present on the working host.
That is a potential producer identity. Native fixtures, render settings,
fonts, matched DPI and source hashes are still due. Define the composed native
gate with equal page count, owner and reading-order assertions, a maximum
1 pt error on declared object bounds, and per-page luminance SSIM of at
least 0.99 at 150 DPI. Reuse any stricter already specified control for
the corresponding object. These are the S100 composed fixture's declared
tolerances, not observations. Compare Rust, Python and WASM deterministic
outputs with the same bundled fonts and normalized package identities.
An absent native Word export leaves the native gate pending. Where the existing HLD
names a different approved producer or threshold for a fixture, qualify
the intended producer and tolerance before claiming agreement. Use the
same independently produced observations for Python and browser WASM
outputs from the composed fixture.

## Dependency readiness

F-297 through F-302 are pending. Each must reach completed through its scoped provider checkpoint before this final consumer starts.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | Grouped shape, textbox, chart, diagram and icon, using two physically distinct stories | Distinct render positions, correct drawing stacking, correct source ownership and accessible metadata | Named native paths | `word_composed_objects_preserve_layout_sources` | Backlog gate |
| A2 | Modern and legacy fallback compared under validated selectors and pinned fonts | Render accepted geometry within the declared Word tolerances and produce repeatable output | Named native paths | `word_composed_compatibility_is_deterministic` | Backlog gate |
| A-B1 | Equivalent authored input across Rust, Python and WASM | Author the shared fixture in Rust, Python and browser or Node WASM. Compare reopened object inventory, story ownership and deterministic render observations. Add at least one explicitly wrong owner case and one distinct render placement. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Distinct render positions, correct drawing stacking, correct source ownership and accessible metadata | Matching pixels while assigning all objects to the body or losing the text-box story |
| C2 | A2 | Render accepted geometry within the declared Word tolerances and produce repeatable output | Using a compatibility wrapper as a second visible shape or relying on host fallback fonts |

| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_composed_objects_preserve_layout_sources` in the existing `rdocx` `regression_test` suite.
- `word_composed_compatibility_is_deterministic` in the existing `rdocx` `regression_test` suite.

Golden. The complete drawing page must match the pinned Word oracle within the declared 1 pt and 0.99 SSIM bounds. Record native fixture provenance with the final gate.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-070.
- `docs/hld/10-bindings-spec.md`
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

Layout, shared semantics, deterministic raster and native oracle. Compare actual authored, reopened and rendered outputs and use the full integrated hash harness.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Any existing baseline delta requires a separately reviewed, attributed behavior change. Keep the control outputs until the new oracle confirms the difference.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

## Open questions

The authoring provider checkpoints and composed Word oracle passed. Rust,
installed Python, and the packaged WASM consumers in Node and Chrome
agreed on the authored package and deterministic render.
