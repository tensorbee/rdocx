# Current Sprint, S100

**Milestone**: M24, Modern DOCX authoring completeness.

**Goal**: Complete Word authoring for drawings, charts, diagrams, and embedded
content at valid story insertion points. Verify package ownership, preservation,
and deterministic rendering against the pinned Word references. Qualify packed
RGB page output for native previews. Align the public CI badge with pushes
to main. Ship
new Word authoring in Rust, Python and WASM in this sprint.

## Spec references

- `docs/hld/04-opc-and-packaging.md`, for relationship ownership, embedded
  bytes, part reachability, and cleanup.
- `docs/hld/05-drawingml-model.md`, for shared drawing types, Word anchors and
  wrappers, text-box fallback, and source preservation.
- `docs/hld/08-rendering-spec.md`, for anchored drawings, effects, chart and
  diagram projection, and page raster output.
- `docs/hld/09-charts-spec.md`, for typed chart models and the native shared
  chart rendering contract.
- `docs/hld/10-bindings-spec.md`, for the Python and WASM authoring contracts.
- `docs/hld/12-testing-strategy.md`, for pinned Word differential,
  round-trip, and deterministic rendering evidence.
- `docs/hld/15-build-and-toolchain.md`, for the CI badge and release evidence.
- `docs/hld/14-development-backlog.md`, for each story's dependencies and
  acceptance gate.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-297 | Complete Word drawing anchor and effect authoring | L | done | - |
| F-298 | Shapes, text boxes, groups, and connectors in Word | L | done | - |
| F-299 | AlternateContent, VML, and SVG compatibility authoring | L | done | - |
| F-300 | Charts at arbitrary Word insertion points | M | done | - |
| F-301 | SmartArt and diagram authoring in Word | L | done | - |
| F-302 | Embedded objects, icons, and alternative-format parts | M | done | - |
| F-X438 | Qualify direct RGB page rendering for native previews | M | in-progress | codex |
| F-303 | Drawing and embedded-content layout completion | L | in-progress | codex |
| F-X593 | Scope the README CI badge to main pushes | S | in-progress | codex |
| F-X594 | Diagnose and recover cancelled native SemVer checks | M | pending | - |

## Sequencing note

F-297 establishes anchor and effect authoring for F-298. F-299 then consumes
the shape and text box model for modern and transitional compatibility
branches. F-300 through F-302 also consume F-297's checked WASM positions
and can start after that provider and their other prerequisites complete. F-303 consumes the six authoring stories and gates their
integrated layout. F-X438 qualifies the additive raster path on existing
laid-out pages independently of that sequence. It is the S100 story for
[PR #462](https://github.com/tensorbee/rdocx/pull/462). Review the patch
against the packed RGB and PNG comparison gates below. F-X593 covers the
README main-push CI badge. F-X594 is carried to S101 with maintainer approval
because cancelled compatibility jobs cannot supply the signed evidence
required for release qualification. Schedule changes to
shared Python wrappers and stubs, the WASM export module, and the installed
package CI checks in separate waves when their files overlap.

## S100 F-297 scope decision

The maintainer approved completing F-297 on the verified authoring scope
on December 30, 2026. The pinned Word fixture confirmed page-relative and
paragraph-relative placement with crop and rotation, physical owners, and
the authored overlap and in-cell flags. Existing rendering differences in
cell origins and overlap displacement are tracked separately as F-X595 in S101.
The rest of the S100 verification contract applies in full.

## Definition of done for this sprint

- Source-built Word fixtures reopen with the expected geometry, story and part
  ownership, and supported drawing, chart, diagram, and compatibility choices.
- The integrated drawing page meets the declared geometry and deterministic
  raster thresholds against the pinned Word oracle. Embedded content retains
  its exact bytes and owners through round trip and leaves no orphan on removal.
- F-X438 documents the packed RGB contract and reproduces decoded PNG pixels
  at matched settings. It covers invalid input and the pinned Poppler checks
  and records time and allocations separately from document layout.
- F-X593 verifies the main-push badge and its matching Actions link.
- The new Word authoring APIs pass public Python and WASM package tests, with
  matching reopened object ownership and deterministic render checks.
