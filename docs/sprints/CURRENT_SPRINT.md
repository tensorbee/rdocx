# Current Sprint, S97

**Milestone**: X cross-cutting work, fillable PDF forms and Word compatibility.

**Goal**: Complete opt-in fillable PDF export for Issue #381 and qualify the
moved-comment Word round trips for Issue #446.

## Spec references

- `docs/hld/03-architecture.md`, for PDF backend boundaries, note ownership,
  and Word comparison and resolution.
- `docs/hld/08-rendering-spec.md`, for page geometry, ordinary header and
  footer frames, PDF font resources, tagging and archival output.
- `docs/hld/10-bindings-spec.md`, for Word form and comment-thread contracts
  and the Rust, Python and CLI export surfaces.
- `docs/hld/12-testing-strategy.md`, for native Word and SDK acceptance,
  deterministic output and PDF conformance evidence.
- `docs/hld/14-development-backlog.md`, for the seven story contracts,
  dependencies and test gates.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X242 | Form control geometry and AcroForm field model | L | done | - |
| F-X243 | Field appearance streams, full-font resources and conformance | L | done | - |
| F-X244 | Signature field, bindings and CLI option | M | in-progress | codex |
| F-X425 | Resolve Word round-trip preservation for moved comment threads | M | in-progress | codex |

## Sequencing note

Rows are listed in dependency order, not by F-ID.

- Complete F-X242 before F-X243, then F-X244. The layout and field model
  supplies the PDF writer, which supplies the signature field and export
  option. S95.4 provides Word form creation and filling inputs.
- F-X425 uses the completed F-X292 work and has no in-sprint dependencies.

## Carried work

On 2026-12-18 the user selected the shortest release path, superseding the
original S97 scope decision in Q-S97-01. These three stories remain pending
in S98 with their approved acceptance criteria intact. Use the Word
version available on the implementing machine and record its build.

- F-X423 needs the original seven frame inputs for Issue #424. The tall
  header control passed. The six edge cases and explicit-text footer still
  require their original inputs and the 0.5 pt acceptance checks.
- F-X424 needs a Word-saved document with two physical references to one
  normal footnote for Issue #430. Pending and resolved comparison outputs
  still require Word and SDK qualification.
- F-X426 needs the original comparison pair, a sanitized equivalent or an
  equivalent versioned reporter run for Issue #453. Both accept and reject
  outcomes still require Word qualification.

## Definition of done for this sprint

- Issue #381 passes the full acceptance matrix in `SPRINT_PLAN.md`. Verify
  field types, page rectangles, names, tooltips, current values, widget
  appearances, font coverage, PDF/A and PDF/UA. Confirm that the opt-in
  reaches Rust, Python and `rdocx convert` and ordinary output stays byte
  identical. Fill, save and reopen in Acrobat Reader and Preview, and
  verify that Reader offers the empty signature field for signing.
- For Issue #446, verify reply graphs and anchors after Word saves moved
  documents and untouched controls. Obtain explicit acceptance for any
  exact normalization shared by both.
- Complete the scoped story checks and independent microscopes, then
  pass integrated verification, the deterministic hash harness and the
  independent sprint review.
