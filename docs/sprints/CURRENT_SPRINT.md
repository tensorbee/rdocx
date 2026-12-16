# Current Sprint, S97

**Milestone**: X cross-cutting work, fillable PDF forms and Word compatibility.

**Goal**: Complete opt-in fillable PDF export for Issue #381 and qualify the four
Word acceptance gaps carried from S96.2. Confirm capacity during design,
including viewer and conformance testing and time to obtain native or reporter
inputs.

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
| F-X242 | Form control geometry and AcroForm field model | L | in-progress | codex |
| F-X243 | Field appearance streams, full-font resources and conformance | L | pending | - |
| F-X244 | Signature field, bindings and CLI option | M | pending | - |
| F-X423 | Qualify seven header and footer frame cases in Word | M | pending | - |
| F-X424 | Qualify shared footnote references across a Word save | M | pending | - |
| F-X425 | Resolve Word round-trip preservation for moved comment threads | M | in-progress | codex |
| F-X426 | Verify comparison on the original reported document pair | S | pending | - |

## Sequencing note

Rows are listed in dependency order, not by F-ID.

- Complete F-X242 before F-X243, then F-X244. The layout and field model
  supplies the PDF writer, which supplies the signature field and export
  option. S95.4 provides Word form creation and filling inputs.
- The Word follow-ups have no in-sprint dependencies. F-X423 uses the
  completed F-X288 frame work. F-X424 uses F-X272a, F-X287 and F-X421.
  F-X425 uses F-X292, and F-X426 uses F-X421. Identify the shared-footnote
  fixture and the reporter input or equivalent evidence at intake.

## Definition of done for this sprint

- Issue #381 passes the full acceptance matrix in `SPRINT_PLAN.md`. Verify
  field types, page rectangles, names, tooltips, current values, widget
  appearances, font coverage, PDF/A and PDF/UA. Confirm that the opt-in
  reaches Rust, Python and `rdocx convert` and ordinary output stays byte
  identical. Fill, save and reopen in Acrobat Reader and Preview, and
  verify that Reader offers the empty signature field for signing.
- For Issue #424, compare all seven retained cases in Word. Six frame
  edges meet the 0.5 pt bound, the explicit-text footer remains on its
  page with the expected following text flow, and the tall-header
  control passes.
- For Issue #430, retain evidence that Word saved two physical references
  to one normal footnote. Qualify pending and resolved comparison
  outputs in Word and verify note ownership and cleanup with the SDK.
- For Issue #446, verify reply graphs and anchors after Word saves moved
  documents and untouched controls. Obtain explicit acceptance for any
  exact normalization shared by both.
- For Issue #453, verify comparison and accept/reject in Word using the
  original document pair, a sanitized equivalent or an equivalent
  reporter run.
- Complete the scoped story checks and independent microscopes, then
  pass integrated verification, the deterministic hash harness and the
  independent sprint review.
