# F-X432, all aspects, pass 1

**Reviewed**: working tree based on `e805ab69f`. Four files, 125 additions
and 23 removals. The worker plan matches the revised canonical plan.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Acceptance evidence

- A1. The macOS Word constructor clones the normal database once and
  checks both application locations in order. An absent, unreadable or
  partial standard bundle leaves ordinary fonts available and does not
  suppress checking the user installation. The allowlist is limited to
  the specified Office font files. The existing bundled database and
  PowerPoint's ordinary system constructor stay separate. Word's
  deterministic and caller-only constructors are unchanged. Existing
  caller byte and embedded face priority and exact-family-first alias
  fallback use the same resolver. Cambria Math comes from the approved
  Cambria collection and is covered by the paired evidence. See
  `crates/oxml-layout/src/font.rs:1619`, `:3045` and `:4600`,
  `crates/rdocx-layout/src/engine.rs:5140`, and
  `docs/hld/08-rendering-spec.md:3776`.
- A2. The local before and after receipts share input digest
  `9369e34ce5919a6b0781efd2f9326c8d7569b390d165fef16c9d47174b54c6ec`.
  Both system-font views change Carlito and Caladea to Calibri and Cambria
  while retaining Arial and Times New Roman. Both bundled PDF digests stay
  identical. The recorded after-binary digest matches the built CLI. The
  separate collection control finds Cambria Math only in system-font
  outputs. The pinned benchmark control selects Calibri in both views.
  These checks prove the local source choice and deterministic control
  required by `.claude/plans/F-X432-design.md:107` and `:124`.
- Reviewed the passed discovery, caller and embedded priority, and cache
  tests from the worker's scoped evidence. The synthetic discovery test
  discriminates absent sources, non-allowlisted files and mutation of the
  underlying shared database. Scoped Clippy for both changed crates and
  the rdocx-layout no-default-features check passed. Independently checked
  the provider checkpoint is an ancestor and the diff has no whitespace
  errors. See `crates/oxml-layout/src/font.rs:9224` and
  `.claude/plans/F-X432-design.md:98`.
- The test removes its temporary directory before evaluating the staged
  result. No F-X432 staging directories remain. The four compact JSON
  receipts hold digests, PDF face and page observations, and the preserved
  ordinary glyph-positioning failure. The latter belongs to F-X433.

## Qualification boundaries

The revised scope retains Mac Office discovery and byte-identical bundled
controls in S99.1. The full Mac corpus family-match and visual-score
qualification belongs to F-X437 in S99.2. Windows Arial and Symbol
qualification belongs to F-X439 in S114. Archive and final integrated
verification follow the applicable sprint gates.
