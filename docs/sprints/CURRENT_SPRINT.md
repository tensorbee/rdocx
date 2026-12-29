# Current Sprint, S99.2

**Milestone**: X, cross-cutting Word interoperability and release preparation.

**Goal**: Qualify the integrated Word and PowerPoint source for the next
release, including the npm WASM packages. Continue benchmark ranking and
additional native qualification in later sprints.

## Spec references

- `docs/hld/04-opc-and-packaging.md`, structural and package interoperability.
- `docs/hld/08-rendering-spec.md`, Word layout, comparison output, and revision views.
- `docs/hld/10-bindings-spec.md`, Python and WebAssembly bindings.
- `docs/hld/15-build-and-toolchain.md`, unified release process and hosted evidence.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X433 | Fix remaining conversion failures and clean pagination | L | pending | - |
| F-X434 | Improve tracked PDF markup fidelity | L | pending | - |
| F-X435 | Produce redlines that reopen in Word | L | pending | - |
| F-X436 | Expand comparison coverage with verified custody | L | pending | - |
| F-X437 | Qualify the integrated benchmark candidate and leaderboard rank | M | pending | - |
| F-X438 | Qualify direct RGB page rendering for native previews | M | pending | - |
| F-X457 | Qualify Times New Roman table metrics in Mac Word | S | pending | - |
| F-X460 | Wrap overlong uninterrupted Word text | M | pending | - |
| F-X468 | Honor Word's Latin ligature settings | M | pending | - |
| F-X544 | Package the Word and PowerPoint WebAssembly bindings for npm | M | done | - |
| F-X590 | Preserve ordered revision equations and improve Word markup layout | M | done | - |
| F-X591 | Prepare Word and PowerPoint release candidates with npm WASM packages | L | done | - |

The wave records active public release acceptance. Previously integrated
feature source is included in the release snapshot and the integrated review.
Its private implementation and benchmark records remain in the original
sprint history.

## Work deferred to later sprints

| F-ID | Next sprint | Reason |
|------|-------------|--------|
| F-X433 | S102 | Carry remaining benchmark acceptance for the integrated conversion work. |
| F-X434 | S102 | Carry remaining benchmark acceptance for the integrated markup work. |
| F-X435 | S102 | Carry remaining native redline acceptance. |
| F-X436 | S102 | Carry remaining native comparison acceptance. |
| F-X437 | S102 | Continue benchmark ranking and qualification in the benchmark sprint. |
| F-X438 | S100 | Complete remaining native preview qualification. |
| F-X457 | S102 | Continue the benchmark font metrics investigation. |
| F-X460 | S102 | Preserve the separate worktree and finish its review later. |
| F-X468 | S102 | Complete the remaining native ligature evidence. |

## Release preparation

The candidate includes the Word, shared OOXML, and PowerPoint source as a
public snapshot based on the previous public release history. Local package
checks cover `v0.19.0` and `rpptx-v0.17.0`, including both WASM carriers.
The integrated verification and build-only rehearsal are recorded in
`AS_BUILT.md`. Publication follows sprint close under the release workflow.

## Definition of done for this sprint

- Reconcile the retained feature plans, scoped tests, independent reviews, and
  delivery records. Record the reason and next sprint for carried work.
- Complete the integrated verification and independent sprint review on the
  score-free candidate. Keep application compatibility evidence tied to its
  producer and preserve any unverified claims as pending.
- Complete final-source hosted build-only rehearsal for the CLI, Python, and
  npm WASM artifacts. Inspect both npm packages and installation paths.
- Close the sprint through `/close-sprint` after the final gate. The separate
  `/release` approvals and publication checks follow. Publish the shared and
  PowerPoint family before Word, which depends on its shared crates.
