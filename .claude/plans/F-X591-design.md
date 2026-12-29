# F-X591, Prepare Word and PowerPoint release candidates with npm WASM packages

**Status**: completed
**Sprint**: S99.2
**Size**: L
**Depends on**: F-X544

## Spec reference

- `docs/hld/10-bindings-spec.md`, Packaging and WASM package exports.
- `docs/hld/15-build-and-toolchain.md`, Release process and strict native compatibility evidence.
- `.claude/commands/close-sprint.md`, integrated review and closure evidence.
- `.claude/commands/release.md`, release family contract and final approval.

## Scope and compatibility

Prepare the Word family at `0.19.0` and the shared OOXML and PowerPoint
family at `0.17.0`. Both releases include their matching CLI, Python
package, and npm WebAssembly package. The internal dependency graph makes
`rpptx-v0.17.0` the first release. No new public signature is introduced
by the version preparation itself.

Use the separate public candidate history based on already published source.
Check that the public diff and new commit history exclude private benchmark
scores, unpublished reports, fixture split identities, and private artifacts.
The existing local qualification history remains the evidence store for
future benchmark work. This plan prepares the release. The final approval
for each actual publication remains separate.

## Consumer map

| Consumer | Contract | Evidence |
|----------|----------|----------|
| Cargo and crate consumers | Exact family manifests, lockfile, local dependency graph, and complete package inventory | A1, A2 |
| Python consumers | Installed distribution metadata, runtime tests, typing and stub compatibility | A3 |
| npm and browser or Node consumers | Exact package names, TypeScript declarations, conditional exports and WASM payload | A3, A4 |
| Maintainers and public issue readers | Accurate release notes, score-free reproduction guidance, and contributor credit | A5 |
| Release automation | Authenticated native gates, exact-SHA build-only rehearsal and separately approved final tags | A2, A4, A6 |

## Acceptance and readiness

- **A1** Match `v0.19.0` and `rpptx-v0.17.0` with `unified-release-family`,
  including the complete Rust allowlists and aligned Python and WASM carriers.
  Local family validation passed after the version alignment.
- **A2** Verify the integrated source through `/verify --full`, including
  deterministic hashes, local package archives, and authenticated hosted
  native compatibility. Local Cargo package inventory and archive checks
  passed. Final integrated and hosted evidence remains due.
- **A3** Install both selected Python and npm artifacts in clean consumers.
  A local version-matched rehearsal used Binaryen 125 and passed Node ESM
  conversion, comparison, revision resolution, and PPTX round trips. The
  final-source hosted npm rehearsal and Python family installations remain due.
  The pinned compiler's symbol stripping produces misaligned Mach-O Python
  extensions on macOS 27. Disable stripping for the two Python extension
  crates and install fresh wheels with the normal Maturin release command.
  Confirm that both Python 3.9 and 3.12 load the installed extensions.
- **A4** Run the hosted build-only workflow and authenticate the exact
  candidate's CLI, wheel, source distribution, and npm tarball inventory.
  Verify the npm owner and trusted publisher setup for both packages. This
  acceptance is pending.
- **A5** Draft family-specific notes and prepare Issue #456 instructions
  covering native PDF conversion, native comparison and resolution, Python,
  WASM, and round trips. Check the public contribution inventory and link the
  verified release artifacts after publication. No internal benchmark results
  belong in the reply or public release history.
- **A6** Reconcile the sprint ledger and clean independent sprint review.
  Compare the reviewed sprint tree to the exact `main` closure merge tree.
  Preserve separate release approvals and registry verification. This
  acceptance is pending.

## Verification plan

- Scoped version and release workflow policy tests, package inventory and
  archive size checks, README provenance, and compilation for both WASM targets.
- Full integrated gate and independent review at the final public candidate.
- Hosted build-only workflow with exact provenance and clean installations.
- Fresh public registry and publisher checks before each approved release.

## HLD impact

- `docs/hld/10-bindings-spec.md`
- `docs/hld/14-development-backlog.md`
- `docs/hld/15-build-and-toolchain.md`

## Risk routing

Release scripting and version strings require the exact package-family and
lockfile checks, archive verification, hosted rehearsal, and the separate
approval before tagging. WASM and Python bindings require compilation,
packaging and installed-consumer checks. Completion metadata requires the
sprint status and live capability owner checks after final adoption. The
public source and release notes exclude internal benchmark observations.

## Open questions

None for local preparation. Final publisher and hosted evidence are pending.
