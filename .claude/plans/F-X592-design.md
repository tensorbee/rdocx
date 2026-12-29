# F-X592, Prepare corrected unified Word and PowerPoint releases

**Status**: completed
**Sprint**: S99.3
**Size**: M
**Depends on**: F-X591

## Problem

The PowerPoint 0.17.0 workflow interpreted the tarball operand as a GitHub
repository, after accepting all release artifacts. It published the Rust and
Python distributions and skipped the GitHub release. PyPI reports GNU tar
headers in the source distribution. The Word source distribution has the
same headers and its publish job shares the npm command.

## Spec reference

- `docs/hld/15-build-and-toolchain.md`, family tag asset validation and the
  dedicated Python artifact workflow.
- `docs/hld/14-development-backlog.md`, F-X592 acceptance and final gate.
- [Python source distribution specification](https://packaging.python.org/en/latest/specifications/source-distribution-format/#source-distribution-file-format)

## Approach

Give npm an absolute path to the validated tarball and run an offline publish
dry run during the matrix build. Normalize the maturin source archive using
Python's POSIX pax format before attestation. Retain archive member names,
file bytes, modes, sizes, and timestamps. An unexpected non-file entry fails
the build before the original archive is replaced. Use the existing tag-only
publication route with PowerPoint and shared OOXML at 0.17.1 and Word at
0.19.0. Update the current version carriers and release guides together.

## Consumer map

| Rule | Entry point and output | Evidence |
|------|------------------------|----------|
| Explicit local npm tarball | npm build rehearsal and tag-only npm publish | Offline npm publishes in dry-run mode for both exact tarballs |
| POSIX pax source archives | maturin matrix output before attestation and PyPI upload | Raw header inspection and equivalent content inventory for both families |
| Exact release families | Cargo manifests and lock, Python version, WASM version, changelog and release checker | Exact family validation, full hosted CI and final-source rehearsal |

## Dependency readiness

F-X591 is done on the public S99.2 merge. The approved follow-up keeps the
original PowerPoint tag and published artifacts in place.

## Acceptance criteria

| ID | Setup | Outcome and discriminator | Final gate |
|----|-------|---------------------------|------------|
| A1 | Verified tarballs for both families | npm resolves the absolute local file. The workflow assertion rejects the ambiguous relative operand and missing dry run | Build-only rehearsal |
| A2 | Actual GNU-format source archives | PAX output preserves regular files and their metadata. The workflow orders conversion before attestation | Both source distributions and clean package validation |
| A3 | PowerPoint 0.17.1 and Word 0.19.0 candidates | Exact version carriers, package selections and release notes agree | Full gate, independent review and build-only rehearsal at product HEAD |
| A4 | Partial PowerPoint 0.17.0 registry state | Retain the old tag and occupied versions. Separate approval follows closure for each new tag | Release preflight after close |

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local | Workflow contract | `test_wheels_workflow_covers_every_package_target_and_clean_install` and `test_wheels_workflow_rejects_matrix_and_security_mutations` | Reject old npm operand and incorrect sdist format, preserve workflow publication boundaries |
| Local | Release contracts | `unified-release-family`, `release-notes --check`, both package artifact validators, locked Cargo metadata | Exact sets, versions, dependencies, documentation and archive identities |
| Final | Full source and rehearsal | Repository full verification and build-only Unified family release on candidate HEAD | Both native and binding families, their exact artifacts, and current verification evidence |

The backlog test gate requires exact family inventories, an offline publish
rehearsal for each npm tarball, POSIX pax source distributions with preserved
file inventories, the integrated full gate, clean sprint review, and
final-source build-only rehearsal. Publication requires approval after close.

## HLD impact

- `docs/hld/10-bindings-spec.md`
- `docs/hld/15-build-and-toolchain.md`

## Risk routing

Release scripting and version strings require inspecting every version
carrier, a clean full gate, and separate final approval before tagging.

## Hash harness

Rendering output is expected to match the previous baseline. Version-bearing
package bytes may change and must be examined separately if the deterministic
hash harness identifies a delta.

## Implementation checklist

- [x] Correct the artifact preparation and exercise the exact CLI operand.
- [x] Align manifests, lockfile, docs and policy expectations.
- [x] Verify and retain exact-source CI and build-only rehearsal evidence.
- [ ] Record independent review and sprint closure.

## Open questions

None. The maintainer approved the separate follow-up and its plan and review
files. Tag publication remains a separate action.
