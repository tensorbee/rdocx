# Current Sprint, S99.3

**Milestone**: X, unified release follow-up.

**Goal**: Prepare corrected PowerPoint 0.17.1 and Word 0.19.0 packages through
the unified release workflow, with installed npm and Python artifact evidence.

## Spec references

- `docs/hld/15-build-and-toolchain.md`, for the tag boundary, local npm tarball
  publishing, and Python source archive format.
- `docs/hld/14-development-backlog.md`, for F-X592 acceptance and dependency.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X592 | Prepare corrected unified Word and PowerPoint releases | M | in-progress | codex |

## Sequencing note

F-X591 is complete. The new PowerPoint family publishes the shared Rust
dependencies before the Word family starts its tag workflow.

## Definition of done for this sprint

- Both release families pass their packaging, installed-artifact, full
  source verification, and independent review gates.
- The build-only tag rehearsal evidence is available at the final product
  source. Publication follows sprint close and separate final approval.
