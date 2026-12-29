# F-X592, release packaging, pass 1

**Reviewed** `sprint/s99.3` working tree against `ee1a8d814c7cf39bd4ad3954a90d2ad98cb47f42`. The tracked diff changes 53 files with 274 insertions and 202 deletions. The approved design was reviewed separately from the tracked diff.

**Verdict** **FAIL** (1 defect, 0 smells, 0 nitpicks)

## Defects

### D1, Current contributor guidance gives the superseded preparation version

`CLAUDE.md:16`, `.claude/plans/F-X592-design.md:31`, `docs/hld/10-bindings-spec.md:4870`.

The contributor guide says the incubating family is currently prepared at
`0.17.0`. The candidate's manifests and binding spec prepare `0.17.1`, and
that change is required because the earlier PowerPoint version is already
occupied. The plan calls for updating current version carriers and release
guidance together. Update the preparation version in the guide while keeping
its historical release references.

## Smells

Zero.

## Nitpicks

Zero.

## Acceptance evidence

- **A1**, the build validates the selected npm artifact before passing a
  quoted absolute local filename to offline dry run. The tag publication
  path supplies an absolute glob that resolves to the single regular file
  allowed by the validator. The existing workflow assertions reject the
  relative operand and the mutation that replaces the publish rehearsal with
  `npm pack`. Prior exact-artifact dry runs for both families were reported
  by the implementation session.
  `.github/workflows/wheels.yml:382`, `.github/workflows/wheels.yml:466`,
  `scripts/sprint_workflow.py:4129`, `scripts/test_sprint_workflow.py:5899`.
- **A2**, both sdist matrix entries run conversion after maturin and before
  attestation and upload. The loop transfers the source `TarInfo` and file
  stream without extracting paths. An unexpected non-file entry aborts
  before the archive replacement. The temporary archive lives on the same
  filesystem and the directory is cleaned by its context manager. Prior
  exact-artifact header and inventory checks for both families were reported
  by the implementation session.
  `.github/workflows/wheels.yml:254`, `.github/workflows/wheels.yml:268`,
  `.github/workflows/wheels.yml:286`, `.github/workflows/wheels.yml:299`,
  `scripts/test_sprint_workflow.py:5763`.
- **A3**, checked Cargo manifests, workspace dependency requirements, lock
  versions, Python and WASM carriers, CI expectations, both current release
  note sections, and the retained PowerPoint `0.17.0` changelog section.
  The manifest selections and distribution notes agree. D1 records the
  remaining current-documentation discrepancy. The implementation session
  reported 54 release unit tests, format, prose, skill sync, locked offline
  metadata, and both version and note checks passing. The hash rerun and
  exact-source hosted CI and rehearsal evidence were pending at review time.
  `.github/workflows/ci.yml:749`, `CHANGELOG.md:3`, `CHANGELOG.md:52`,
  `CHANGELOG.md:99`, `docs/sprints/CURRENT_SPRINT.md:25`.
- **A4**, the new patch keeps the historical notes and publication remains
  tag-only. The separate release preflight and approval remain after sprint
  closure, and shared PowerPoint crates precede Word. No external publication
  or mutation was performed in this review.
  `.github/workflows/wheels.yml:432`, `docs/sprints/CURRENT_SPRINT.md:20`,
  `.claude/plans/F-X592-design.md:56`.

## Other aspects checked

No further findings in packaging correctness, test discrimination, failure
handling, structure, untouched document format code, or review hygiene. This
review covered ordinary release packaging and skipped signing and cybersecurity.
