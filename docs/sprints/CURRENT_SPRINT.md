# Current Sprint, S99

**Milestone**: M24, Modern DOCX authoring completeness.

**Goal**: Author complete Word revisions, comments, permission ranges, and comparison results. Use caller-controlled identity and time across collaboration operations and package metadata.

## Spec references

- `docs/hld/03-architecture.md`, for comparison source ownership and the authority to publish reconstructed revisions.
- `docs/hld/04-opc-and-packaging.md`, for Word protection settings, package properties, and deterministic metadata.
- `docs/hld/08-rendering-spec.md`, for accepted and original Word revision views.
- `docs/hld/10-bindings-spec.md`, for checked story ownership, paired annotation markers, and document protection APIs.
- `docs/hld/12-testing-strategy.md`, for Word differential checks, comment range and ownership controls, and comparison and revision tests.
- `docs/hld/14-development-backlog.md`, for the F-291 through F-296 scope, dependencies, and test gates.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-291 | Tracked insertion and deletion authoring | L | done | - |
| F-292 | Property revisions and move ranges | L | done | - |
| F-293 | Complete comments and modern comment metadata | L | done | - |
| F-294 | Permission ranges and protection integration | M | done | - |
| F-295 | Comparison output as complete revisions | L | done | - |
| F-296 | Collaboration identity and deterministic time policy | M | done | - |

## Sequencing note

F-291 establishes revision ownership for F-292 and F-293. F-295 depends on all three revision and comment stories. F-296 depends on F-291 and F-293 and can proceed independently of F-295 after those prerequisites complete. F-294 uses the completed cross-story range and form-authoring work from F-275 and F-289 and has no in-sprint implementation dependency.

F-291, F-292, and F-293 have completed their approved local provider checkpoints
on `sprint/s99`, unblocking F-295. The user narrowed F-296 to ordinary document
identity, time, and metadata and excluded the signing-specific work. The integrated verification and the scoped Word observations are recorded in
AS_BUILT. Independent sprint review determines closure readiness.

## Definition of done for this sprint

The user waived the final Word accept and reject comparison and Open XML SDK
validation for F-292 on December 19, 2026. Its reviewed implementation and
passing local tests satisfy the S99 acceptance scope. Those two checks remain
unverified.

- Authored insertion, deletion, property, and move revisions match pinned Word structure and produce the expected accepted and original views after save, reopen, accept, and reject.
- Comment threads preserve their anchors, people identities, replies, and resolved state across save and reopen and unrelated story edits.
- Protected documents reopen in Word without repair and expose only the declared editable ranges under the supported protection and form-filling policies.
- Pinned document pairs match Word for representable revisions and their resolved views. rdocx independently restores the edited comment graph on acceptance and the original comment graph on rejection.
- Repeated deterministic runs with identical explicit identity and time produce byte-identical collaboration packages.

## GitHub intake

The December 19 refresh found no new issues or newly assigned S99 items.
[PR 462](https://github.com/tensorbee/rdocx/pull/462) is open at
`b4945d7df8361e9aa155a05aeb6f3608e0a3a2e6`. The submitted body SHA-256 is
`90d3193d6d9d81f3c35ab7d5cea8582bf804d20ee2aa733d2a15d443277aaca8`.
The additive RGB page rendering API goes to F-X438 in S100. It requires
independent pixel parity, boundary and performance qualification. The S99
verification remains scoped to collaboration authoring.

The latest [PR 460 comment](https://github.com/tensorbee/rdocx/pull/460#issuecomment-7858456892)
and [PR 461 comment](https://github.com/tensorbee/rdocx/pull/461#issuecomment-7858457907)
are the S98 maintainer responses. Both describe bundled-font verification
and how to compare with system fonts or an explicit font directory.
