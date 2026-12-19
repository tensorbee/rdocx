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
| F-292 | Property revisions and move ranges | L | in-progress | codex |
| F-293 | Complete comments and modern comment metadata | L | in-progress | codex |
| F-294 | Permission ranges and protection integration | M | in-progress | codex |
| F-295 | Comparison output as complete revisions | L | pending | - |
| F-296 | Collaboration identity and deterministic time policy | M | pending | - |

## Sequencing note

F-291 establishes revision ownership for F-292 and F-293. F-295 depends on all three revision and comment stories. F-296 depends on F-291 and F-293 and can proceed independently of F-295 after those prerequisites complete. F-294 uses the completed cross-story range and form-authoring work from F-275 and F-289 and has no in-sprint implementation dependency.

The S99 run state blocks F-292 under the workflow stop rule and preserves its
existing worker. F-295 waits on F-292. F-296 stays unstarted because its approved
contract includes signature timestamp authoring and verification, which falls
outside the user's current scope. F-293 proceeds as the independent approved
wave. These holds require an explicit disposition before sprint closure.

## Definition of done for this sprint

- Authored insertion, deletion, property, and move revisions match pinned Word structure and produce the expected accepted and original views after save, reopen, accept, and reject.
- Comment threads preserve their anchors, people identities, replies, and resolved state across save and reopen and unrelated story edits.
- Protected documents reopen in Word without repair and expose only the declared editable ranges under the supported protection and form-filling policies.
- Pinned document pairs produce Word-equivalent comparison revisions and accepted and original views.
- Repeated deterministic runs with identical explicit identity and time produce byte-identical collaboration packages.
