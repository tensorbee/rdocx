# F-X590, Preserve ordered revision equations and improve Word markup layout

**Status**: completed
**Sprint**: S99.2
**Size**: M

## Spec reference

- `docs/hld/08-rendering-spec.md`, Word revision, comment, pagination, and font rendering.

## Consumer map and acceptance

Tracked and Accepted PDF views share ordered paragraph projection. Equations
inside revisions and content controls appear amongst their surrounding runs.
Revision visibility, decoration and Accepted paragraph joins preserve the
applicable equation content. Comment, cell insertion, anchor and underline
changes apply through the Word layout engine. System font mode selects Impact
as the first substitute for an unavailable Stencil Std face.

The retained independent result and positioned regressions cover the ordering
and style cases. The ordinary pinned Word comparison and full deterministic
harness cover the follow-up system font change. The release still requires the
integrated full gate and review at the final candidate.

## HLD impact

- `docs/hld/08-rendering-spec.md`

## Risk routing

Layout and font selection require positioned-output tests in both views,
deterministic font hashes, and the pinned native Word reference for the
system-only fallback.
