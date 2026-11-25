# F-X349 integration link context pass 1

Ended independent bounded integration concern assessment. Defects: 1. Smells: 0. Nitpicks: 0. Reopen Q927 under F349. No new F395 finding ID is needed for this current route.

## D1, Markdown prefers an inner Field target over the actual enclosing paragraph target

`crates/rdocx-html/src/markdown.rs:824-835` in the prepared F349 worker, source b1867f3f. Existing same-input fixture: `crates/rdocx-html/src/lib.rs:604-717`, source efd74. Contract references: `.claude/plans/F-X349-design.md:85-91`, Q927, and `.claude/plans/F-X395-design.md:89`, `:93`, `:119`, `:141`.

The paragraph collector obtains its actual covered-run target from `hyperlink_map` as `outer_link`. After collecting current accepted Field segments, it selects `field_link.or(outer_link)`. A nonempty inner target therefore replaces the existing enclosing paragraph target on that segment. This differs from repaired HTML, where the actual enclosing paragraph target owns its covered output and an inner Field target is used only without an enclosing target.

The source path is concrete. The existing Q927 four-case typed composition independently parses a genuine ordered Complex Field with a real inner relationship, independently parses a paragraph with a real outer hyperlink run, installs the existing Field in that run and verifies both current owner/relationship facts plus the real empty child and Some preparation. On its nonempty outer-covered case, the Markdown merge gives the inner label its inner target while surrounding Field pieces keep the outer target. The enclosing outer-owned link is split and retargeted. This is a source prediction from the actual current collector and existing genuine model, not an executed Markdown observation.

That test body asserts only `to_html_fragment` at line 704. Its four actual HTML passes do not qualify Markdown target ownership. The prepared handoff's expected-behavior paragraph claims actual enclosing link ownership for both HTML and Markdown, which exceeds this evidence and conflicts with the current Markdown selection rule.

## Ownership and compatibility disposition

This is not solely F395's future Simple-field ingress repair. F395's approved A3 retains an existing enclosing span's precedence, preserves uncovered child links and assumes F349's repaired exporter context. Its current problem is lost child hyperlink metadata during accepted Simple-field projection. The present Complex Field already has the required selected owner and real inner target. The shared exporter can observe both targets now, before any F395 change. Deferring the current precedence bug would make the F349 provider inconsistent with that existing compatibility rule.

Retain Q927 because the invariant is the same actual enclosing target across consumers. Its earlier HTML-specific remediation remains qualified in HTML. The separate lint-only pass 3 remains clean within its reviewed affected scope and is not retroactively failed by a syntax change it did not make. This new bounded source concern requires actual remediation before the handoff can claim the broader consumer behavior.

## Minimal correction and discrimination

At the common paragraph/Field segment join, prefer the actual enclosing target when present, using `outer_link.or(field_link)`. Leave segment collection, accepted owner order, marks/code composition, reference lookahead, URL selection, escaping, empty-output handling and every no-outer inner-link route unchanged. Recursive joins then preserve the nearest actual enclosing owner at each level, with a real outer paragraph owner retaining precedence over returned nested segments. Do not remove all Field links or invent source/owner metadata.

Extend the existing genuine four-case Q927 body with same-input Markdown assertions after its actual owner and child premises. The outer-covered nonempty case must keep one effective outer target for the complete current Field label. The no-outer case must retain the inner target only for the selected inner label. Both empty-child cases must keep their actual remaining L/R content and correct target boundary without creating an empty inner link. Assert exact raw Markdown and the actual in-repository reader's link destination/label events where useful, plus unchanged input. Preserve the HTML assertions and all current source-kind/code and F395 boundaries.

Record an actual old-source semantic failure for this named target relation and fixed success through the same existing carrier before claiming the missing coverage. Reuse unaffected consumer and scoped evidence only with actual source correspondence. Refresh the prepared handoff and source-sensitive checks through the normal workflow. No new external reader campaign, API, module, fixture simplification or general link rewrite is recommended.

## Limits

No compiler, test, executable or target artifact was queried or executed. No current Markdown result, combined XML ingress success, repaired F395 metadata, LOCAL integration or final acceptance is claimed. Only the current source path, existing real typed composition, caller precedence and contract ownership were assessed. The integrator retains the merge hold until this bounded Q927 route is corrected and qualified.
