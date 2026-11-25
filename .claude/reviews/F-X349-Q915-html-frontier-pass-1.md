# F349 Q915 HTML frontier, pass 1

**Verdict: 1 Field-result HTML emission defect, 0 smells, 0 nitpicks.** The renderer opens a hyperlink before knowing whether its actual selected run emits any HTML. The qualified parent-scalar row therefore gains an empty anchor. Preserve the expected scalar-only output and repair wrapper emission locally, without altering Field source or parent-authority policy.

## Authentication and actual evidence

Read worker `.claude/scratch/F-X349-Q915-fixed-run1-20261125/HANDOVER.md` first, ordinary evidence, the complete relevant emitter/Markdown source and frozen Q915 lower source. MANIFEST SHA256 is `cb70f2ddb94626d167728dd3f11dc8617d2a43522390158003005e6482e3b24f`. All42 ordinary members authenticate. No executable is retained or described target opened.

SOURCE-PRE, SOURCE-AFTER-LOWER and SOURCE-POST are byte exact for the recorded epoch. The historical lower identity is0d32a7df. Its frozen source image in the Q915 source packet remains the source authority for that production epoch. The author is now correcting only Q917 tests, so this review does not assert that whole current lower source still has the historical hash. The six actual peers match the epoch pins, including HTML11013c74, emitterc2dfec4b and Markdown6ee2c335. No product emission edit occurred during this assessment.

Actual fresh lower build and two exact catalogues precede Case1PASS and Case2FAIL101. Case1 qualifies the exact831-byte actual outer/child/link/deletion publication and reopen. Case2 now reaches promoted three-run shape, child origin/marker axes, revision/source/later-owner assertions, then fails its bare paragraph reopen. That is the already adopted Q917 test-carrier defect, with persistence still unqualified. Case3 was not rerun in this lease. The sealed OLD41 packet14e932b5 retains its distinct two promotion REDs and unqualified carrier outcome.

Fresh HTML build0 and exact catalogue1 precede actual body101. Independently parsed99 distinct named rows with297 serializer Ok records, three per row. The unchanged success-only byte/reopen tail completes each before the next iteration. The three newly completed rows are Complex/hyperlink/no-break unchanged, child-literal and child-special. They retain actual link/code and lifecycle qualification. They are not all24 hyperlink rows or all120 completion.

The next actually named row is Complex/hyperlink/no-break/parent-scalar. Its raw output records checked direct Run(0) replacement Ok(true). The actual current authority and exact Markdown assertions precede the reached HTML comparison. At worker `crates/rdocx-html/src/lib.rs:724`, actual HTML is `<p>‑parent<a href="https://example.com/"></a></p>` followed by newline, while expected is `<p>‑parent</p>` followed by newline. This row's later no-mutation, serializer and reopen checks are unvisited.21 hyperlink lifecycle rows remain unqualified.

## D1, link wrappers are emitted for runs with no emitted payload

Worker `crates/rdocx-html/src/emitter.rs:500` through `:523`, with actual comparison at `crates/rdocx-html/src/lib.rs:724` and Field contract at canonical `.claude/plans/F-X349-design.md:295`.

emit_prepared_field selects the actual current result owner/runs and retained hyperlink spans at emitter.rs:466 through `:498`. In its run loop it derives a safe target, closes/opens anchor markup and changes current_link before calling emit_run. A selected run can legitimately emit nothing after a parent scalar replaces the old nested child display while physical Field/link structure remains retained. The loop still writes the href wrapper and closes it, producing exactly the recorded empty anchor.

The expected scalar-only output is consistent with the approved parent-authority contract. It is not a stale child character, an unsupported scalar assumption or a bad literal expectation. The actual parent scalar already passes current authority and Markdown. Q915 now supplies the real admitted owner and source, exposing the existing wrapper-emission issue. Deleting the OOXML hyperlink, changing its source flags or refusing the parent override would conflate output rendering with required physical source preservation.

prepare_field_display at emitter.rs:19 traverses and prepares actual current Fields, preserving the requested display. Its typed owner path is a real selection, not permission to emit every retained wrapper independently of actual output. The nested Field branch at emitter.rs:402 retains real preparation and scalar fallback. The Markdown route at markdown.rs:1165 similarly consumes actual prepared owner segments or the authoritative scalar. Its passing row supports the expected current value but does not replace the independent HTML assertion.

## Minimal normal emitter repair

Keep the change inside the existing Field-result emitter. Render each actual selected run exactly once through the existing emit_run into a reusable local HTML buffer. Only when that buffer contains emitted output should the loop transition the link state, close/open the actual safe href wrapper and append the payload. An empty emitted buffer must not create a new anchor or change the active link state merely because retained source has a link span there. Finish the existing final close for any actual active link.

This defers wrapper emission, not required preparation or reading. Do not preclassify emptiness from cached text, skip a Field getter, prepare twice, trim user whitespace or rerender a run to decide its link. Preserve the same selected owner, source association, safe_url and escaping policy. Real emitted text, code/style markup, special characters, images and breaks must retain their appropriate links. Do not remove anchors globally, postprocess `<a></a>` strings or discard a nonempty emitted style payload because its text is empty.

The OOXML model, physical wrapper, child Field, source identity, scalar precedence and normalization remain unchanged. The existing emitter's true/false preparation fallback behavior must also remain, so an empty successfully prepared current result cannot resurrect the old child through a new fallback. No public API, feature, file or source permission is needed.

## Required affected evidence and scope

Retain the exact existing120-body XML, operations, HTML/Markdown expectations, source/child/current-value checks, scalar exception versus mandatory typed paths, no-mutation and save/reopen. Its already qualified99 rows preserve real nonempty links and code output. The remaining parent-scalar, both and empty-child cases must pass their actual exact output and lifecycle assertions rather than accepting an empty anchor as desired behavior.

Use focused existing-carrier controls for an empty emitted Field run inside a retained link, real linked payload before/after such a run, whitespace and actual non-text HTML payload. Their expectations should distinguish deferred wrappers from blanket link removal or skipped emission. No new parser diagnostic or generic tracing campaign is required to establish this concrete failure.

Freeze the bounded emitter/test change and inverse for independent affected source review before separately granted meaningful old/fixed evidence and the complete HTML body. The source recommendation is not a GREEN result. Preserve the Q917 carrier correction as separate test work and join its actual qualification separately. Full F349/LOCAL349, F395/F396 and final debt remain pending.

## End

Defects: 1. Smells: 0. Nitpicks: 0. INT owns Q918 registration and normal remediation. Only this review file was written. No source/plan/shared-state edit, Cargo, parser/test execution, helper/controller, process, target, executable or held/retired access occurred. End of review.
