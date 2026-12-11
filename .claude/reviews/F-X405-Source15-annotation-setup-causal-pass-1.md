# F405 Source15 annotation setup causal pass1

**1 test-fixture defect, 0 established product defects, 0 smells, 0 nitpicks.** Q1765 is an unsupported nonempty-annotation setup, not a semantic RED or evidence of an introduced annotation-validator regression.

## Binding and actual frontier

Authenticated all68 members of `.claude/scratch/F-X405-Source15-Field-native-preparation3-20261201/EXECUTION-MANIFEST.json`, SHA-256 `9b967d32f14310d5066b9130d6ffe86e0a272a06d257931232a756ac9fff1a3d`, using its explicit EXECUTION1 member_base. The actual outer33970 was waited, exited1 and records all seven children ended with lane released. BUILD succeeded, all three catalogs succeeded, BODY01 and BODY03 passed, and BODY02 exited101.

Authenticated all35 Source15 members, manifest `f3d4dbaedcf2e5edafb97cf5c45c6a50cdc8c545a585602bfa97e5a299e83f2f`. Source citations below use its immutable afterimage. The actual BODY02 stderr locates the failure at lower text.rs42673, the supported nonempty-annotation expectation. The earlier empty-range UPDATED positive passed. Depletion, sticky refusal, install custody and locked-error tails after42677 were unvisited in this body. Other two body passes retain their actual source-bound credit without a new execution.

Only this review was written. No source, helper, input, expectation, progress, plan or runtime artifact changed. No fresh compiler or Native execution was performed.

## D1. Q1765: the nonempty range has no typed comment reference

At `crates/rdocx-oxml/src/text.rs:42667`, the new positive supplies exactly one plain ANNOTATED run. Its Start marker has id7 at boundary0 and End marker has id7 at boundary1 at42669 and42670. Neither the run nor any other supplied run contains RunContent::CommentReference with id7.

The actual setter calls validate_cached_comment_ranges before work or candidate processing at7072. The validator builds its reference map only from actual typed CommentReference content at27989. For the first Start marker, position0 is in bounds, order is valid, raw_before is zero and has_child_content is false. The failing predicate is specifically `!references.contains_key(&id)` at28020. The reference map is empty, so the old generic checked-boundary-or-reference error at28023 is returned. No new Body producer, annotation writer, reparse or parent refusal needs to be reached to explain this result.

The one-run boundary positions themselves are valid. The missing operand is the typed reference, not a namespace declaration, a larger allowance, an extra end boundary or a different expected error.

## Baseline provenance and classification

Read ordinary Git object `f6f3153bf6aa2f0dd0b4dae4dc9783deb3086d5e:crates/rdocx-oxml/src/text.rs` without creating a scratch source file. Its validate_cached_comment_ranges begins at27348. The complete function is byteexact to Source15's function at27985, SHA-256 `cd84532780e3fdadbc001d697904dddc99db0be483245826df4dcf60ae4f7895`. The original public annotation setter at Base line6805 invokes that validator first, just as the new contextual core does at7072.

Consequently this same supplied run/range tuple is statically rejected by the pre-F405 validator before accounting changes. No baseline runtime was run or inferred. The observed error is the unchanged old contract applied to the unsupported new fixture. This establishes a fixture defect and does not establish a product regression.

## Minimum source-backed correction boundary

The existing accepted carrier `typed_annotation_cache_reopens_as_field_with_sibling_range_markers` at Source15 text.rs51695 supplies a separate empty display run whose content is CommentReference, then passes a text run followed by that reference run to the annotation setter. Its concrete construction is at51721 through51741.

For the new id7 positive, retain the existing ANNOTATED text run and both existing Start0/End1 markers. Add one following empty-text run containing exactly CommentReference id7 with raw_before0, following that existing construction. Its typed reference index is then1. Both boundaries remain valid, Start0 precedes End1, and the End boundary is at or before the reference index as required by28033. The paired/unique reference and range counts satisfy the final check at28040. CommentReference contributes no display text under the existing display rule, so ANNOTATED remains the independently justified expected cache value rather than a learned replacement output.

Keep the actual same-parent contextual setter, nonempty-range assertions, final owner success check, refusal/install guards and old locked-error expectation. Retain the existing end-to-end serialization/reopen assertions in the accepted annotation carrier. The proposed setup correction must not weaken the validator, remove the reference requirement, replace the positive with expected failure, alter counters or allowances, or count an earlier failure as RED.

This recommendation corrects only the source-proven first setup obstruction. The corrected positive and later Body refusal/locked tails remain unqualified until a separately authorized actual run reaches them. No pass is predicted from the fixture correction alone.

Defects: **1 test-fixture defect (Q1765)**. Established product defects: **0**. Smells: **0**. Nitpicks: **0**. End of review pass.
