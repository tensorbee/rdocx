# F-X387, Source66 affected applied review, pass 4

**Reviewed**: Two precise compiler-fix scopes in existing lower text.rs,6 added and6 removed lines. The reviewer did not author Source66. The reviewer authored older Source63 source, so this is solely a different-author assessment of Source66's new remediation and does not re-review or confirm the unchanged earlier implementation.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Identity and evidence

Read Source66 HANDOVER first, all eight actual Source65 compiler diagnostics, complete forward/inverse, predicate-visit and Arc-mutation analyses, complete surrounding recorder loop, entire affected test, ACK/END and preservation records. Read the different clean Source65 affected review and retain its original scope.

Authenticated all25 Source66 members under manifest `6d0d31a4052bb79ee30f182d53696f36e990a9f371c46a98dc8cccb3033a6cab`. Actual lower text.rs is2784581 bytes SHA256 `02e367d59cf64e3ee4cada7b986c37d019d5fbfe4fef9674383705e6e3740780`. Actual progress matches309395 bytes `435e5ace11c6ec7c18bd610ec49a74b1bf96b1160a68e6ba8a8b9a4173d817ca`. Sole canonical1074343-byte plan remains `5cf306a9dbdf055f976e7f8261974156e8ecb3dbba8a0d7a3f127becf29c0bb5`. Actual branch/HEAD remain work/f-x387-codex at bef4ff6611bfc0061a78ea66673a30f44b55496e.

Independently authenticated all7109 current tracked images, filesystem modes and index membership/modes. Only lower text.rs changes from Source65. A scope-bound reversal of exactly the new loop header/predicate and the one affected test borrow reconstructs the complete beforeimage. All7108 other images, Native Source65 comparison, lower43 schema, configs/HLD and tracked worker plan remain exact. The actual Arc expression occurs elsewhere too, so the inverse was bounded to the named test rather than assuming a global unique expression.

## Q1919, predicate and work preservation

At `crates/rdocx-oxml/src/text.rs:3455`, the loop iterates the same actual current_controls slice through iter().copied(). Its existing partition_point and observation at:3451 are unchanged. The former take_while closure retained an immutable self borrow across mutable recorder operations. The ordinary loop no longer stores that self capture in an iterator adaptor.

The new predicate observation at:3456 executes before the comparison at:3457. For usize starts, greater-than-or-equal is exactly the false case of the former strict less-than comparison. The first false candidate therefore incurs its one real predicate visit and breaks at:3458 before any body visit. An accepted candidate reaches the independently preserved body observation at:3460, giving the original two visits. Exhaustion adds no predicate or body observation, and no later candidate is visited after the break. Equality at selected.end remains excluded.

The complete subsequent node body is byte-exact. Superseded, disjoint, ancestor versus cut descendant, missing opening, record_control, input interning, translated source/generated opening, invalidation, capacity observation and mutable receipt update branches retain their old order and Result behavior. Control publication order follows the same accepted indexes. No intermediate collection, extra clone, new scan, allocation or success-only cost estimate appears. This is source equivalence and borrow-lifetime analysis, not a successful successor compiler outcome.

## Q1920, genuine mutable paragraph access

At `crates/rdocx-oxml/src/text.rs:40268`, the test now uses existing Arc::make_mut on its actual document.body.content[0]. It then matches the same Paragraph and descends through the same runs/content to the original Field. The caller-owned successful original read observation at:40266 and:40267 is unchanged. The former Arc.as_mut does not exist, as the old E0599 diagnosis records.

Only that borrow expression changes in the complete test suffix. Actual whole-receipt, raw length, one control, original path/opening, work and temporary-prefix assertions remain exact. The later real Field clone, equal-byte foreign read refusal, deliberate FieldSource Arc::make_mut and retained original alias, plus Default/no-state refusal remain unchanged. The paragraph COW surface does not create a new observation, producer, equal-byte origin or public Clone API. No fixture or expected result is weakened.

## Composition and qualification limits

Q1919's seven old E0502 diagnostics share the removed closure lifetime. Q1920's separate E0599 is addressed by the actual existing Arc mutation surface. The failed Source65 compiler receipt remains historical. Source66 has no compiler, formatter or runtime result and supplies no semantic RED/GREEN.

The unchanged clean Source65 scope, Q1907 shared enrollment, Q1908 durable unavailable disposition and Q1909 borrowed-map repair retain their earlier independent observations. Actual successor compilation and all new directed runtime units remain due under separate Root grants. F405 provider composition, full44/Q195, full feature microscope, LOCAL, HLD/API/client/SemVer and final gates remain open.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

Only this review report was written. No source, progress, plan, status, compiler, formatter, product runtime, controller, process probe, target, executable or held-tree action occurred. Review END and return to Root.
