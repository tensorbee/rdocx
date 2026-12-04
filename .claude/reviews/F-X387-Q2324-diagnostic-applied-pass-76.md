# F-X387 Q2324 diagnostic applied pass76

Independent affected review. Verdict: 1 defect, 0 smells, 0 nitpicks. The diagnostic checkpoint is not clean for execution. No source fix, runtime grant or causal classification is supplied by this review.

## Scope and authenticated identity

Read the frozen INVARIANT7G-Q2324-DIAGNOSTIC1-20261204/HANDOVER.md first,9432B SHA256ff6743430dccb6a38e95cfe501cde16ebc2a5b06803a3532239e7daeb27c5224. The exact37-member dictionary MANIFEST.json is4925B SHA256f1453c69decefb7deac8546312af1a0fec8a910b51cdfee4724e4446538efcd4. Every listed member was independently authenticated.

Frozen comparison.DIAGNOSTIC.rs and the actual worker crates/rdocx/src/comparison.rs both have4852202B SHA256c7d1fb4854508595375622befacdf497bd482b88750122809ccc49972ab09eec. Original comparison.BEFORE.rs is4826008B SHA256573f779acc35f3abd8e4b9a68dadf130b2646942453593734fafb08586661050. Reapplying exactly95 INSERTIONS records reconstructs the full candidate byte exact, adding26194B. Removing those additions recovers the complete original. Each addition is guarded by cfg(test).

The complete original tests module is byte exact, with298 test markers and all42 Native selectors unchanged. Its assertions, fixtures, exact packed parent and Simple child input, snapshots and later unvisited cases are untouched. Frozen predecessor/final lower selectors remain the same three. The old lower source and prior unaffected source assessments are preserved, without treating source instrumentation as a new constructor fix or proof of full F387 acceptance.

Actual7109 tracked bytes/modes match TRACKED.FINAL. Only comparison.rs differs between the before/final7109 inventories. All other7108 rows are exact. The source355 before/final dictionaries differ only on comparison.rs. All355 modes, config30, HLD5, selector inventories and raw index/stage-NUL before/final bytes remain equal. These are bounded source-preservation checks, not a compiler or runtime observation.

## Defect D1: diagnostic copies a field through an active mutable borrow

Citation: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:25663. Frozen identical citation: .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/INVARIANT7G-Q2324-DIAGNOSTIC1-20261204/comparison.DIAGNOSTIC.rs:25663.

The rPr branch obtains run through source_context.physical.as_mut() at25661. The new dispatch-5 print then evaluates source_context.physical.map(...) at25663, copying the same Option while its payload remains mutably borrowed. That mutable borrow must remain live because the original following statement writes run.modeled_properties at25665. The cfg(test) diagnostic therefore conflicts with the existing mutable borrow and prevents the required test build. Whether the conditional is reached in this fixture does not avoid the static borrow conflict. This is a source-level compile defect identified without invoking Cargo or claiming an actual compiler diagnostic.

Recommendation: for this one existing print, format the four direct scalar members from the already borrowed run instead of reading source_context.physical again. The enclosing Some branch already proves presence. Preserve the original condition, pending assignment and subsequent modeled-properties mutation exactly. This needs a separate diagnostic-only remediation lease and affected independent re-review. It does not justify a parser, source-policy or fixture change.

## Smells

0. The additions otherwise observe actual borrowed references, direct scalar fields, existing Option projections and already computed predicates. They introduce no helper, type, API, reader, getter, parser invocation, extra model/source traversal, budget/work mutation, owner selection or replacement proof. The projection print observes an existing loop rather than performing a second projection. Normal builds remove the additions. See frozen comparison.DIAGNOSTIC.rs:16657,21311,21422,21484,21501 and25829.

## Nitpicks

0.

## Observability and evidence limits

The diagnostics distinguish old_semantic_next_run from the actual ProtectionOwnerCursor state at frozen comparison.DIAGNOSTIC.rs:25829. The context summary at25880 reports independent root/current/depth/physical state. Existing branch-local source bind, slot, child and close output preserves the actual decision frontier, including absent successful-stage output after unchanged question-mark returns. The unique dispatch pending labels precede the original explicit sticky writes. These are useful diagnostic boundaries once D1 is corrected and the real bounded method qualifies.

No output from this checkpoint has been observed. The exact Q2324 first-loss cause remains unclassified, as the canonical diagnostic-only adoption requires. Actual prior combined45 remains44PASS1FAIL, with lower3PASS and Native41PASS1FAIL. The source hash and static inverse do not turn that historical failure into GREEN. No claim is made for the failing packed-case snapshot, complex-child=true iteration, encoded continuation or same-Run nested tail after its original panic. The allowed next runtime remains Root's separately finalized one-acquisition BUILD/CAT/BODY, not a whole42 replay or semantic acceptance.

Review mode only. Only this report was written. No Cargo, formatter, target, executable, process probe, network, cleanup, source/progress/canonical/trackers or RootrunJSON changes occurred. END review pass76 and return control to Root.
