# F-X387 grouped row lifecycle Q2407 contract pass2

Independent affected review of a different author's unapplied successor. Defects: 0. Smells: 0. Nits: 0.

Read the successor HANDOVER first, then the complete affected ALGORITHM delta and its frozen source operands. All seven packet members and fourteen input pins match. ALGORITHM.before.md equals the original proposal2 algorithm. The only changed block replaces its descriptor-local projection paragraph. All other lifecycle, Outside decoder/fold, member, source, Result, None/Q2405 and atomic-commit paragraphs remain byte exact.

## Scope and source identity

P = .claude/scratch/F-X387-WIP15-grouped-parent-row-lifecycle-proposal3-Q2407-20261204.

S = .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A17-WIP15-Q2396-CAPTURE-INTERFACE-20261204/SOURCE/crates/rdocx-oxml/src.

The proposed algorithm is 39782 bytes, SHA-256 3ee7ec5a2e497538d89ba76c5b07d1413c447d433358397e0ae70a8e80c5625c. The original is 22714 bytes, SHA-256 3f70ab600934a24684b4f1f2dcc68a9613c8fc2cdb501811a37713525b3d0030. Frozen text remains 1f7343f511076228794e3b664572011310a61b0ccc7c3fb998bfe0a12ba89fbd.

This is a contract assessment, not Rust implementation review or source permission. It reuses the unaffected assessment in .claude/reviews/F-X387-grouped-row-lifecycle-contract-pass1-20261204.md. Existing WIP15 23 PASS is historical source-bound evidence, not a result for this proposed grouping mechanism.

## Q2407 is resolved in the proposed contract

The actual source_ranges producer pushes a Run opening, optional properties, selected children and closing as distinct descriptors at S/text.rs:25617-25639. Actual assembly emits one source/output pair per descriptor at S/text.rs:25420-25426. The original D1 was that descriptor-local translations could not connect the closing or child descriptor to the opening in another descriptor, while one global map would conflate repeated shells.

P/ALGORITHM.md:66-77 now defines a destination occurrence at the real push transitions. A checked operation-local call ordinal and local shell ordinal distinguish invocations and repetitions. The descriptor window begins before the actual opening push and ends after its actual closing push. Continuing children extend the same occurrence. A run=None transition closes the old shell, preserves the old non-Run range and does not fabricate another shell. Returning to the same source Run later creates a distinct occurrence. The ordinary range-vector output remains unchanged.

P/ALGORITHM.md:81-85 binds those windows to the successful original materializer transcript by ordinal, complete numeric coverage and checked output intervals. Opening/property/closing associations come from their producer pushes. Equality validates consistency rather than supplying identity. The successful Outside attempt retains its own occurrence association through final selection. Failed or empty Outside folds discard their maps and references without recycling identities or losing reached work. Final selection does not launch another byte materialization.

P/ALGORITHM.md:87-95 requires one proven original capture holder/root across the joined descriptors and performs two-pass destination translation over the whole occurrence. Consequently the destination Close.opening can resolve to the Open copied by an earlier descriptor, and child/property ancestry resolves within the same occurrence. Different repetitions sharing original row indices retain independent translations. Complete-token, holder/state/deferred-owner and destination bounds remain mandatory. There is no missing-parent-to0 fallback, byte/name scan, new parser, model tape or virtual physical ResultRoot.

These clauses directly close D1 for the actual before/Field/middle/Field/after shared-shell shape with properties. The genuine existing coverage fixture remains S/text.rs:54103-54153. The proposed stronger single-original-Run case and the cross-occurrence, omitted-descriptor, wrong-holder, coverage and fold negatives at P/ALGORITHM.md:101-105 discriminate the corrected composition rather than merely asserting a transcript exists. None of these proposed controls has run.

## Callable and preservation closure

P/ALGORITHM.md:79 identifies all three source_ranges call expressions. P/ALGORITHM.md:97 covers all actual field_span_parts callers: the active original-parent route at S/text.rs:25881, fragment observer at :32838, detached-field route at :33326 and direct test at :54056. The latter routes explicitly lack this original lexical operand and preserve their existing numeric receipts with unavailable staging. FieldSpanPart::materialize_source remains the ordinary None sibling. No private caller is silently treated as an observed root.

The joined view reaches the existing decoder only after the original byte materialization, then uses actual context_open/input_openings and close/subtree consumption. Only decoded semantic events import to the parent. Original retained rows and parent capture-row indices are not reset. See P/ALGORITHM.md:95-99 and :109, and S/text.rs:4079, :4094-4105 and :4357-4361.

The unchanged laws continue to require original source summaries, COW, publication, registry and enrollment Results before paired model/tape commit. They retain member/index relocation, constructor-slot distinctions and authentic pending-Begin coverage. No new occurrence identity alone relaxes the current Begin/count guards. Consumed-row filtering, operation-local holder lifetimes and Q2405's inactive adapter remain separately operative.

P/ALGORITHM.md:107 makes actual tuple/header/capacity, descriptor transitions, holder lookups, row/span traversal, repeated copies, translation and failed-prefix work explicit. None has no optional occurrence vector/view, while real local header and existing adapter costs remain due. These are implementation and resource obligations, not a claim that they have already been paid or measured. No bank, public API, quota or Source promotion is introduced by the selected contract.

Only this review file was written. No source, plan, scratch, runtime, helper or target operation occurred. Review ended with 0 defects, 0 smells and 0 nits. Full implementation, independent applied review, genuine controls, Native B, client/HLD/resource/provider and full-A qualification remain pending.
