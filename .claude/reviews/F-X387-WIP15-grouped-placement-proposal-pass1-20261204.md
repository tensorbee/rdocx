# F-X387 WIP15 grouped-placement proposal pass1

Independent REVIEW TASK of a different author's unapplied placement-only candidate. Only this review file was written. No source/scratch/worker/progress/state changes, helper execution, compiler/runtime, tool/environment, target/binary or unrelated story route was used. No implementation permission is supplied.

Defects: 1. Smells: 0. Nits: 0.

## Exact proposal scope

P = .claude/scratch/F-X387-WIP15-grouped-parent-placement-proposal1-20261204. Read HANDOVER and PROPOSAL first, original WIP15 and Q2398 handovers, preserved incomplete historical draft handover and complete placement patches. All13 packet member pins match manifest7758f1affbff5452137b3ca3839a8c4fa5bdeb7571e91bc9de89200b043eb9ab. Beforeimages match WIP15 text1f7343f5 and content_control fdb9f62a. Candidate text is3089811 bytes SHA-256199319ff7baf040f3ea25a8f9e93b53ed35856b61197f37ebcc20de3be51a781. Candidate content_control is245240 bytes SHA-2564c38651890e24944d341c7615240f88542b9a67384252ac6c75987852ea5a13d.

This is an UNAPPLIED/UNCOMPILED/UNRUN placement seam, not completed grouped-source handback or full A. Both entire inline test-module tails remain exact. No new grouped control, sensitivity or actual compiler outcome is claimed.

## D1, Q-S961-INT-2405: inactive inline projection caller still passes the old range element type

Citations: .claude/scratch/F-X387-WIP15-grouped-parent-placement-proposal1-20261204/CANDIDATE/text.rs:23285 and .claude/scratch/F-X387-WIP15-grouped-parent-placement-proposal1-20261204/CANDIDATE/content_control.rs:1773, :1776, :1781, :1794.

The candidate changes inline_field_paragraph_from_facts to require spans as a slice of `(Range<usize>, Option<Range<usize>>)` pairs at text23285. The real inactive producer at content_control1773 still pushes bare `start..source.len()` ranges, then passes `&spans` at1781. That is the old `Vec<Range<usize>>`, also retained as the existing InlineFieldProjection.content_spans at1794. Its final input-context argument is legitimately None. The active parse_content/project_complete_inline_fields path is migrated, but this second existing production caller is not.

This is a concrete shared-signature/caller inconsistency in the finite candidate, separate from its honestly deferred copied-row transport, cost or final group commit. It prevents this placement seam from forming a coherent Rust unit. No compiler was run, so this is a static type-contract finding rather than an observed E0308 or semantic RED.

Recommendation: reconcile this exact inactive caller with the chosen range/window representation while preserving its actual original content_spans payload and public result shape. Every window here must remain unavailable/None, with no invented parent/root/context or new capture activation. Keep ordinary bytes, Results, argument order, source behavior and actual None allocation/header costs explicit. Do not silently add optional scratch backing to make a compile error disappear or change a whole-source range into a reader-local range. A different normal author should choose and disclose the smallest real representation/caller correction before independent affected assessment. Do not repair inside this review.

## Placement semantics assessed

The existing component map now holds producer physical range separately from optional parent/event-window/reader-local range. The old physical-only consumers select .0 at candidate text23976,24044,24333 and24842. This preserves their previous source-domain operand instead of accidentally substituting reader-local offsets.

The C original reader records before/after event lengths beside its existing consumed span at candidate content_control4014 and4380. Its active call forwards actual input_parent and source_origin at4406. The extractor restores reader-local coordinates using that actual origin and checked addition at candidate text23352. Default numeric zeros are confined to the None input-context case at23295 and cannot themselves create a Some observed window. Original raw slice and mapped-source uses retain the same physical span .0.

Hyperlink import uses the actual successful append_run_events base at candidate text31265. The child context's imported selection starts at event1, and candidate text31329 relocates parent/window indices by that real base with checked subtraction/addition. The local child reader range is separately translated to the containing reader position. A missing append base yields an unavailable window. It does not substitute a physical byte minimum/maximum for an event parent or manufacture a lexical ResultRoot. Actual old mapped/constructor relations remain necessary before any future group uses this DATA.

The Begin invalidation at candidate text24049 and changed-count invalidation at24923 remain present. Splitter, old Outside decoder, materialization/source-copy/registry and actual model-splice policy are not relaxed by this seam. All23 existing controls remain byte exact. These facts are preservation scope, not proof of complete grouping or new healthy applicability.

## Explicit remaining boundary

The proposal correctly identifies capture-row lifetime as a real prerequisite: existing context_close/context_text consume lexical rows, so copying a postdecode mapping alone cannot prove a complete repeated-shell source view. Its rejection of missing-parent-to0 and original-index overwrite is substantive. The old draft's copied_context is not silently adopted. Actual original row lifetime, repeated-copy occurrence transport, input_openings identity, final Field/Outside ordering and atomic event/Run/member/index relocation still require concrete implementation and separate assessment.

Widened map/span header and capacity, None storage, clone/Arc operations, fallible staging and failed-prefix work are explicitly unfinished. Genuine scoped-reader grouping, Outside/fold, wrapper/shared-Run, source-copy/summary/error, overflow and ordinary None controls remain due. Their absence is not manufactured as another defect in this deliberately bounded proposal, and none may be waived when the actual complete implementation is prepared. The present proposal cannot be applied as a completed full-A fix merely because its metadata is source-pinned.

Apart from D1, no concrete additional defect, smell or nit was found in the implemented placement subset. Review ended. Root owns later contract/source disposition, different remediation, actual source freeze and compiler/control qualification. No Source/B authority, provider/client/HLD/resource or sprint completion is inferred.
