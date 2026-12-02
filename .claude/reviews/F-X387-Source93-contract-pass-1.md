# F-X387 Source93 reprojection oracle contract, pass 1

Independent read-only assessment of the test-only Q2089 proposal. Defects:0. Smells:0. Nitpicks:0. The correction is source-backed. This is not an applied source review or a passing runtime result.

## Scope and identities

Read the complete Source93 proposal at `.claude/scratch/F-X387-Source93-reprojection-oracle-proposal-20261202/HANDOVER.md`,11787-byte ad8256326975751507fbc0d4feb6d0b75444bc1cf2e19d1f6c3f53737b262e24. Read the actual current constructor adoption, continuation/finalization, wrapper/control paths and complete extended test block. Current worker lower text is2823238-byte e2cf816772fff47a5a7f59206bc8d72e0c9cad07d5020309c96e0198d9043045. I authored neither this proposal nor Source91's implementation/test increment.

All source citations below refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx-oxml/src/text.rs` unless revision.rs is named explicitly. Actual Root29680/personally waiteda21eec outer1, three child ENDs/nine guards,18 complete lower passes and1 failed body remain their actual historical Source91 epoch under40MFd37c2b73. No execution was performed by this review and no failed or unvisited assertion is reclassified.

## Defects

0 defects.

The contract correctly distinguishes a constructor's live entries before finalization from its compacted physical vector afterward. At text.rs5623-5640, Completed adoption permits a consumed slot only inside the actual replacement span, marks its previous owner superseded and otherwise marks the constructor incomplete. At5650-5688 it sets the current consumed owner, retains actual opening/origin operands and appends the new nonsuperseded row. begin_reprojection6060 and end_reprojection6080 maintain the real replacement span but do not compact that vector. finish_completed5402 checks bitmap/replacement completion and retains only nonsuperseded rows at5421. The final finish path also enforces current/completed state. A raw vector cardinality oracle before that frontier is therefore not the final cardinality invariant.

The current failing assertion at text.rs43019 follows the separate own-Simple binding and same still-empty completion-holder checks at43007-43018. Replacing only that pre-finalization row access with a unique !superseded iterator preserves its intended deciding object. The proposal requires a first current row and no second current row, rather than accepting any matching row or expecting the observed vector length2. It retains count1 after finish_completed and again on the returned immutable constructor. That is a stricter, phase-correct conjunction and does not loosen the final constructor contract.

The proposed geometry is independently authored in the existing fixture at text.rs42792-42830: ins/moveTo openings37/40, control118 and opening7, original starts145/148, exact literal source lengths and root/anchor/link lengths. The current produced source is the raw revision itself, so its control range is opening_len..opening_len+118 and opening is opening_len..opening_len+7. These are not numbers inferred from the failed result.

The actual constructed paragraph wrapper at text.rs18886 preserves a distinct reader-prefix displacement. The revision's content reader at revision.rs2532-2541 retains its physical occurrence and adds Paragraph to its actual route. The control branches at text.rs28470/28489 append the actual child ordinal and Control(0). Thus current physical path[0,0] and route[Paragraph,Revision(0),Paragraph,Control(0)] are distinct from original input path[1,0,0]. The proposal keeps that distinction, the actual original input Arc and exact old original/opening ranges. It does not turn a current path or bounding interval into original provenance.

The copied-opening requirements also follow the selected real source-copy wire. The old writer asserts bytes equal raw_revision at text.rs42929, the observed control has the actual physical output at42939 and the Completed adoption at5651-5664 interns each real source-opening input and copies its source/output ranges. Requiring one actual source-opening piece, no generated opening piece, exact source/output opening intervals and the same original input Arc is a meaningful prospective qualification. It is separate from the Simple's own nonempty field_sources[binding.field_slot]. No source recipe is assigned by the proposed assertion. A different genuine runtime recipe would be a new actual frontier to diagnose, not permission to overwrite the constants.

## Smells

0 smells.

The contract keeps temporary iterator/row borrows out of the mutable finish_completed call and checks the finalized row again. It preserves immutable constructor identity with the same live completion holder and freshness versus initial. It introduces no source change, new public/private helper, module, generic, trait, flag, allowance or production instrumentation.

## Nitpicks

0 nitpicks.

## Preserved discriminators and evidence limits

The original Complex/held/None/work prefix remains intact. The new materialized Simple must retain its OWN Some producer, same actual open and empty completion holder and its selected Field recipe before finishing. Those requirements would still fail if the deferred continuation were absent or replaced with a sibling's binding. The Source93 selection cannot manufacture that earlier prefix.

The final compacted count1, complete constructor, retained origin/input/opening/current geometry and returned Arc identity all remain required. The existing final observed Simple source and complete receipt follow that actual finish. Whole refresh must retain its independently completed count1, Simple binding/current/raw facts, same original input and actual final publication recipe. The inactive counterpart must still have no producer and retain its actual bytes. Both ins and moveTo, all held-source assertions and all previously unvisited tails remain in the complete old selector. No early finish, substitute constructor or manufactured Field producer is selected.

The actual vector2 did not print its flags and proves neither uniqueness of the live replacement nor successful final compaction. The proposed tests must establish those facts in execution. Their source derivation justifies the oracle correction, not a claim that production is already healthy or that the full body will pass. Any newly reached failure must be retained as such.

Qualification remains a fresh affected whole-body execution after different applied source review. The18 historical complete lower passes may retain applicability only with their entire source/test/config/profile closure demonstrated unchanged. A future one-body pass is not a new19-body batch. The separate Native correction and its original whole issue425 selector remain independent obligations. No source lease, compiler/runtime permission, LOCAL/provider or final acceptance follows from this review.

Only this review file was written. No source, plan, progress, scratch, formatter, Cargo, runtime, target, executable or process operation occurred. No held/stopped tree or controller was inspected. Review END and return to Root.
