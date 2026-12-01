# F-X374, Source13 Q1851 cleanup, applied pass 1

**Reviewed**: Exact applied one-file cfg(test) cleanup by f339. This reviewer assessed the earlier proposal and authored none of the source remediation.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Source application conforms to the reviewed cleanup contract. Compiler warning closure remains UNQUALIFIED.

## Authentication and preservation

Read Source13 HANDOVER first, all22 sealed members, current source, complete before/after images, forward/inverse diffs, call and preservation records, current contract/progress and the ended proposal assessment. Authenticated manifest `095dfa4461413f2b7e6e2fb3e371ddaa0cc58f19ac0723c7b22563058ccf2056`, every member and all four external pins. Also authenticated the immutable11-member proposal `980b9e182981390ecee5b33e594165c8a81b869f17348d3a1c37b3fb08dc9b84`.

Actual applied field.rs is1841779 bytes, `f0e6f6816fe19d4544b059baa8acc1700f0f8f385d0b80a5879321111be3bef1`, byte-identical to the complete reviewed proposed image. The actual owned/inverse diffs are byte-identical to those reviewed proposal diffs. No compilation adaptation or incidental change appears.

Independently replayed both patches with all context/removal checks. The inverse restores the complete original1842692-byte field `88ce81c04b3dffc18f061f1ccc6b3cf067beed50dcc69f9ba13d80418e31d9d5`. Independently elided only the seven explicit cfg(test) regions in before/after. Every outside byte is identical. All production, imports, existing test bodies/assertions and other observer definitions therefore remain exact.

Compared all7333 current worker tracked files and modes. Only field.rs changed between inventories. All7332 other tracked files, all modes,355 current source entries, configuration30 and HLD5 authenticate. Native Source12 document.rs remains5555496 bytes, `46de36aac535c76ad15c287b432ba1909c2cba70b0289ee14f1c96a03955f0f8`. Progress ACK preserves its complete before prefix, final progress preserves ACK, and actual worker progress equals the sealed afterimage. The ACK names current228456-byte Root contract `e3f4103b7fca32e56d182b34f038885a3833908efdeea442696fa07d6affc4f9`, distinct from the historical worker plan. Worker remains work/f-x374-codex at dd8df2fe28acc1286d916edd363aa2841e6f97f0.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Affected source checks

Worker citations below are relative to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x374-codex`.

The three removed fields previously had only declaration and initializer occurrences in actual rdocx/src. The applied cfg(test) carrier removes those values without adding a dummy read, suppression, underscore field or observer. The private helper at `crates/rdocx/src/field.rs:6089` now takes phase, batch, final_edits and slot_visits. Every actual call agrees. Removal of its sole-use remap operand deletes only two map-string counting traversals and the constant handoff1 initializer.

The five actual calls remain at7391,8391,8450,10326 and11244, with retained, cloned, fresh, final and produced phase names and original semantic positions. Batch/final slices and visits remain unchanged. Removed call arguments were pure Some references or None. They did not allocate, clone, consume receipts or run producers. Actual maps, remap operations, receipt batches, storage and subsequent drop/error chronology remain unchanged.

The helper still returns before traversal when observation is disabled. When enabled, it retains actual edit slots, cursor visits, editVec capacity and replacement lengths/capacities and pushes the same phase row. Other observer fields and both Default-based struct initializers remain. Existing non-drawing factory/cardinality controls are unaffected.

The meaningful controls `field::tests::f374_final_companion_map_keeps_actual_drawing_occurrences` at42446 and `field::tests::f374_drawing_receipt_storage_survives_a_later_identity_error` at42581 remain byte-exact. They retain genuine occurrence/width-change/final-reference correspondence, deliberate omitted-receipt failure, held copied-part custody, real storage/cursor assertions and paid-prefix storage before a later actual entity error. No test merely touching a removed field was added.

## Qualification boundary

Historical source6 Debug/map-sampling schemas remain their original observer epoch. This source intentionally omits those three diagnostic labels. Real map String storage, receipt/remap clones and physical costs remain present and cannot be called free, funded from deleted observations or completely measured by the retained partial observer.

Source13 is UNCOMPILED/UNRUN. Static deletion of the warning's identifiers is not actual warning-free compiler or strictgate evidence. Root must separately authorize the compiler lane and meaningful focused qualification after this review. No broad replay or automatic retry is selected.

Native Source11 strict Stale and Source12 body-roundtrip failures remain unchanged, with their historical first frontiers and unvisited tails. This cfg-only cleanup does not implement Q1858, repair namespace readback, refresh handles or qualify LOCAL/provider/final acceptance. Source/Word/allowance policy and49 baseline files remain untouched.

No source, plan, progress or status edit occurred. No Cargo, formatter, runtime, target, executable, environment, process, controller, probe or held worktree was accessed. Only this report was written. Review END and return to Root.
