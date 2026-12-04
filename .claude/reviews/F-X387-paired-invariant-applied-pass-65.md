# F-X387, paired invariant, applied pass 65

**Reviewed**: Frozen INVARIANT4 implementation, comparison.rs only, a 629-line revision4 forward diff and the complete affected R3 plus R4 change against INVARIANT2B. Reviewed all affected production helpers, their actual callers and all seven whole paired-input controls.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Custody and preservation

Read INVARIANT4/HANDOVER.md first. Authenticated the actual 24-member manifest, 7415 bytes with SHA-256 68261c85f736f314e49453f9da9209ded7f4cfde6178dee453023062393d78c2, and all 16 actual INPUT-PINS entries. The final comparison is 4749859 bytes with SHA-256 32c1f404c51aed123049f93fef1b99365e039d337a1092e6539df03583a767ab. Final progress is 479056 bytes with SHA-256 f14f49beea1f5e267f9e0c3b778f88ddd851fe833a22944942092091df787fa7. The operative plan is 1693593 bytes with SHA-256 60c652490831ea926e99aacaf5cc97e961ef454373543dfef9bbf3a3f2e8f18d. Its adopted revision4 mechanism and the clean revision3 and revision4 contracts govern this review.

Independently authenticated the frozen worker's actual bytes and modes for all 7109 tracked files. Comparing the complete inventories against INVARIANT2B finds only crates/rdocx/src/comparison.rs changed. The 355 source hashes, 355 modes, 30 configuration entries and five HLD entries agree with that authenticated inventory. Raw and staged index before/after images are exact. The source lease is released and source remains frozen.

Applied the complete inverse in memory against the final comparison. It recovers the full frozen R3 WIP exactly. Independently compared the whole original 291-test tail against INVARIANT2B, reversing only the adopted Q2284 same-form assertion wrapper. The entire resulting tail is byte-exact. The 37 earlier empty private initializer migrations are retained. The unchanged facade is still 590b5635 with its 41 bodies. The selector list has the exact old 35 prefix plus the same seven paired-input controls, with no omitted or renamed selector. All 298 comparison test names remain disclosed. These are static preservation checks, not runtime results.

Source references below use the immutable .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/INVARIANT4/comparison.FINAL.rs, abbreviated as comparison.FINAL.rs. Lower-text references use the authenticated REVISION3-PROPOSAL-20261203/lower-text.FROZEN.rs with SHA-256 064e03fcbd2d32dee65de7c8f98015abad21d40a10f6cd68c7a0d09e7ad72ae7. Actual lower revision 0edb5ed0 and document c501e844 remain pinned and unchanged.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Actual affected closure examined

### Ordered source decisions and old semantic execution

The independent counters and sticky failure are co-owned by the existing FieldDisplayRunCursor at comparison.FINAL.rs:21125 and initialized only at the actual bind constructor at comparison.FINAL.rs:21251. Existing physical Run, owner, path, source interval and occurrence checks still establish association. The private cursor is not a Source by itself.

The scalar decision at comparison.FINAL.rs:21408 reads the actual next independent raw boundary before the unchanged semantic body at comparison.FINAL.rs:21428. An actual Empty Word t takes its exact raw row before a later same-name typed slot. Other typed events cannot pass an earlier or current unconsumed raw row. Raw and typed increments are checked and commit only after the old semantic body returns. A prior independent failure stays sticky.

The old semantic slot remains the tuple's first member. Its original model lookup, push, old typed increment and old work remain substantive. A raw-first mixed shape may still consume the later semantic t according to the old behavior. That does not grant semantic completion, and the new independent cursor does not reorder or repair that old semantic state. The second tuple member alone establishes the separate admitted source event.

The genuine special-scalar call at comparison.FINAL.rs:23645 and ordinary t call at comparison.FINAL.rs:24673 both pass the actual event variant and consume both tuple members for their separate purposes. Missing physical Run/path leaves source admission false. Independent scalar attributes still enter the same existing collector, with no fabricated semantic Text or changed readonly mask.

### Opaque, nested and fallible handbacks

The opaque operation at comparison.FINAL.rs:21482 independently selects an exact raw boundary or an unblocked matching typed fallback. Actual commentReference aliases require the real raw ordinal and typed raw_alias. Its old semantic body still executes before source commit. Its internal old fallback at comparison.FINAL.rs:21534 passes None, preventing a second independent cursor advance. The actual opaque caller at comparison.FINAL.rs:24774 uses the independent admission, preserves old semantic provenance and pending, and marks missing required Run context unavailable.

The nested operation at comparison.FINAL.rs:21545 requires the real next unblocked field slot. The actual child caller at comparison.FINAL.rs:24141 preserves semantic failure handling while separately retaining source loss. The surrounding old child occurrence and source ownership checks remain. No field is selected by equal XML or a convenient neighboring ordinal.

The optional raw-only row is reserved at comparison.FINAL.rs:21458 after the old semantic body. Reservation capacity is observed even on fault. The existing-style ProtectionRawSlotReservation fault prevents the append and independent increment. A successful row carries the actual property, raw ordinal and source interval, with no alias or scalar range. Failure makes the cursor pending and retains reached work. It neither suppresses old semantic allocation nor returns a new semantic error. Existing mandatory producer Results, old role validation and late refusal ordering are unchanged.

### Real close and coverage

The extended close operation at comparison.FINAL.rs:21574 validates only source rows bound to the actual just-closed physical start. It checks real interval consistency, independent exact raw and typed lengths and sticky failure. The old property-end updates and old semantic cursor checks remain in the same existing traversal. Some(false) is distinct from no bound row.

The Empty-event call at comparison.FINAL.rs:23988 closes immediately. A failed bound row cannot use a raw receipt. The End call at comparison.FINAL.rs:25100 still examines existing bound rows after the cached phase ends, while an inactive instruction-only Run with no bound source row does not activate a new consumer. Actual physical path construction at comparison.FINAL.rs:23485 precedes the Run binding. Existing started and packed Run controls therefore reach the close with their actual physical start.

Owner completion at comparison.FINAL.rs:25145 reuses the original typed-owner traversal before semantic vectors move. Its old count mismatch affects semantic pending only under the original semantic success predicate. Source completion separately requires the real root coverage, actual reached Run counts and no sticky binding loss. The original recursive child qualifications remain, and no new instruction-domain parser or per-pair traversal appears. Empty getter content or model absence is not positive proof.

### Empty Run and Empty rPr representation

The real raw Empty Run producer at comparison.FINAL.rs:21877 returns success only after its existing eligibility, known attributes and explicit zero-Run model coverage checks and actual boundary push. Its actual same-reader call at comparison.FINAL.rs:23943 precedes old empty_run. Only a missing modeled close may use this precise receipt. Unknown attributes, missing/nonempty coverage or failed validation do not qualify. Old semantic failure and readonly EmptyRun significance remain intact.

Checked the actual Empty rPr lower representation rather than inferring it from an empty XML spelling. RunChildAction::for_names at lower-text.FROZEN.rs:15233 selects IgnoreEmptyProperties for qualified Empty rPr. The real Empty reader at lower-text.FROZEN.rs:16446 excludes that action from both typed properties and raw extra_xml capture. Therefore <w:r><w:rPr/></w:r> has one actual modeled Run with zero modeled children. The late Empty rPr in the packed controls likewise adds no modeled child.

The native rPr arm at comparison.FINAL.rs:24058 records physical empty presence and applies the existing guard-only property projection. Independent cursor boundary arithmetic reads the real model.properties, not that projected guard default. No missing child is waived. The old ignored lower representation and the independently significant physical property presence remain distinct. The corresponding started-Run and packed closure controls at comparison.FINAL.rs:54609 exercise those actual seats.

### Work, tests and retained policy

Added cursor width is observed from the actual size delta at comparison.FINAL.rs:21264, including map capacity growth and initialized storage. Additional logical handle copies and raw source interval copies are accounted separately. Checked source selection, owner and close visits use the existing readonly binding/policy counters. Only the additional reserved raw row is charged as new dynamic source storage. No new map, transcript, parser, source scan, global observer or owned capability is introduced.

The extended all-form public lifecycle matrix at comparison.FINAL.rs:54240 covers forward and reverse raw/typed neighbors, editable Unicode, Tab and Break, real revision production, both resolutions, serialization/reopen, normalized expected facts and donor/holder snapshots. Its nested repeated-owner extension at comparison.FINAL.rs:54290 retains real child occurrence selection and atomic packages. The independent attribute matrix at comparison.FINAL.rs:54338 checks same/different instruction, qualified xml:space, unknown attributes and ordered shells across all form pairs.

The actual raw reservation fault at comparison.FINAL.rs:54481 is reached on the mixed raw/typed shape. It checks pending source loss, reached nonzero work, public refusal and unchanged receiver/donor/holder. The one-versus-three flat qualification control checks actual existing reader count and source-window growth. No source proof is injected to substitute for the public path.

The acquisition matrix at comparison.FINAL.rs:54543 includes raw-before-typed, reverse, alternating, adjacent raw, special-scalar neighbors, both physical Empty Run shapes and Empty rPr. Actual raw model counts, old semantic incompleteness, changed boundary, missing next raw row, wrong typed successor, source association mismatch and unmatched trailing raw are checked at comparison.FINAL.rs:54567. The packed cases retain real cached-phase end followed by late physical property and Run close.

The exact Q2284 same-form message wrapper is the only old assertion change. All other old predicates, expect_err calls, fixtures and atomic snapshots are unchanged. The selected ordinary two-ID handbacks, checked-host physical source association, nested transfer/discard, original package roles and existing narrow encoding domain were not changed by this increment. The prior clean affected63 production closure is retained, not replaced by a false publication observer route.

## Not found and qualification boundary

Correctness, contract, panic/fallibility, OOXML representation, tests and structural rules produced no additional finding in this finite applied review. No source permission from absence, raw skip, duplicate source advance, ignored sticky loss, new parser, changed old Result priority, disabled guard or weakened old negative matrix was found.

The actual historical Native42 result remains 39 PASS and 3 FAIL. INVARIANT4 and its extended controls are uncompiled and unrun. This clean applied review is not a compiler result, runtime acceptance, resource qualification or final provider verdict. Root must still run the fresh complete 42-selector BUILD/CAT/BODY batch under the current source and execution grants. Source/context, normalizer, provider, client, resource and final sprint obligations remain open. This pass performed no product edit, formatter, compiler, runtime, target or process action. END.
