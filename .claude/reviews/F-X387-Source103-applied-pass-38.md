# F-X387 Source103 applied microscope pass 38

Disposition: 1 defect, 0 smells, 0 nitpicks. The concrete defect is in one newly migrated test call. No compiler or runtime outcome is claimed, and this report grants no parent GREEN, LOCAL or final acceptance.

## Authentication and scope

Read the actual sealed Source103 HANDOVER first, 8060 bytes, SHA-256 `8ca0f6baa10f7261072dc46040b18bff368d8de01b8bc5357b3cf8069a66e90d`. All 24 members of its members-array manifest authenticate. Manifest SHA-256 is `dd7da4e2e4019ac95cdb3516ba73f2fd7af39200daea90effa014b0513272485`. Frozen final comparison is 4337814 bytes, SHA-256 `2b881219b5440615b218f44fd0230be048e06a762b32ac2728df35b655a52eaa`. Progress is 375456 bytes, SHA-256 `4f822ba81f0256a2ebc078feb03c70d598dae319245187c465d95358a503164e`.

Assessed the complete actual delta against the independently reviewed lineage contract `e5591b98edd194cced9a686993dc8a2623c77929e13f95dff0ff3a960e58d8c6` and INT adoption at `.claude/plans/F-X387-design.md:12074`. Canonical entry is 1367671 bytes, `d380d004a6fc9e18a1f0bb95d26c499195dee48748c169a68140064186b90c16`. I did not author that contract or this implementation.

Both 7109-path tracked inventories differ only at crates/rdocx/src/comparison.rs. I independently compared complete functions against the packet's Source102 comparison.BEFORE: nested mapper including counterpart identity, qualified leaf mapper, prepend helper, metadata/key helper, global GuardField Eq and whole original issue425 function are byte-exact. Removing the two explicitly amended test functions leaves the whole remaining test-module suffix byte-exact. The ten-selector roster and unchanged expected counts remain their existing source obligations.

All Rust citations below name `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs`. No mutable tree, controller output, target or binary was inspected.

## Defect

### D1. Repeated Vec indexing prevents the new coordinate test from borrowing the observation slice beside its mutable Field

The first direct stage call in the coordinate test takes `&mut actual.0[0].fields[0]` at `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs:77097`, then the new trailing operand takes `&actual.0[0].field_observations` at line 77102. The first operand borrows actual.0 through its indexed mutable access for the call. The second independently indexes that same Vec immutably. Rust cannot split two fields across those separate Vec IndexMut/Index operations, even though the intended GuardItem members are disjoint.

Bind the selected actual GuardItem once, then borrow its fields and field_observations as distinct members for this existing call. Preserve all test inputs, assertions and expected2 stages. The production helper already has an actual GuardItem reference and accesses disjoint members directly. The other three direct calls pass separate local GuardField values, so they do not have this repeated indexed-owner problem.

This is a source-level borrow defect, not an observed compiler diagnostic or runtime failure. It does not justify cloning the observations/source payload to avoid the borrow or weakening the required new operand. INT owns finding registration and the separate bounded correction.

## Production lineage assessment

The substantive adjacent-edge predicate at `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs:19240` uses actual retained role/story, nonmissing equal part hash and the same live physical-part allocation. It validates selected projection owner, physical length, view/source length and source bounds before comparing path lineage. The parent path must be the exact prefix, followed by captured7/parent-slot. Exactly one additional result interval and an equal retained ancestor prefix distinguish a real adjacent child from a skipped generation. Physical container/control tail steps are retained. The additional interval is checked against the parent's actual source length, without requiring a whole shared-run child envelope to fit inside its cache cut.

The marker helper at `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs:19303` checks every supplied adjacent edge, then retains the old actual root-projection mapping and selected-child marker containment. Producer entry and both close paths resolve the live stack from the same SourceSnapshots at lines 22151, 22394 and 22846. Actual association ambiguity, role, story, path and slot remain conjunctive. Entry uses the current ancestors before pushing the selected child. Close uses the surviving stack after the actual child pop. Missing or mismatched facts decline only optional projection.

Postqualification staging's new observation operand at `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs:12908` selects one actual observation at each result_path prefix under the same field_index. It preserves the selected endpoints' source bounds, part/stamp/hash, physical allocation, slot and retained lineage. Every adjacent pair uses the same predicate. The old row route/owner suffix, child part, parent stamp, start/end token and attached coordinate checks remain. The unchanged old nested mapper still owns source budgets, preorder Results, recursive full Eq, whole-call actual-value/coarse-record rollback and delayed coordinate commit.

New local Vecs borrow occurrences and own no Field, Source or Arc payload. Their real header storage, reference pushes, exposed capacities, binding/filter/path/ancestor visits and failed prefixes are charged through existing checked units at the actual executing branches. Work invalidity remains sticky and does not introduce a semantic Result. Display/capture absence still stays unavailable. There is no inventory/hash/XML replay, new observer, source permission, allowance, wanted-copy normalization or guard rollback clone.

I found no additional defect in this bounded production delta. That source assessment does not establish that all real positive premises now succeed in execution.

## Additive controls and qualification limits

The deep test at `.claude/scratch/F-X387-Source103-result-lineage-20261202/comparison.FINAL.rs:76427` adds real parsed root/middle/descendant checks, with actual differing paths, valid adjacent pairs and skipped-parent refusal. The coordinate test at line 76942 adds real sibling refusal and an equal-byte independently parsed physical-allocation negative. Neither test's authored XML or expected2 count changes. Existing independent Simple baseline, leaf data handback, semantic/refusal/coordinate/work/restore assertions remain. D1 must be corrected before those retained runtime obligations can be qualified.

The genuine Source102 predecessor remains six whole passes and four failures. Source103 is a second repair candidate, not a predicted ten-body GREEN. All ten complete bodies, including original issue425's unchanged preceding cases and later tails, remain required. Current applied qualification must retain actual first failures and unvisited tails. The earlier key both-state PASS and historical lower26/Native44 keep only their recorded epochs.

No compiler, runtime, source edit, formatter, target or executable action was performed by this audit. Root's unrelated latest F358 check receipt does not qualify this source. A4/A7/A8/A10 material and all provider/client/resource/Word/schema/hash/SemVer/F321/final gates remain outside this verdict.

## Counts

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

The review ends with this report and returns remediation and execution authority to INT.
