# F-X387, Q2114 parent repair contract, pass 2

**Reviewed**: Revision 2 whole-call staging, original traversal and coarse metadata undo, against immutable Source99 comparison source. Revision 1 physical/domain/data/coordinate restrictions remain applicable. Independent contract audit only, with no source, plan, scratch, compiler, runtime or target changes.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The deep-ancestor staging defect from pass 1 is resolved by the new sequence. Insert undo still omits the original metadata bucket-presence state and therefore cannot guarantee the promised exact rollback.

## Defects

### D1, Insert undo does not restore an originally absent field bucket

`.claude/plans/F-X387-design.md:11590`
`.claude/plans/F-X387-design.md:11593`
`.claude/scratch/F-X387-Q2114-parent-repair-revision2-20261202/HANDOVER.md:139`
`.claude/scratch/F-X387-Q2114-parent-repair-revision2-20261202/HANDOVER.md:142`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:12639`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:12640`

Revision 2 specifies that Insert retains only the inserted index and changed observation indices, then removes only its own inserted record on undo. The actual existing (None, Some(record)) branch uses content_metadata.entry("field").or_default(). If the field bucket was absent on entry, this operation creates both the bucket and its record. Removing just the record on a later root/host refusal leaves a present empty field Vec instead of restoring the original absent key.

The proposed undo state does not distinguish creation from insertion into an existing bucket. Blindly deleting every empty bucket is not a complete alternative either, unless the contract proves and requires that an empty bucket could not already exist. Exact logical pre-state is promised, including coarse metadata, and GuardItem equality compares the complete content_metadata map at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:21667`. Absent and present-empty map entries are different values. Display and observation-index restoration alone does not repair this.

Recommendation: explicitly retain the original bucket presence, or an equivalent proved invariant, in the concrete Insert undo. On rollback remove only this inserted record, preserve any genuinely preexisting bucket and its prior logical state, and remove the newly created empty entry when this insertion created it. Preserve the original ownership/capacity rules, account actual exposed allocation/capacity and key/record lifetime work, and add a creation-then-later-refusal control alongside an existing-bucket insertion control. Retain actual source-derived premises and old helper Result order. No original metadata strings or full maps need to be cloned to record this distinction.

This is a contract completeness finding on the admitted helper branch and specified undo state. It is not a claim that a new runtime failure was executed or that the Source99 marker exercised this branch.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checks with no additional findings

### Deep-ancestor repair and original deciding order

Revision 2 at HANDOVER lines 36 through 54 now prepares every affected ancestor display under a root before returning to the existing root Eq. The selected leaf is excluded because its actual mapper already qualified it. Consequently the root's recursive result_fields comparison sees both projected R and P. This closes the concrete ordering defect in pass 1 without weakening GuardField::PartialEq or replacing it with a display-only check.

Preparation performs no original tree recursion, child budget check, Eq, source scan, inventory, hashing or metadata mapping. Missing/ambiguous optional proof leaves that guard unchanged instead of producing a descendant error early. The existing root shell/budget checks remain before preparation. The original preorder observation/source/budget checks and each existing parent Eq remain in order afterward. A newly valid encoding exception may expose a previously masked old error, but no new descendant-first error is selected. The additional simultaneous outer-semantic-change/descendant-budget-refusal control directly checks this boundary.

### Whole-call ownership and rollback

One journal covers the entire existing mapper invocation, including all roots and host/body recursion. An owned structural owner key uses actual item/host/body indices and the stable actual observation index, whose field_index/result_path locate the guard. The mapper does not insert or remove those structural arrays. Coarse metadata mapping only adjusts metadata record indices, so it does not invalidate these owner keys.

Every installed projection is recorded once. Actual atoms move into the existing guard while the stage owns the emptied original Vec with its capacity, removed synthetic atoms, insertion positions and coordinate plan. Coordinates remain entirely in their old epoch until all old Result operations succeed. They are outside GuardField Eq, and the contract forbids using already staged coordinates for another projection/capture. Reverse-stage restoration can recover original owned atoms, order and capacity without a guard/model/opaque clone. All old question-mark exits reach the outer restore match. Measurement overflow remains sticky work invalidity and cannot skip restoration or replace the old error.

The revised storage bound is now candid: the sum over all touched independently flattened displays, edits, coordinates and actual owner routes, rather than a false depth-independent single-buffer bound. Actual old/new capacities, moved headers, new data/domain payloads and journal lifetime must be measured. A real data Boundary allocation may occur once per independently projected ancestor display. No copied ancestor guard payload is introduced to multiply existing content overlap.

### Coarse metadata mutation seats

The actual helper validates before mutating in each of its three existing branches, and currently has no recoverable Result failure after its first mutation. A private optional undo output can therefore be published after successful mutation while the whole-call journal handles later refusals. The leaf caller's None route retains its old behavior. Replace can move the actual old record through mem::replace. Remove can retain its actual record and, for a removed final bucket, its key and emptied retained-capacity Vec. Only actual changed observation-index values need to be recorded.

Reversing coarse mutations before display restoration and delaying all coordinate commits until every root/host, consumed-count and expected-metadata Result succeeds provides the intended atomic boundary. The inserted-key distinction in D1 is the one remaining specified state gap. Ordinary allocation failure/panic is not converted into a fictitious recoverable Result or hidden panic-recovery promise.

### Retained physical, coordinate and test obligations

Revision 1's same-scan child route/domain/part/stamp proof, actual opening and closing containment, synthetic token checks, produced-data transport without inventory replay, unavailable-channel preservation and four-family atom/readonly position laws remain binding. No wanted physical data or completed receipt is copied. The global Eq, source authority, API and allowance boundaries are unchanged.

The new conjunctions require genuine R/P/C nested positives, deeper/control/disjoint cases, an independently changed outer parent with complete rollback, later root/host refusal after earlier coarse mapping, and metadata lookup failure after successful tree checks. They retain unchanged full issue425 and every earlier refusal/work/availability control. These are appropriate discriminators for the revised whole-call lifetime. They do not close D1 without the explicit Insert-presence correction and corresponding control.

## Authentication and handback

The actual two-member manifest uses a members array and authenticates in full, SHA-256 `73c167c10ed416d8e12668052f7bd01f13051d248c363433c5059d6a73370344`. Revision 2 HANDOVER is 14,965 bytes, `13efafbaa8490d0d81325e953d0874e02c96ce3a33cd64b53f40d17d62353d9d`. Prior proposal, independent pass1 and immutable Source99 source pins authenticate. Its earlier 1,310,185-byte canonical pin remains an exact prefix of the appended current plan.

Current sole plan is 1,325,537 bytes, `0ce375ffaf434dbd1998f18c82b62bc18fb2d49dbe732feb9b2712734e2b1112`. Source99 comparison remains 4,229,765 bytes, `511ceec5ac102c459f4054e168b77c53d2813688c9ce5d68d3f5229feb5fac94`. No product repair or test result is inferred from this design review.

INT must disposition the coarse Insert undo gap and obtain independent assessment of the concrete amendment before source grant. Existing diagnostic removal, current Native qualification, lower applicability proof, other acceptance material, HLD/API/client/resource, installed Word, hash and SemVer/F-X321/final obligations remain pending. END.
