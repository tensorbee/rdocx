# F358 shared capture owner contract, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed only .claude/plans/F-X358-design.md:2587 through2633 and its identical progress appendix. I supplied adjacent earlier F358 analysis and reviews, but authored neither this enum/storage/lock proposal nor its new author analysis. This is not confirmation of the earlier nested handback review, implementation approval or source selection.

Read applicable signed source custody and directly authenticated the three ordinary frozen images: T d190fa61216faed0c22c96754c82455002e22c35a7b6f24a9e5bfbc615cb468f, D f4c2baf78210319afa2568eccbbff3f0af2d74ecdc4875ee0b8d6e32a8a33fa0 and V0959b0f4f0735689dee2763c3a23755e051fb50bceeec9c1a8fa82e1f0e00737. T is signed-raise-source/fixed/crates/rdocx-oxml/src/text.rs, D is run-owned-qualifier-source/fixed/crates/rdocx-oxml/src/document.rs and V is nested-context-analysis/revision.before.rs. No recursive predecessor authentication occurred.

## Storage, initialization and loans

T:4719 actually allocates TemplateWordCapture. Reusing it as the proposed Root avoids an additional shared registry allocation, while preserving the real allocation and enlarged footprint. Unattached/Root/Nested at .claude/plans/F-X358-design.md:2595 has no Root-to-child ownership edge and requires Nested to point directly to Root. It neither clones consumption state nor stores semantic-model borrows in the capture.

The outside-Result inventory owns preattachment rows and first typed failure before a Root exists. Moving that state once and retaining an actual root handle can preserve failed registration custody without allocating a list of failed identities. Exact row conversion and context-kind fields remain explicit source gates, rather than being claimed available.

T:4028 already stores the capture Arc in NormalizedWordOutput. The actual two output initializers are T:4622 with None and T:6414 cloning its existing capture. T:3506 and3510 give the lease its self loan and restoration-only Drop. The proposed optional input to T:4762 can have a shorter, separate borrow than the returned self-tied lease. The contract expressly requires that separation and does not claim an already compiled signature.

## Collector and completion chronology

The actual D:5960 collector has six arguments and D:6109 has three. Proposed seventh/fourth inventory operands fit their stated cap. Direct source census agrees with the three reached run-collector calls, recursive block call, five root writer calls, unobserved D:8391, two direct text tests and sixteen direct run-collector test invocations. Existing old path/source/error assertions are not waived.

T:4806 currently discards the output at4811 and inherits prior/current Field, receipt and text/raw state under its old guards. The proposed output handback and attachment after those guards at .claude/plans/F-X358-design.md:2607 address actual custody without acquiring a Root lock inside inheritance. V:1297 collects before its writer, and V:1346 has later old capacity, reservation, map assembly, reparse and identity Results before assignment. Completing nested metadata after lease restoration without selecting a new error there preserves that required later old work.

D:7385 through7410 demonstrates that the root extends beyond emission and lease drop to w14 and constructor admission. The proposed both-outcome completion followed by old Err first, then root metadata, then successful Source is consistent with Q582's complete-root policy. It does not finalize through Drop or reclassify an old collector/writer error.

## Locks and remaining gates

T:4051 holds the ledger before capture access at4111. The new contract requires snapshotting a selected root under the current guard, releasing it, then locking Root, with no duplicate alias lock, Nested chain or capture-to-ledger reverse acquisition. This is a coherent required discipline, not a completed callgraph deadlock proof. Actual poison policy and concrete operations remain unqualified.

Lookup is non-consuming. Emission consumption requires rechecking under the shared Root lock. Repeated-visit legality, conversion, descriptor matching and copy forwarding remain explicit gates, as do absent-parent/standalone behavior, exact method signatures, fallible growth controls and Native cross-crate delayed error delivery. No implemented consume operation or descriptor authority is fabricated. Costs include existing and new Arc/lock/row/map work, with no funding or constant-cost claim.

Only this report was written. No source, Cargo, target, runtime, helper/controller/process, held-tree or remote work occurred. The review ends with zero findings in all categories and grants no source lease or B3/provider/formal/final credit.
