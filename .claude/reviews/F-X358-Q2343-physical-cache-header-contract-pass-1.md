# F-X358 Q2343 physical-cache header contract pass 1

Independent bounded contract assessment by Codex of the proposal authored by Root INT. The reviewer did not author or adopt this proposal. This is not an implementation review or source grant.

## Scope and identity

Read first `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/Q2343-PHYSICAL-CACHE-HEADER-PROPOSAL1-20261204/HANDOVER.md`, then its whole proposal/pins and the frozen Q2341-PHYSICAL-CACHE-HEADER-CONSTRAINT1 HANDOVER/pins. References beginning `proposal/` resolve to the Q2343 packet. References beginning `frozen/` resolve to the Q2341 constraint packet.

All three proposal manifest members authenticate. The7302-byte proposal SHA256 is `7ec8dd03f37ff76703ed1f6b93b9825f4646cd5e5e39ffb242c40d4b3514ce67`. Manifest SHA256 is `179e4641781bb1efa3f12ba779c89ac9f2a84e383d7287eb28c62a6dac8d4d76`. The whole immutable text snapshot is3982980 bytes, SHA256 `aa6c7879a6c4ba9f93431ea25f3b48daa450b9a3b131509467c04bbc46cbb113`. The relevant carrier, record filter, builder, three callers and synthetic-wrapper seats were inspected directly in that snapshot. Current canonical Q2343 is direction-only and does not grant this implementation.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Checked relation and scope

The concrete source/target relation is the one actual physical_cache_run call. The source is the same runs[run_index] borrowed by the existing complex-field event loop. The target is freshly constructed by that builder after its original root-record copy and before cached_runs push. This is a defined private derived-header producer, not a generic recipient or public assignable capsule. See proposal/PROPOSAL.md:15 to 17 and frozen/text.CURRENT.rs:27226 to27248 and28641/28666/28674.

The source carrier must be genuinely Run-kind Observed. The complete current source filtered metadata and parallel-array shape are authenticated against its saved classified snapshot. The complete target filtered metadata must then match that same snapshot independently. A public metadata edit, lost required record or changed classification cannot be repaired by copying the capsule. Required fields/relative attribute-record ordinal and genuine physical frame are copied from the actual source, not inferred from target equality, serialized output or fresh readback. Unobserved, observed-empty, Invalid and open/Unknown/Closed remain distinct. See proposal/PROPOSAL.md:21 to 26 and frozen/text.CURRENT.rs:2578 to2613 and2710 to2756.

The different filters are handled explicitly. WordRootRecords accepts root-attribute OR run-local-binding records, while physical_cache_run preserves its old root-attribute filter. If that existing projection omits a required classified record, the contract requires Invalid/unavailable and forbids widening the copy merely to obtain success. Combined root/local flags at the real producer remain subject to the same exact record comparison. See proposal/PROPOSAL.md:22 to 24 and frozen/text.CURRENT.rs:2595 to2612,20937,22137 and27238 onward.

The helper executes only when that builder creates a cached root for the physical index. Additional selected tokens append to the existing root. A distinct real partition owes a distinct copy. The actual content, EmptyResult and Raw branches keep their original selected payload behavior, physical index and cached_physical_runs relation. Later content/raw mutation cannot suppress the normal current-integrity checks at use. See proposal/PROPOSAL.md:7,26 and38 and frozen/text.CURRENT.rs:27226 to27248 and28612 to28688.

Synthetic field_run is explicitly outside this exception and stays Unobserved. Q2342's separate complete Field-clone correction is not widened or replaced by this proposal. No full Run/child clone solely for header transport, new bank/parser, Source permission, model hold or child-source namespace upgrade is selected. See proposal/PROPOSAL.md:9 to 11 and26 and frozen/text.CURRENT.rs:23108 onward.

## Work, failure and pending evidence

The proposed copy uses real NamespaceConstructionWork from the same initial construction request, forwarded through existing ComplexFieldProjection and private builder as needed. Old/unobserved callers pass None. Ordinary selected acquisition still retains actual DATA with no numerical report, not zero cost. The actual projection struct/caller seats exist in frozen/text.CURRENT.rs:28167 and28303 onward. The implementation must complete that private work-borrow forwarding at every affected construction/destructuring seat.

Both independent record comparisons, bytes/rows, actual attr/frame visits, fallible String/byte/descriptor capacities and successful frame holds are charged where reached in the initial domain. The contract expressly forbids a temporary RubyPublicationWork ledger, clone-then-invoice or post-hoc conversion from copy_for_publication. It creates no allowance, refund or reset. Metadata failure yields Invalid while original selected payload, old parser/Result and later-error priority remain unchanged. See proposal/PROPOSAL.md:30 to 34.

Required evidence remains genuine original private Drawing/body parsing with ordinary work None and selected Complex result roots, multiple tokens, EmptyResult/Raw, repeated partitions, source/target mismatch, Unknown/local partners, authored/synthetic boundaries, one-copy frontier, reserve/overflow/later-error prefixes and drop/COW. No fabricated Observed fixture or helper-only positive can replace the actual producer path. All controls are unrun and the source snapshot is uncompiled WIP. See proposal/PROPOSAL.md:38 to 42.

The narrow contract is clean. Root must adopt the concrete amendment and obtain the exclusive owner ACK before this producer changes. Actual applied review must verify the sole-call census, source/target checks, initial work, all old69 body preservation and unchanged current/Source semantics. Compiler/runtime/client/HLD/resource/provider/final gates remain separate. No moving source, held tree, source/status edit, Rust, target, process, network or cleanup action occurred.

END. Return to Root without remediation or implementation grant.
