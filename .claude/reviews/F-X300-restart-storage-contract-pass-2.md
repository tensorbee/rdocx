# F-X300 restart storage contract affected review, pass 2

Independent affected reviewer: s96_parallel_readiness. Successor author: cell_picture_review. This reviewer authored the original P1 storage proposal and therefore does **not** independently re-review or approve its unchanged categories. The actual prior independent Cell review remains the authority for its original assessed scope.

Verdict: **0 defects, 0 additional smells, 0 nits in Cell's D1/D2 successor delta.** D1 and D2 are closed at the proposed source-contract level. No implementation, storage/representation selection, Arc layout, projection, actual charge, work/lifetime result, F300 approval or F306 provider credit follows.

## Authenticated boundary

Read the full successor REPORT, exact D1_D2_ONLY.patch, HANDOFF, APPLICABILITY, manifest/pins and preserved actual two-defect review, then checked the changed access/charge contract against the actual Engine matchers, body replacement and quota/promotion seams.

- Successor path: `/private/tmp/s961-f300-restart-storage-contract-closure-2`.
- MANIFEST SHA256: `57c677d3b12fb1901b55104e57d8646d218dfa772a0c4073d468254b127879d4`.
- REPORT SHA256: `ee9f0fbf24820c4f3e1e6a519e45b9abb9db183086975037a9dcf66cbb54a353`.
- D1_D2_ONLY.patch SHA256: `d89960f53a98a5194ac2bd011e208a34741785dd27376e37320fb65a7d8b44b4`.
- SOURCE_PINS SHA256: `b8f7441392437a702365d9294af00e3ab3b876ab4802a616c8d17bab6a21577e`.
- Preserved actual pass1 SHA256: `7c4193e7430ff2e42c192d72f05cd5d18d721f702fc5679156c43d65178839b6`.

All five successor members and all 26 external pins authenticate by SHA256 and length. The retained original four-member manifest also authenticates. A fresh in-memory unified diff of P1 and successor REPORT equals the supplied patch byte for byte. The delta is the declared author/scope metadata, sorted-ordinal lookup, scalar conservative backing reservation, related lifecycle clarification and affected discriminators. The original two findings and source/history are retained without relabelling them clean.

## D1. Producer-sealed ordinals and bounded matching

**Closed in the proposed source contract. 0 remaining D1 defects.** Successor REPORT:32 and :124-144 replace the per-match row scan with `binary_search_by_key` on a private producer-maintained strictly increasing ordinal slice. Invariant checking is performed once at production, not rewalked for every match or hidden in debug assertions. A found ordinal may have only bounded neighbor checks. A miss, ambiguous row, wrong/dead/unqualified owner or failed exact current-owner match takes the old memo path.

This matters at all three actual match traversals in `crates/rdocx-layout/src/engine.rs:5263`, :5278 and :5295. Successful owner shortcuts may leave the current memo NotComputed, so a later traversal can search again. Bounding each search independently addresses the actual N*K relation identified by pass1 rather than assuming memo population or using avoided writer counts as a lookup-work proxy. The retained fingerprint-first and current slot gates still precede optional lookup. The old compute/identity/take transitions at :3662, :3691 and :3699, and the actual fallback writer at :3717, are not replaced by sorted metadata.

The new producer contract follows the real replacement branches at :6275-6297. Prefix entries clone the same old ordinal with priority. A suffix uses the actual old-index mapping. Successor REPORT:130-136 states the checked inverse, requires the corresponding real clone, and confines suffix destinations outside the prefix region. Carrying only the first valid copy of an old proof is an explicit optional decline for other copies, not a reassignment to an equal new owner. Fresh middle rows are generated only after actual constructor success, complete body and old payload admission. No repeated constructor or retained-row scan is introduced for each middle index.

REPORT:140 requires one in-place ordinal sort followed by one linear range/strict-increase seal before association publication. Conflicting ordinal rows retire the optional vector rather than selecting a proof. Multiple ordinals pointing to one allocation remain distinct valid rows. Sorting only metadata does not reorder payloads, matcher traversals or errors. Producer remap/sort/sealing work and transient allocation/stack accounting remain explicit, rather than disappearing inside the lookup claim.

The affected controls at REPORT:162-163 cover sparse/absent/edge ordinals, duplicate rejection, moved suffix, prefix overlap, shared allocation at different ordinals and actual comparator/producer visits. Deliberately restoring full scans must be visible independently from writer reduction. These controls are proposed and unexecuted. The bounded N*log(K+1) lookup relation is a source algorithm contract, not an observed speedup.

## D2. Scalar conservative backing reservation

**Closed in the proposed source contract. 0 remaining D2 defects.** Successor REPORT:62 and :148-156 replaces the mixed V sum with checked `n*max(A_P,A_T)` and requires both actual target backing proofs. Homogeneous C remains checked `n*A_C`. With nonnegative verified backing sizes, the V expression is at least the previous mixed sum for every row-kind composition. It can decline optional metadata sooner, but cannot admit a row set by understating the replaced sum or deriving a maximum from only currently present kinds.

Q is checked F plus actual capacity times row size plus that scalar backing reservation. Computing it needs len/capacity and proof inputs, not Weak upgrade, type histogram, row walk, source/model read or a retained mutable aggregate. Changing length/capacity affects the next scalar check directly. Dead/live Weak transitions do not lower the reservation. Unknown proof or arithmetic/capacity failure retains the existing optional-decline behavior.

The actual old restart payload already stores its scalar byte charge in `crates/rdocx-layout/src/engine.rs:3499`, assigned only after deep construction/admission at :6332-6343. The existing aggregate helper at :6833-6865 uses queue lengths and stored live/pending byte counters. `restart_cache_entries` at :8160 is the actual page/checkpoint max. The successor explicitly consumes these values instead of repeatedly invoking the deep traversal at :8164. The prior review's resolved concern about old payload recomputation is preserved, not promoted into a new source defect.

The changed reservation applies at the six real insertion seams :6811, :6868, :6900, :6925, :6961 and :6995 without changing their existing early returns, payload eviction/mutation or error behavior. It introduces no per-addition row walk. REPORT:154 preserves the disclosed treatment of taken pending queues and resets at :4651-4696, including physical outstanding locals and reallocation transients. This affected review checks that D2 adds no new invalidation/type-count association. It does not independently reapprove P1's entire original admission/promotion contract.

The proposed mixed-kind/unequal-proof, overflow, capacity and exact payload-boundary controls at REPORT:164-165 are sensitive to the changed formula and missing proofs. They remain unexecuted. Both backing values, actual row/vector/Engine sizes and physical memory observations remain prerequisites, not numbers supplied by this review.

## Lifecycle introduced by this delta

**0 additional findings in the changed lifecycle.** Only replacement creates/rekeys ordinal rows. Matchers and queue publishers borrow them without rekeying, while existing clear/drop paths destroy the vector and successful compatible transfer moves the same associated Engine. Sorting/sealing is completed while the vector is locally held before new association publication. It creates no extra model, owner table, epoch, charge history or public mutable ingress. This delta does not turn the private ordinal invariant into Source, graph or model-equality authority.

Capacity growth is charged at actual resulting capacity and failure can retire optional metadata. It cannot evict or reject old payload merely to keep keys. No new free-None claim, cap increase, optimistic backing assumption, repeated favorable reserve/shrink retry or Weak-lifetime exemption is introduced. The previous independent review's unchanged owner/first-error, lifetime/transfer, caller-only measurement and compatibility analysis is reused only in that review's original scope.

## Remaining boundary and handback

The selected F298 representation and actual projection/immutable-owner mechanism remain unimplemented and unapproved. Exact Arc allocation backing at supported target/toolchain/configuration remains unproved. C requires A_C. V requires both A_P and A_T even for one-kind rows. Actual fixed Engine footprint, capacity, strong/Weak/COW effects, physical allocation/transients, error/lifetime equivalence and real count/memory outcomes remain missing. Logical quota arithmetic is distinct from allocator layout, Engine object storage and RSS. Unproved charge declines/unqualifies metadata, not its original payload.

The earlier independent pass1 is preserved with its original 2 defects. This successor supplies proposed fixes for those two relations, not retroactive evidence or whole P1 approval. Original F286 failures and all-mode/history/calibration obligations, F295 work gates, F/I/T/SA, Q07 and the14-draft barrier, full F300/F306 provider/final obligations and ordinary/native/hash/font qualification remain unchanged.

No source, canonical contract, candidate, previous report or evidence was modified. No prototype, compiler, import, serialization, product control, test or measurement ran. Only this private affected review file was written. Review ends here.
