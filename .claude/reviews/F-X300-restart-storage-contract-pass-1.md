# F-X300 restart storage contract review, pass 1

Independent reviewer: cell_picture_review. Preparation author: s96_parallel_readiness.

Verdict: 2 defects, 0 additional smells, 0 nits. This source-only candidate is not ready for storage/work-contract adoption. Q07, physical charge and projection choices remain unapproved. No code or candidate was changed. No import, build, test, fixture, writer, measurement or native action ran.

## Authenticated scope

Reviewed the complete storage packet at `/private/tmp/s961-f300-restart-storage-contract-closure-1`, current F298/F300/F286 contracts, the consumed owner-threading successor and affected Engine producers, matchers, quota helpers, wrappers, transfer, promotion and measurement paths.

- MANIFEST.json: `a5ee8ba6f24203c968bee8805048f5a7bfff8fca7ab680a19d5ed276da50be16`. All 4 members match their declared hashes and lengths.
- REPORT.md: `7237f239d30813c5ad1c7b15c8354bed67992e5ab589b938ec764ffe5c50a191`.
- SOURCE_PINS.json: `5c5aa4ca1aaab7e3921342a9949c9bb76476ae3f38a886e67f5db4bac83b16ad`. All 20 paths match their declared hashes and lengths, including Engine `ad3168433d28927f90f288a8bfed392fff80b8c9a6f806781d3a79172837417b` and current F300 plan `490931c3e7b58d13c5e5878067eff302ea0b9fbb02b93640b90fea8666763953`.
- All 6 members of the consumed `/private/tmp/s961-f300-restart-owner-contract-closure-2/MANIFEST.json` still match. Its earlier source snapshot is not relabelled as current. The storage packet separately declares the canonical F300 plan addition in PRIOR_APPLICABILITY.json.

## Findings

### D1. Linear owner-row search introduces a quadratic matching relation

The proposed matcher searches the sparse sidecar with a simple borrowed scan for each actual NotComputed slot. All three existing body traversals call that matcher, including every element of a wholly unchanged body. See `/private/tmp/s961-f300-restart-storage-contract-closure-1/REPORT.md:32` and `:34`, and `/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx-layout/src/engine.rs:5251`, `:5263`, `:5278` and `:5295`.

For N eligible fixed-size blocks and K occupied owner rows, matching can therefore require order N*K row comparisons. This relation is quadratic where admitted K grows with N before the existing aggregate quota of 5,216 entries. With one qualifying row per block, even a first-match scan visits 1+2+...+N rows in the unchanged traversal. Checking for an ambiguous duplicate can require a complete scan. Successful owner shortcuts do not populate the memo, so subsequent traversals are not protected by an already Computed slot. The current memo performs at most one writer computation per current block index, as enforced at `engine.rs:3662` and `:3691`, with the actual fixed-size value writer at `:3717`. This finding concerns the introduced lookup relation, not the complexity of the entire layout operation.

The candidate has not closed a bounded lookup mechanism or a work discriminator that accounts for row visits independently from avoided writer calls. A writer-count reduction alone could conceal the new superlinear work. Close that storage/access contract before adopting it, preserving exact retained ordinals, ambiguous-row fallback and the existing predicate order. The finite entry cap limits the maximum size but does not remove the introduced growing relation. No measured slowdown is asserted.

### D2. The V quota formula lacks a bounded charge transport at repeated insertion seams

The declared V state is only an optional vector of mixed Paragraph/Table owner rows. Its exact proposed Q includes a sum of the corresponding A_P/A_T backing reservations, and every one of six queue insertion methods must include Q before mutation. See `/private/tmp/s961-f300-restart-storage-contract-closure-1/REPORT.md:11`, `:62`, `:77` and `:80`.

For that representation, len and capacity do not determine the mixed-kind sum. The candidate declares neither a retained checked charge/type-count association nor another concrete bounded way to transport this sum across row remapping, retirement and insertion. Recomputing the stated sum walks K rows at each reached addition. Across M additions that introduces order M*K charge visits, including pending promotion through the loops at `/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx-layout/src/engine.rs:4688`. The existing insertion methods use scalar byte counters and queue ends, rather than walking an unrelated retained owner vector, at `engine.rs:6811`, `:6868`, `:6900`, `:6925`, `:6961` and `:6995`.

Close the exact charge transport and its invalidation/drop associations, or explicitly retain this work limitation as an unresolved V design obligation. Any extra retained scalar/storage must be declared and charged. This is separate from the acknowledged unknown numeric Arc backing sizes. It does not apply to homogeneous C's backing sum, which can be computed as checked n*A_C once that value is proved. Neither alternative is selected here.

## Quota concern resolved without an additional finding

Repeated deep traversal of the existing restart payload is not required to obtain B. `RestartCache` already stores `bytes` at `/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx-layout/src/engine.rs:3499`. Candidate construction computes the deep charge once at `:6332`, assigns it at `:6343`, and existing publishers read that stored value at `:6915` and `:6978`. The entry helper is the constant-time max of two lengths at `:8160`. The aggregate helper uses existing live/pending scalar counters at `:6833`.

Thus the source does not support a claim that every proposed quota check must call the deep `restart_cache_bytes` traversal at `:8164`. D2 is confined to the newly proposed mixed owner charge, not an invented need to recalculate the old payload. Exact promotion handling must still respect the taken local queues and counter resets at `:4651`, as the candidate expressly discloses.

## Other assessed categories

- Owner, Source and first-error authority: 0 additional findings. Fingerprint-first and slot-state gates, successful writer plus note-extraction binding and actual prefix/suffix entry mappings are explicit. This preserves the prior bounded callable closure without proving the unselected F298 owner/projection contract.
- Lifetime, publication and transfer: 0 additional findings. The proposal explicitly takes/remaps the optional vector locally, drops it on failed admission/error, keeps donor refusal intact and moves the associated Engine on successful transfer. These are proposed mechanisms, not observed implementation results.
- Caller-only measurement: 0 additional findings. The actual `measure_content` path at `engine.rs:4322` uses fresh paragraph/table measurement and FontManager work without accessing Engine restart or payload queues. Its font effects do not become owner identity evidence.
- Payload admission and public compatibility: 0 additional findings. Old payload admission precedes optional metadata admission. Unknown charge, overflow or metadata allocation failure declines keys rather than changing old payload acceptance. No new public surface or representation selection is granted.
- Physical memory and final evidence: 0 additional findings beyond the packet's explicit blockers. Weak backing after strong expiry, the fixed Engine field, actual vector capacity, allocation transients and ordinary/private ownership accounting remain real obligations. The packet does not claim these values, equivalence or performance were measured.

## Remaining boundary

This pass does not approve Q07, a backing-charge convention, F298, F300 or its F306 provider gate. Original F286 mandatory-representation failures, including the 28 BodyStory fingerprint differences and LocalCell raw-byte failure, remain unchanged. Ordinary/private, work, lifetime, final hash/font/native/memory and integrated-source obligations remain pending. No comparator normalization, surrogate history or favorable fallback was authorized. Review ends with this report.
