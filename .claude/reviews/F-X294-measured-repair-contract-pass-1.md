# F-X294 measured-repair source-contract review, pass 1

Independent reviewer: cell_picture_review. Proposal author: scope_successor_design_review.

Result: **0 defects, 0 smells, 0 nits** in the finite proposed contract. This is independent source and mathematical review of an unadopted candidate, not implementation approval, a Native test result, a performance result or a production lease. The 14-draft barrier remains unchanged.

## Authenticated scope

Reviewed all four packet members under `/private/tmp/s961-f294-measured-repair-contract-1`, the complete current approved F294 plan, the actual affected reader/guard/alignment callers, and the separately retained symbolic source/result.

- MANIFEST.json: `32d79cca712502b6bb16fde4e35d95604bc94dbfc638d72cb97c670bcf5df15b`.
- REPORT.md: `ec9ef27334d2736be1febe4e035792b1e8338576b93e7d318e30cdb23af48618`.
- ALGORITHM.md: `94b4c2edd55125d56536470fff905aa4efd99f1cef32ac41e12ffb381fa37d74`.
- SOURCE_PINS.json: `5f59f9df5a9c1f0283cc99b8a7eac9ed0514a0020603736cbb59eb7ca80bbea1`.

All four member hashes/lengths and all 21 external source/evidence pins match. Actual canonical `crates/rdocx/src/comparison.rs` is SHA-256 `81ece4f360419211bf02c3210be9581263a5d8cc77f37fe519231c2b8a2fa3f9`. Independently compared the complete current `align` function with retained REFERENCE_RUST.txt. Its bytes match exactly at SHA-256 `2bf81036db385ecf87cecaa372dea1ba41a1f44725e22b0214c052105cfc8587`.

## 1. Actual body-range reuse

**0 defects.** The proposed edit is exactly the two operands named at packet `REPORT.md:48`. Current `crates/rdocx/src/comparison.rs:8265-8298` obtains the main part, validates UTF8, optionally creates the masked owned String and coordinate projection, then calls `main_body_source` before either repeated extraction. The selected `source` remains immutable and live through both consumers.

`main_body_source` at `comparison.rs:24358-24421` has local reader/buffer/depth/namespace state. `extract_body_inner` at `:24434-24437` repeats UTF8 validation and that same scan on the identical bytes before applying the same returned range. It does not add a typed model, Field identity, Source callback or mutable ledger. Reusing the first successful range therefore preserves the relevant deterministic input/error and physical-coordinate authority.

The contract keeps the actual typed wrapper parse and `guard_source_body_at` arguments/order, including bindings, source offset and masked coordinates. It does not replace the guard's source with a model, consume another part, keep a cross-call range cache or adjust an existing offset/BOM policy. Its explicit allocation/OOM limit at packet `REPORT.md:53` avoids claiming universal allocator equivalence.

## 2. Exact matching and delete-first proof

**0 defects.** The old recurrence and trace are exactly `comparison.rs:22098-22125`. Equal heads match immediately. At unequal heads, original deletion wins when the two remaining LCS lengths tie. The unchanged emitter at `:22127-22153` pairs each gap positionally and preserves deletions, insertions, sentinel and tail behavior.

The common-prefix argument in packet `ALGORITHM.md:9-13` is valid even for duplicates because each equal head is forced by the old trace. Removing that prefix changes neither the suffix recurrence nor its offset-restored output. It does not justify suffix trimming. The retained `[a,b]` versus `[b,b]` counterexample demonstrates the different complete pairing produced by forcing the suffix.

For the fully unique domain, the proof at `ALGORITHM.md:36-47` identifies the old first match as the earliest edited position capable of starting an optimal remaining chain. If the old trace deleted that position's unique original owner, any replacement chain of the same length would either start earlier in edited order, reuse an impossible second owner of that key, or permit the deleted pair to be prepended and exceed the optimum. Those alternatives contradict the premise. Before the owner is reached, deletion remains feasible and wins the old tie. Induction gives the exact old match sequence.

The proposed suffix lengths and greedy selection implement that characterization. A selected pair with an adequate original position leaves all greater-original successors admissible. A feasible chain longer than the remaining optimum is impossible, so `L[t] == R` is the exact feasibility condition. This proves the matching sequence under the stated uniqueness domain, rather than merely an LCS length or an arbitrary LIS parent chain. Passing those matches to the unchanged emitter closes the full paired-output contract.

## 3. Lookup, rank and fallback boundaries

**0 defects.** Packet `REPORT.md:62-68` and `ALGORITHM.md:49-83` require full-input uniqueness, including the prefix, rather than opportunistically admitting a unique residual. Borrowed sorted views certify exact String equality and retain original indexes. Traversing pairs in edited order preserves the required tie domain. No hashes, normalized keys, model equality or pointer identity replace String equality.

Reverse rank `N-x` maps greater residual original positions to smaller ranks. Processing pairs in reverse edited order makes the prefix-max query over ranks below the current rank exactly the suffix-chain recurrence. The specified overflow rule terminates an update only when its mathematical next rank exceeds N, never by wrapping. Empty/one-sided inputs, zero common keys, rank endpoints, checked dimensions and additions remain explicit implementation obligations.

`Some(empty)` is a qualified empty match set. `None` means duplicate, dimension or optional metadata decline. Both complete old-DP fallback and proven-prefix residual DP with restored indexes preserve the same output. The contract requires all optional metadata reservations to be fallible and all fast metadata to be dropped before fallback. It does not surface a new public error, introduce a quota, retain a cache or grant Source/resource credit. Actual sort implementation, capacities, allocator overlap and checked Rust arithmetic remain reviewable implementation facts, not results supplied by this pseudocode.

## 4. All current alignment consumers and source boundaries

**0 defects.** Independently inventoried every production `align` invocation in the current file. The packet roster at `REPORT.md:70-87` covers actual note-reference owners (`comparison.rs:4330`), body/kind pairing (`:12088`), ordinary and complex runs (`:15055`, `:17983`), shell and grouped-word segments (`:16125`, `:16200`), typed projection slots (`:16683`), rows (`:18761`) and content controls (`:19513`). The diagnostic invocation at `:15290` remains separately identified.

All calls supply already prepared String slices. The proposed helper changes neither signature construction nor later model/Field equality. Shell offsets are restored by the existing caller. Projection membership, duplicate/omitted-unit errors and segment ownership remain in the caller. Actual run spans, note-owner correlation, row/control source emission, Field refusal and downstream publication remain untouched. Exact full output equality therefore preserves these caller decisions without skipping their distinct proofs. The separate quadratic `pair_gaps_by_kind` matrix is expressly outside the selected optimization.

## 5. Evidence, work and observer versioning

**0 defects.** The actual count cohort remains a prefix-5c artifact observation with 24 successful children, eight equivalent paired outputs and 20 recorded true guards. The existing receipt audit remains authoritative for that bounded evidence. None of it is a build of the candidate or a latency attribution.

Read the retained symbolic program and RESULT.json without executing them. The recorded 106,276 unique pairs plus 16,129 duplicate-prefix pairs corroborate the matching characterization and prefix property on their finite domain. The implementation computes suffix chains quadratically with a mathematical dictionary. It is not a Fenwick or Rust execution, allocation test, Native proof or performance measurement. The candidate states this boundary accurately at `REPORT.md:29-31` and `ALGORITHM.md:85-87`.

Packet `REPORT.md:97-101` preserves V1's actual historical matrix-loop invariant and artifacts. A future V2 needs separately reviewed source/artifact/collector provenance and actual branch, comparison, DP, Fenwick and emitted-entry counters. Original/residual dimensions are metadata. Failed fast attempts must remain observable before fallback, and checked-counter overflow must invalidate the observation. No existing V1 outcome is relabelled as avoided work or a new algorithm count.

## 6. Remaining local and final proof

**0 defects.** The discriminators at packet `REPORT.md:107-120` reject arbitrary optimal chains, suffix trimming, residual-only uniqueness admission, hidden metadata failure, offset drift, source/Field boundary crossing and skipped late refusal. Genuine old-source work sensitivity must remain distinct from a missing new helper symbol. The actual implementation must freeze exact local work predicates before execution and preserve complete public successful and failing operations.

All original A294-1 through A294-6 remain. The original 48 pre-repair calls and required 24 final repaired comparisons, full public clock, fresh byte-open history, alternating order, complete destinations and final integrated risk/hash/font/typing/package obligations are retained at `REPORT.md:124-130`. Unexpected output changes block acceptance. The proposed HLD list names architecture and testing, while packaging and binding contracts remain unchanged inputs. Any actual expansion of those contracts requires a revised list and design.

No new user policy question or automatic approval is inferred. Canonical amendment/adoption, claimed implementation, actual source-bound RED/GREEN and work controls, implementation microscope, any V2 admission, final ordinary artifacts and consolidated performance remain pending. No prototype, prepared program, product, compiler, test, import, oracle, fixture, timing or native action was executed during this review. No source, plan, tracker or canonical file was written. The review ends here.
