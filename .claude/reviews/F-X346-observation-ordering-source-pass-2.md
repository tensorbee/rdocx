# F346 Q572 observation ordering source review, pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed Template's ended Q572 source correction, including its start-uniqueness argument. I authored the preceding allocation finding and contributed adjacent observation design analysis, but did not author this correction or its proof. This pass resolves that focused finding without repeating the instruction-source review. Read ordinary Rust and packet documentation. No source or shared record was changed. No Cargo, tests, allocator injection, targets, helpers, controllers, scripts, process records, held trees or stopped experiment were accessed.

## Authentication and preservation

Authenticated manifest `279e090b18a010ceaf05cb2070e1340a73a9c2aed27b55c78914407892644db9` and all 17 listed members by size and SHA-256. Complete-image substitution and its inverse establish precisely one change: `sort_by_key` becomes `sort_unstable_by_key` at packet `text.fixed.rs:21907`. Every other text byte is protected, including all nine existing observer tests and the old test tail. The document images remain identical.

Compared both 5,567-member rosters: membership and modes match, with only the text row changed. Directly authenticated the named Tree1 text `3621b49b`, document `b8c41608` and core `621dfd82` against the fixed roster. This does not claim fresh content hashing of all inherited files or new execution of the protected core tests. See `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-ordering-source/HND.md:7`.

## D1 disposition

Resolved within this source slice. The replacement uses the documented nonallocating in-place sorting API and extracts only a `usize` key. It removes the scratch-allocation path identified in the first review without adding a new Result or moving the old parse/Pending boundary. The original Pending check remains at packet `text.fixed.rs:21902`, followed by ordering at `:21907`. The relevant primary API guarantee is [Rust slice::sort_unstable_by_key](https://doc.rust-lang.org/std/primitive.slice.html#method.sort_unstable_by_key). This is an API-based assessment, not a pinned standard-library implementation inspection or allocator measurement.

The supplied uniqueness proof is grounded in the actual producer. Each supported Begin event supplies its own captured raw-slot boundary to the pushed builder at packet `text.fixed.rs:15762`. Completion derives the returned start from that captured begin through the run's birth mapping at `:15377`. Instruction transport takes the actual Field slot and consumes its observation slot once at `:32090`. Each surviving group publishes its owned batch once after the actual splice at `:16558`. No batch clone, name equality or deduplication establishes this relation. The source argument in `START-UNIQUENESS.md:5` through `:9` consequently supports distinct start keys for the current returned occurrence domain. Unstable sorting preserves its ascending physical sequence without an equal-key stability dependency.

This proof is bounded to the implemented domain. Future result-cache or other representation transport must preserve occurrence uniqueness independently, as `START-UNIQUENESS.md:11` explicitly requires. The method change does not qualify those routes.

## Limits

No new runtime result, allocator RED, fault producer, performance measurement, funding, full B2, provider or formal acceptance follows. Earlier metadata reserves, ancestor movement and simultaneous storage costs remain unchanged, as disclosed in `COST.md:5`. No additional findings.

Pass ended. No remediation performed.
