# F346 observation ordering allocation review, pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and independence

Focused assessment of the final observation sort in pinned instruction-fixed text `d767277ddda595a5e5bbcd5caec718d031d5d064f64da4475b8f628dfb75741d`. I contributed earlier observation design analysis and reviewed the instruction source. This pass addresses a separate concrete allocation concern and does not repeat that clean review. Read ordinary source, the governing contract and primary Rust documentation. No source or shared record was changed. No Cargo, allocator injection, runtime, targets, host inspection, scripts, helpers, controllers, process records, held trees or stopped experiment were accessed.

## D1: final observation sorting bypasses the selected metadata allocation channel

Citation: `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-instruction-source/text.fixed.rs:21907`.

After the complete old paragraph parse and the Pending check at `text.fixed.rs:21902`, the coordinator calls `positions.sort_by_key(|position| position.field.start)` before returning its new observation vector. This is disposable observation processing, not an inherited semantic parser allocation.

Rust's primary documentation states that stable `sort_by_key` uses auxiliary allocation for sufficiently large slices, with storage proportional to the slice length. Its signature returns no allocation Result. Thus this call can allocate additional observation scratch storage outside the explicit Allocation/Size channel. It is not made fallible by the earlier reserves for the observation Vec. See [Rust slice::sort_by_key documentation](https://doc.rust-lang.org/std/primitive.slice.html#method.sort_by_key), current implementation section.

This conflicts with `.claude/plans/F-X346-design.md:336`, which requires fallible needed growth for observation metadata, preserves first Pending and exposes the payload-free allocation error only after old parse success. The same paragraph expressly limits the exception to existing semantic parser allocation behavior. The final new metadata sort falls outside that exception. No allocator failure was executed, and small slices or particular already ordered inputs need not allocate. The defect is the permitted unhandled allocation path, not an observed failure or a claim that every sort allocates.

Minimal recommendation: retain ascending physical `field.start` ordering using an in-place nonallocating sort. Rust documents [sort_unstable_by_key](https://doc.rust-lang.org/std/primitive.slice.html#method.sort_unstable_by_key) as nonallocating. Before choosing it, establish that distinct returned physical occurrences cannot share the start key, or explicitly preserve any required equal-key order. Equal decoded names do not require stable sorting when their physical starts differ. If equal-key stability is genuinely required, use an allocation-free stable ordering method and disclose its actual cost, rather than silently retaining allocating scratch storage. No code or replacement algorithm is selected by this review.

## Disposition

One focused source defect. No additional smells or nitpicks. No runtime, full B2, funding, provider or source-readiness conclusion follows. Existing source packets and ended reviews remain unchanged.

Pass ended. No remediation performed.
