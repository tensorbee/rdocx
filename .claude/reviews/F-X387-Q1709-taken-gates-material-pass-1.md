# F-X387 taken-gate material, pass 1

Independent Root review of the f407 scratch candidate. No source, proposal, plan, progress or runtime was changed in this pass. Authenticated all9 members of `.claude/scratch/F-X387-Q1709-taken-gates-proposal1-20261201`, MFb7f91346. Replayed both complete regions and their full inverse against Source38.

Verdict: one defect, zero smells, zero nitpicks. The material is not ready for application or compilation.

## D1, Q1734: diagnostic extends the mutable index borrow across its capacity read

`.claude/scratch/F-X387-Q1709-taken-gates-proposal1-20261201/CANDIDATE-comparison.rs:14464`

`.claude/scratch/F-X387-Q1709-taken-gates-proposal1-20261201/CANDIDATE-comparison.rs:14610`

`.claude/scratch/F-X387-Q1709-taken-gates-proposal1-20261201/CANDIDATE-comparison.rs:14623`

owner_index borrows the mutable HashMap entry. Previously its last use was selected_owner_site, so that borrow ended before the unchanged work closure read owner_indexes.capacity(). The new later owner_index.is_some() use in code20 extends the mutable entry borrow across that immutable HashMap capture. This conflicts with the existing capacity read under cfg(test), preventing the proposed test build from reaching its causal observation. Standalone rustfmt parsing cannot qualify this borrow.

Cache the copied cfg(test) availability boolean immediately after selected_owner_site, before the work closure, and print only that copied value later. End the mutable entry borrow before the unchanged capacity observation. Keep the lookup, index construction, original capacity measurement and every permission predicate once-only and in their existing order. No new index, getter or proof call is needed. Preserve this failed proposal and review rather than rewriting them. Different affected assessment must check the corrected lifetime before application.

## Remaining assessment

The prerequisite let-Some-else exits preserve the old once-only lookup/borrow/proof sequence and same None returns. The root-part optional chain uses one lookup and one optional borrow. Original combined admission and proof/payload OR expressions, insertion, selected lookup and duplicate predicate are unchanged. The captured numeric tuple avoids the inner index-name shadow and prints no source, address, key, path or payload. BEGIN/END surrounds exactly the existing G call, preserving its Result and original unwrap before all following assertions.

All printing is test-only and outside work-counter borrows. It adds causal I/O overhead, so it cannot supply resource or performance qualification. Combined codes must not identify an unprinted subpredicate. The exact inverse must remove every temporary marker, tuple and prerequisite rewrite before full working/resource/provider gates. No test selector, TLS, collector, storage field, permission or repair is added.

No compiler or product code ran during review. A corrected candidate still needs separate applied assessment and a new bounded native grant. Existing product findings and the adopted but unapplied oracle correction remain separate.

END. Return control to orchestration.
