# F384 preapproval characterization source review

Defects: 1. Smells: 0. Nitpicks: 0.

This is review of an unapplied characterization candidate. It supplies no design approval, source lease or execution authority.

## D1. Linked-style fixture is rejected before effective-property observations

At `.claude/scratch/F-X384-preapproval-characterization-proposal1-20261205/comparison.CANDIDATE.rs:67818`, the real-parent fixture adds paragraph style F384Link linked to F384Character before creating F384Character on the next line. The public add_style API stages and validates every individual addition at `crates/rdocx/src/document.rs:50666` and `:50695`. Its reciprocal-link helper only updates a target that already exists at `:28870`. A newly missing linked target is a style graph defect at `crates/rdocx/src/style.rs:932`, and validate_style_graph_change rejects a newly introduced defect at `:801`.

Consequently the unwrap on this first linked addition fails during make, before baseline resolution or any of the four intended parent-context comparisons. This is a source-grounded fixture precondition failure, not an observed runtime or provider failure. Construct the actual character style first without an unresolved link, then add the paragraph link through the existing API so its reciprocal update can find the real target. Preserve the selected style IDs, actual parent/run references and all effective-property assertions. No product change is required by this finding.

## Assessed unchanged boundaries

Authenticated all11 manifest members and all9 source/input pins. Manifest SHA256 is `68732efe4137f79064f698296311a404b78ff22ab4299c758e63b40df43f7882`. The whole comparison candidate is `c4bcac1b2dfb4504161d2795e143401f3c28a64db653dd38158248fdefedc4da`. Independently verified additive-only line operations and complete forward/inverse correspondence. No prior statement or test body is removed or reordered.

The five main/header carriers use actual package relationships and section references. The loop denominator is78:70 five-owner comparisons plus8 nested-control Field companions. The15 old-domain constructors record their actual Results. Comparison, resolution and repeat outputs are observations, with input/error custody assertions rather than a fabricated successful admission or zero-revision oracle. The anchored host and header construction have the cited existing source basis. The14 exact-thread hooks inspect scalar or already-held operands at existing read, prepared-owner, binding, unbinding, guard and publisher seats. They add no getter, parser, copy or retained model/source owner.

The real-parent public effective-property API does combine the selected styles, paragraph-mark properties and direct properties at `crates/rdocx/src/document.rs:51162`. Fixing D1 is necessary to reach its proposed characterization. It would not supply the still-missing physical-parent effective-context transport for synthetic comparison owners. MAP.md keeps that product boundary and A3/A10/provider disposition explicitly pending. Existing negative/error partners remain named and byte-exact.

No runtime, Rust type/borrow check, fixture admission,78-call outcome, cleanup result, destination equality or effective-context/provider closure is awarded. No helper or patch was applied or executed. Only this report was written. Review ENDED.
