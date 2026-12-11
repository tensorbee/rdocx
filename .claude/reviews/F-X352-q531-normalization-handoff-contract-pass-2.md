# F352 Q531 normalization handoff contract, pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

Independent assessment of q524's separate revision 2. I authored adjacent publication-boundary contracts and F394 source corrections, but not this normalization contract or its correction. Those roles are disclosed without recertifying my own work. The different reviewer's unaffected pass 1 assessment is retained as context, not replaced by a whole-mechanism confirmation.

## Authentication

Read HND first, full corrected CONTRACT/diff, original D1, CALLER-PROOF and pinned source bodies. Authenticated all seven manifest members, 35 inputs and six outputs. Manifest SHA-256 is `d41206a09edc8a6c4f2431d33670019cce472d8e16ac0c8eed23d14e1f89a899`. CONTRACT is 24,765 bytes with SHA-256 `5057721a78e7c2efb07597b7f08d64486ef12601628eefc2e457222528657d8b`. The full directional diff matches both actual contracts, and reversing its changed regions recovers the complete original c9c2951e contract.

Authenticated all 27 complete source rows in CALLER-PROOF and independently searched the exact adapter symbol in that corpus. There are exactly two occurrences: the text definition at12038 and Revision call at1426. No additional occurrence, import alias or test use was found in this declared corpus. This is static source authentication, not compiler or execution evidence.

## Corrected handoff

The proposed existing adapter now has three inputs and forwards its unchanged origins=None plus the SAME mandatory parent to the four-input substantive _in function. Both remain within the strict seven-input boundary. No public API or new forwarding wrapper is introduced. See `.claude/scratch/F-X352-q531-normalization-handoff-contract-revision2-20261121/CONTRACT.md:154` through `:170`.

The real prior adapter at `.claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs:12038` forwards None, while _in can invoke semantic projection at `:12061`. The corrected parent therefore reaches an actual substantive nested consumer. The borrowed context does not appear in the returned Result or require a self-reference, stored owner or mutable-work lifetime extension.

The sole actual caller is the scoped=false branch of refresh_accepted_content_in at `.claude/scratch/F-X352-q504-admission-continuity-inventory-20261121/references/crates/rdocx-oxml/src/revision.rs:1426`. Its upstream normalize_pending_fields_in invokes refresh with false at `:1022`, so false cannot select a new ordinary accounting root. Revision 2 explicitly forwards the parent's already supplied argument at corrected CONTRACT `:174` and `:184`. The scoped=true branch retains actual Some origins independently of that same accounting parent. No parent is recovered from Weak, Source, map or the scoped flag.

The delta preserves path comparison, conditional semantic materialization, source identity validation and old error order. It resolves pass 1 D1 as a proposed private callable handoff. It is not an executed compiler repair.

## Disposition and retained boundaries

The finite Q531 correction is coherent. Independent public model-root creators, actual seed/capacity, complete normalization caller substitutions and publication/error/finalizer placement remain explicit Source stops at corrected CONTRACT `:127` through `:139` and `:149`. No fresh-root fallback or allowance is authorized. This assessment supplies no implementation, type, runtime, provider, SourceReady, funding or formal approval.

Only this report was written. End pass.
