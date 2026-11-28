# F-X399 contract pass 1

## Verdict

Defects: 0. Smells: 0. Nitpicks: 0.

Independent first review of the sole draft plan, SHA `dac45f1dee4f59fe49e5210e195925ceb01e2b40e31c5d1e9003f45f0add478c`. I prepared the earlier read-only readiness analysis but did not author this plan. This is contract closure only. The story remains pending until Root adopts the review and changes its design disposition. No implementation, actual GREEN or provider completion is inferred.

## Source and scope closure

The single branch chosen at `.claude/plans/F-X399-design.md:21` exists at `crates/rdocx-oxml/src/paragraph_properties.rs:963`. It already has the actual sectPr root event, current prefix operand, decoded local overrides and merged section owner bindings before the existing lower reader call. The selected correction needs no new parser or API. `crates/rdocx-oxml/src/numbering.rs:636` and `numbering.rs:646` supply the existing encoded namespace representation and its splitter. The proposed remove-bare-and-encoded, then append-actual-binding sequence mirrors the existing same-prefix override rule at `numbering.rs:675`.

Current `local_namespace_overrides` at `numbering.rs:1596` decodes declarations from the actual event and compares them to its supplied inherited scope. `merged_owner_bindings` at `numbering.rs:1640` applies local values after inherited ones. The plan uses these actual section bindings, rather than the consumer/destination context. It preserves a bare incoming Word alias only when no actual binding replaces it, and emits new bare aliases only for W_NS. Default namespace entries remain distinct from unprefixed attributes.

This supplies the encoded relationship authority required by the existing section child reader and attribute_in_namespace. Each child continues to derive a fresh scope from the fixed parent scope, so a child override cannot leak into its following sibling. The existing Body-to-section and direct checked-section entry points remain unchanged controls. The global narrow property helper remains unchanged, avoiding unrelated scalar behavior expansion. Existing mandatory declaration errors still precede the new operand construction.

The consumer table at plan line29 closes the actual styles/default and ordinary PPr path, paragraph section breaks in main documents, unchanged direct/body section controls and Native owner selection. Native `Document::sections` and `Document::section` are actual existing methods at `crates/rdocx/src/document.rs:50613` and `document.rs:50626`. A5 requires a normally admitted package with real owner relationships, rather than treating a synthetic styles placement as Word-schema proof. Python and Word acceptance remain named final obligations.

## Discriminating evidence and delivery boundary

Plan A1 to A5 and the test matrix require actual imported IDs/types/order before setters, inherited and child-local relationship aliases, real shadow/restoration, missing/foreign/unqualified/default-namespace negatives, genuine Word alias versus foreign lexical w, zero/one/many references, opaque/change/root custody and old malformed-input disposition. This rejects a local-only fix, a hardcoded r rule, leaked child scope and an authored-reference surrogate. Ordinary writes and reopen must retain original owner IDs and actual Native targets.

The HLD04/10/12/14 work list matches the selected namespace ownership, existing reader behavior, test policy and backlog effects. The hash section explicitly identifies the intentional imported-model change and requires an actual 49-input applicability inventory before the behavior commit. No baseline rerecord is authorized. Unexplained deltas still block integration. Final hash, native/schema, installed and whole-sprint checks remain due.

No formal provider dependency is invented. The explicit overlapping F357 source-lease and integration barrier at plan line58 prevents concurrent reader edits or using the F357 authored producer control as reader completion. Implementation must bind its actual Base and current reconciled call sites, preserve current optional observation and old errors, earn genuine RED/GREEN plus focused Native lifecycle evidence, then undergo independent full microscope and scoped verification. These are unperformed obligations, not defects in the closed draft contract. No source, plan, tracker, target, compiler or runtime operation occurred during this review.
