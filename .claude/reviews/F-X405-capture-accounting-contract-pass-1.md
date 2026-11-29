# F-X405 capture-accounting proposal4 contract review, pass 1

**Verdict: 0 defects, 0 smells, 0 nitpicks in the bounded proposal4 contract.** This does not approve the complete F405 draft, apply an amendment or establish compiled/runtime accounting behavior.

## Independence and identity

I authored earlier F405 draft/readiness and bounded research material, including DRAWING-ATTEMPT-CHECKPOINT.md. I did not author f399's staged actual-dispatch alternative, proposal4, its new account selection or its standalone normalization plan-state mechanism. This review audits those new mechanisms and their current operands. It does not independently recertify my earlier draft/research or the complete F405 plan.

Read DRAWING-ATTEMPT-PROPOSAL4-HANDOVER.md first, SHA3c65d3b5e0deba483aaa2fbf0d0af443f58e4780422a642298c16f10f64a6336. Authenticated all four manifest members under SHA8d7a22a23cc97ea351f7e689e4f86974855d8183d545f2165f3375c0ee4b0857. Proposal SHA072ac987a1102bec4081d8456c72dc1b10fbf3538f8f4919a4ea4846b1a853be, exact successor diff SHA049d9489bdd1b9c191fe05aa12d2ffd34886135f6f2f08fc7e761292f9e43d9f and bindings SHAafebfc995baf75bcd1ec0f61d8e8a173037b7abd3d70fe51add9e15995d60e0d are exact. All ten lower source pins, sole draft4986c9de and five recorded predecessor pins match their bytes.

Proposal citations below mean .claude/scratch/F-X405-design-closure-20261129/DRAWING-ATTEMPT-PROPOSAL4.md. Product citations mean the authenticated canonical files under crates/rdocx-oxml/src. Every new type, field, operand and private contextual method remains proposed, not an existing API.

## Dispatch and private callable closure

Zero findings. The stored-only accepted-run distinction is substantiated. text.rs:18442-18465 skips BoundaryOwner::Wrapper in accepted_run_paths. accepted_run/accepted_run_segments at :19320-19353 resolves stored addresses. content_control.rs:1906-1969 traverses stored inline runs, controls and accepted revisions, excluding its block/raw variants from these addresses. revision.rs:908-930 borrows an already present content_paragraph and never materializes it. The separate accepted-view layout path can materialize revisions and must not be substituted for this chain.

The ordered nested_effective_segments branch at text.rs:8785-8817 returns Some even when empty. The effective-display selection at :8665-8716 therefore does not reach the ordered nested_cached_projection reparse branch through that fallback. With ordered_result absent, nested_cached_projection at :8075-8120 uses stored runs/strings/ranges. effective_projected_text at :8678 delegates to the same effective display. This supports leaving the public Field selection getters unchanged. It does not imply that all paragraph text walkers avoid parsing.

The actual wrapper-text reparse edges remain explicit at text.rs:18151-18213, using run_wrapper_paragraph_in at :17889-18008. Proposal:35-69 changes those existing private walkers to fallible forms for mandatory-account consumers and forwards the same account recursively. Initial simple/complex display sites at text.rs:12115 and :15018, normalization/edit sites at :6770/:6855/:7010/:7052/:7063 and the legacy String/Option callers are named separately. Legacy None retains its existing ordinary error-to-absence conversion. An active accounted call cannot choose that path or suppress a capture refusal.

The semantic materializer is also real, not hypothetical. revision.rs:873-900 owns materialization and :2021-2101 performs the actual admitted synthetic paragraph parse and recursive prepare. prepare_semantic_paragraph_projection at :1847 and its run/control/table/row/cell/body recursion at :1862-2018 reach that operation. The proposed substantive private contextual core serves both existing public legacy and active-account callers. The mismatch fallback at text.rs:12336-12348 and cached_result_owner_projection's semantic prepare at :6963 receive explicit parent accounting, rather than obtaining permission from raw/map/model equality.

## Accounts, lifetimes and first-error order

Zero findings. Proposal:73-104 defines fixed Local state and an explicitly borrowed view, distinct from cursor/correspondence. It introduces no account in a returned Field, Body, read fact or source map. A missing cursor remains compatible with an active account. Initial admission already computes the selected allowance in document.rs:8899-8930. Preserving that scalar through the genuine admitted input avoids inventing a bound from a copy tuple or generated output.

For scoped parsing, proposal:108-112 keeps a persistent owner and registration-only allowance changes without resetting spent/refused across reads/repeats/finish. The existing registration at document.rs:8733-8787 has actual original source, pooled scope/attribute facts and cumulative capture/insertion checks. Those facts are not replaced by a raw slice or initial_delivery flag. Initial child Field/revision/drawing/SDT/table/part readers forward the real parent account and retain their independent current admission checks.

The Normalized alternative uses the actual existing NormalizedOutputWork at text.rs:3761 and its existing Arc construction at :4129. The proposed capture_spent scalar shares that backing ledger and refused state, with no new Arc allocation or per-child counter reset. Short mutex admission locks end before parsing/allocation. Cloning the existing Arc handle into a local makes the borrow compatible with later mutable work calls. The current resource_refused at :4522 already observes that ledger's refused state. Proposal:118-120 preserves this relationship and leaves every existing allowance registration authoritative.

Standalone normalize is a distinct and correctly handled ordering case. Current normalize_cached_result_owner at text.rs:6971-6982 obtains ordered_normalization_plan before WordOperationWork::model_field. The plan at :6999-7027 first checks stored presence, model admission and normalization_work_budget, then its display/no-op/attachment checks. Proposal:122-130 preserves this order by carrying a fixed owned ParseCaptureState in the existing plan, continuing the same state in normalized_from_plan and finishing a no-op before returning. Existing work-owned plan callers use their persistent ledger instead. Recursive work cannot silently switch from a supplied Local parent to the otherwise available Normalized default.

These are coherent proposed lifetimes and operands, not compiler proof. The callback/cursor rebinds must preserve the account while retaining their original correspondence and error effects. Scope/account absence never creates a Source role. Mandatory errors and sticky capture errors must be checked locally before optional parsing converts an ordinary Err to raw/None, as required at proposal:173. A finish-only check is explicitly insufficient.

## Allocation, overlap and literal work controls

Zero findings. Drawing dispatch is actual: drawing.rs:1193 calls text_box_body with ?, so a failing Body prevents future TextBox dispatch. text_box_body at :1930-1970 performs the real capture, namespace closure and CT_Body parse. Proposal:7-13 uses these reached producer sites rather than predicting outcomes from Word-looking names, final model cardinality, nearest-owner bookkeeping or a new attempted-capture vector.

RootAttributePlan's real read/write sequence is visible at text.rs:1048-1158. The incremental invoice at proposal:165 preserves attribute staging and each later binding lookup before its declaration charge. The separate alias record producer at text.rs:1184-1221 pays its own physical record. Main Body metadata is not assigned to typed txbxContent, glossary or synthetic paragraph wrappers. The absence of a new Body record there does not erase existing closure or overlapping raw-retention costs.

The raw namespace writer at text.rs:31868-31975 already computes checked output length, performs existing emission reservation and allocates afterward. Proposal:167 charges the actual injected declarations at that boundary while preserving earlier Reader, length and emission errors. Empty binding and EOF/no-root paths retain their old policies and check sticky state. The original raw capture remains under its own preexisting admission. Namespace fact pooling does not cancel distinct repeated physical closure emissions or failed/overwritten attempts.

The proposed vectors at :177-193 distinguish two successful attempts, late error after two attempts, early error before any attempt, missing docPr after capture, first invalid Body with later dispatch unvisited, skipped/consumed/foreign/Empty alternatives, nested overlap, declaration/default/alias cases, initial Field replay, normalization/revision prepare, legacy behavior and repeated sticky calls. Literal37/71/108 and80/71/151 are derived input/expansion/closed sizes, not whole-operation budgets or measured output. Main-record50/38/36/0 remains separate. Exact enum/cause, full enclosing invoices and complete fixture bytes must be fixed before executable tests. The proposal explicitly refuses arbitrary Err, fake entry counters, refunds and final-model multiplicity as accounting evidence.

## Scope and remaining gates

Defects:0. Smells:0. Nitpicks:0.

The staged actual-dispatch/account alternative is statically closed enough for Root to reconcile into the sole draft and seek the normal full contract assessment. The ten-file reader/replay scope expansion is material and must be adopted explicitly. It is not hidden beneath the earlier no-drawing-product-edit limitation.

Full draft4986 remains draft. This review does not close glossary input/destination handoff, other typed-input propagation or literal/selector gaps, approve all A1-A12/T1-T12, or waive inherited F352/F338/F362 LOCAL composition. Full implementation, actual allocation/read/error observations, strict negatives, callbacks, clone/publication bounds, scoped checks, independent microscope and all final gates remain unearned. No source/canonical plan, progress, evidence, status, F404 application, Cargo, target, probe, runtime or UI operation was changed or executed. Only this review was written. END.
