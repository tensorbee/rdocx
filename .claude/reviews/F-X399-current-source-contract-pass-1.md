# F-X399 current-source contract, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Reviewed adaptation

Read `.claude/scratch/F-X399-current-source-reconciliation-20261128/HANDOVER.md` first. Authenticated all three members against manifest `363bcbc492f38079dc3149f1e5a6e05b7a755bc899eab4e3a9e3d8a595c7e212`. Before-plan SHA is `fefc7e046decd01a05387d55755e82e54a4ab27f06ec1b5e116560bf9daab5aa`, after-plan SHA is `bfaeea9827bdafba499102e99a8354b7fc6941b85d56dd4086f25197c747765f`. The sole current canonical plan exactly matches that after-image. Current branch is sprint/s96.1 and its only reported working change is the plan. F399 remains pending and unclaimed in `docs/sprints/CURRENT_SPRINT.md:139` and `docs/sprints/BACKLOG.md:999`.

The delta updates the existing call description, explicit existing test carriers and obsolete draft labels, then records Q1292. It retains the original section-only enrichment, acceptance matrix, HLD list and every local/final gate. It neither introduces a second design nor adopts a broader reader policy. The original independent contract and baseline-applicability assessments remain applicable outside these named adaptations.

## Actual callable and observation preservation

The integrated PPr branch at `crates/rdocx-oxml/src/paragraph_properties.rs:1283` obtains decoded local overrides and actual merged owner bindings before creating its observation frame. Its current call at `paragraph_properties.rs:1297` has exactly six operands: reader, prefix vector, owner bindings, actual root event, consumer bindings and optional styles observation. The plan at `.claude/plans/F-X399-design.md:21` changes only the second operand and expressly preserves the frame, parsed Result and all five other operands.

This matters concretely. The older five-operand function at `crates/rdocx-oxml/src/document.rs:11261` forwards with observation None. Substituting it would lose the active producer observation. The current observed reader at `document.rs:11278` accepts the existing mutable observation directly. The PPr finish call at `paragraph_properties.rs:1305` uses the actual final reader position and parsed success, then assigns through `parsed?` at line1313. Q1292 preserves that ordering rather than moving mandatory errors behind metadata or manufacturing an assignment after failure.

The actual enrichment remains callable without another parse. `numbering.rs:1871` decodes the real event declarations using existing normalization and fallible attribute handling. `numbering.rs:1906` applies actual local overrides after inherited owner bindings. Existing encoding/splitting functions are at `numbering.rs:629` and `:646`. Removing every old same-prefix bare/encoded entry before appending the actual effective binding preserves shadow semantics and avoids stale contradictory entries. Bare aliases are added only for Word. The section reader derives each child's scope afresh at `document.rs:11325`, and actual header/footer ID recognition at `document.rs:11542` and `:11571` uses the supplied encoded relationship URI. `document.rs:14209` explicitly rejects unprefixed attributes. These facts preserve the original alias/default/shadow discrimination and forbid consumer-scope or literal-prefix authority.

No additional reader/model construction, public API, Source role or changed namespace helper is proposed. The section reader's raw owner, page-number and consumer setup remains the same actual call and arguments. The enriched temporary vector has the already disclosed local allocation cost.

## Existing carriers and evidence boundaries

The specified PPr test module exists at `paragraph_properties.rs:4287`. The concrete F357 carrier at `styles.rs:11026` contains actual imported relationship declarations and rId1/rId2 references. Its temporary empty-vector premises at `styles.rs:11043` currently characterize the unresolved reader behavior, followed by authored producer values at line11045. The amendment at plan line154 correctly requires imported header/footer1/1 before mutation and retains separately authored producer coverage. The implementation must keep those roles distinct rather than appending another authored pair to already imported vectors.

The Native carrier at `crates/rdocx/tests/integration_test.rs:1204` uses existing public section operations, real header/footer package owners and save/reopen. Its actual reopened checks and OPC relationships are at line1286 onward. Adding the required imported paragraph-section case beside this carrier needs no new linked test file or API. The existing authored lifecycle is a carrier, not already completed evidence for F399's imported behavior.

The prior baseline inventory remains historical static applicability: seven sample packages, 49 entries, no positively identified affected imported PPr reference pattern. As retained at plan line147, current generator/harness/integrated identities still require reconciliation and actual final comparison. No future zero-delta or new hash result is inferred.

## Disposition

Q1292 closes the affected current-call adaptation without changing the approved narrow contract. Plan line156 distinguishes released F357 source ownership from formal F357 completion. F399 has no formal dependency. This review does not independently rerun integration policy or removal operations and does not authorize implementation merely by reading the plan. Claim remains owned by the workflow after Root consumes this review.

Actual F399 RED/GREEN, namespace/error discriminators, Native lifecycle, HLD changes, sensitivity, scoped verification and final riders remain unperformed. No source, plan, test, compiler, target, UI or runtime operation was changed or executed. Only this review was written.

END. Review lease released.
