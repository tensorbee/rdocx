# F387 Q2052 implementation readiness, pass 1

Read-only readiness assessment of the already adopted completed-reader correction. This is not a review of a new implementation or an independent re-review of my earlier cause census. The substantive changed-contract review remains the different reviewer report08e2bb1c at `.claude/reviews/F-X387-Q2052-empty-result-contract-pass-1.md:1`. Its adoption is at `.claude/plans/F-X387-design.md:10219`.

## Readiness and exact insertion

No missing API, new type, new allocation or unresolved implementation choice is required for this bounded branch. The existing semantic predicate is `boundary_eligible` at `crates/rdocx/src/comparison.rs:19603`. It proves one empty/no-properties getter row belonging to the actual root key and an empty cached value. The actual model record has runs and controls at `crates/rdocx/src/comparison.rs:13812`. A present zero-run record is distinct from absent coverage.

Insert the reconciliation immediately after the existing read loop ends, before the final `if supported` commit at `crates/rdocx/src/comparison.rs:21013`. The selected completed-reader frontier is the point after Event::Eof at21009, not an event callback, parser start or the old empty-run helper. Confirm actual line numbers again when authoring because separate Q2053 edits may move them.

The implementation checklist is:

1. Retain supported, root_seen, root_done and fields.is_empty. Require segment ==0, used ==0, boundary_eligible and !capture.pending before considering this getter-only row.
2. Look up sources.field_model_coverage.get(&key). Require Some with runs.is_empty and controls.is_empty. Missing coverage must not default to empty.
3. Require atoms.is_empty and observed_controls.is_empty. These checks prevent a failed physical binding, raw/opaque output or a controlled result from being relabeled bare empty.
4. Only then set segment =1. Change no other state and let the existing final commit and subsequent typed model cursor/source/readonly boundary qualification run normally.

The existing later typed run-cursor check at `crates/rdocx/src/comparison.rs:21020` must remain. The source-occurrence admission and wrapped-reader path at `crates/rdocx/src/comparison.rs:19590` must remain. This branch does not make a display complete directly. It consumes a semantic getter row, creating no run, text slot, boundary fact, atom, Field, Source or input debit.

The existing reconcile_empty_owner closure at `crates/rdocx/src/comparison.rs:19642` intentionally requires nonempty physical run coverage and is not the insertion point. Keep that closure and its actual empty-run/text event callers unchanged. A zero-row getter already satisfies the old cursor check without this correction.

## Existing-module test construction

Use one ordinary existing-module test in comparison.rs, with the same literal real DOCX package construction as the existing local-domain body at `crates/rdocx/src/comparison.rs:49908`: complete Word document, body, paragraph and actual begin/instrText/separate/end Field markers. Parse once through Document::from_package. Use the actual root from f387_q1682_root at48863 and the real full-source capture helper f387_q1682_capture at48881. Keep document, Field references and snapshots in their actual shared lifetimes. Do not construct or mutate a SourceSnapshots success state manually.

Use these discriminating payloads inside that same complete Field wrapper:

- Bare result: empty string. Assert actual cached value empty, real root coverage present with zero runs and zero controls, getter root singleton, complete empty display, zero display slots/provenance and zero actual readonly boundary facts. Check actual observed values rather than requiring missing-vs-present Option shape without reading its producer.
- Real empty run: `<w:r/>`. Assert actual physical run coverage is nonempty. Preserve the old EmptyRun presence behavior and no fabricated text slot. This must qualify by the existing event path, not the new zero-run branch.
- Real paired empty text: `<w:r><w:t></w:t></w:r>`. Assert actual physical run coverage and real zero-width text slot/boundary presence. Its EmptyText fact must differ from the empty-run fact and the bare result. Existing positive expectations are at `crates/rdocx/src/comparison.rs:53992` and54102.
- Empty cached child: the same complete Field wrapper nested inside the outer result with an empty inner result. Select both actual root and actual cached child from the parsed model and use their real coverage. Prove a child-owned getter row cannot be consumed as a root-owned row. Preserve the existing recursive qualification domain rather than asserting a guessed number of semantic rows.
- Nonempty result: `<w:r><w:t>X</w:t></w:r>`, and the same nonempty Field nested as a cached child. Assert actual text and real model coverage remain complete without zero-run treatment.

Keep the complete old local-domain body and both extra-instruction contrasts at `crates/rdocx/src/comparison.rs:49901`, rather than replacing it with the focused family. Its instruction-only extra Run must still add no selected metadata nodes. Keep the existing wrong-owner and stale-real-empty-run negatives at53999. In particular the stale negative clears real empty-run coverage, but its observed atoms prevent the new branch from legitimizing that state. Preserve all opaque/foreign result negatives at54129, source-less/incomplete-capture behavior at51693 and the actual producer-None direct creator partner cited in the approved pass1. No old assertion or fixture should be calibrated to obtain a pass.

## Actual work holders

Use the existing observe_field_display_presence_visit at `crates/rdocx/src/comparison.rs:17858` at actual newly reached eligibility/coverage/presence checks. It charges metadata_pending_checks through checked_add and marks part_work_invalid on overflow. The existing empty-owner helper at19642 is the local pattern. Avoid adding a second observer or a new work unit merely for the branch. Do not reset a counter inside qualification, refund a failed check, change a numeric limit, or invent a run/input/output charge.

The insertion needs no collection or retained closure. Therefore it needs no fabricated allocation/capacity charge. The tests may reset the existing work holder before the whole actual qualify_display call, as the existing body does at49926, then inspect it after the call. Preserve instruction-only metadata_selected_events equality and !part_work_invalid. Count actual reached checks, not a test-written declaration that the new branch ran.

## Qualification boundary

Source86 remains ungranted. After source authoring, require a different applied review and an explicit actual compiler/runtime grant. Fresh Native LIB compilation plus exact catalogues and complete selected bodies provide real qualification. The focused family, whole local-domain body, source-less/incomplete capture and producer-None partners are mandatory bounded affected coverage. Q2053 counterpart synchronization and Source85 readback removal remain separately reviewable changes. This report grants no whole LOCAL, final union or provider credit.

## Defects

0 defects in this bounded implementation readiness assessment.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Return

Only this review file was written. No scratch, source, progress, plan, tracker, formatter, Cargo, runtime, target or F405 work was changed. Readiness assessment END.
