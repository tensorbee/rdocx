# F-X296 L source candidate, independent pass1

Independent reviewer: cell_picture_review. Candidate author: scope_successor_design_review. This review covers the new L source proposal and its supplied control bodies. It supplies no new independent credit for this reviewer's earlier K/R or suffix preparations.

**Reviewed:** frozen preparation2, three existing Native source files,420 inserted/240 removed lines in L_SOURCE.patch. Also read the45-line OLD control,54-line NEW stubs, complete reports/caller inventory and approved F296 plan. Source-only review, not source adoption or execution admission.

**Verdict: 1 defect, 0 smells, 0 nitpicks.** No compiler or product operation ran. The defect below is established by the declared source types, not an observed compiler exit.

## Defects

### D296-L1, selected suffix calls an unavailable method on the facade iterator

`/private/tmp/s961-f296-l-implementation-preparation-2/candidate/crates/rdocx/src/document.rs:40485`
`/private/tmp/s961-f296-l-implementation-preparation-2/candidate/crates/rdocx/src/document.rs:40487`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx/src/table.rs:3070`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx/src/table.rs:3523`

After matching the selected physical pointer, the new code reacquires through Document::table/TableRef::cell. That returns CellRef, whose paragraphs method exposes only `impl Iterator<Item = ParagraphRef<'_>>`. The candidate calls `.paragraphs().len()`. Iterator does not provide len, and the opaque return type does not expose ExactSizeIterator merely because its hidden implementation happens to be a mapped Vec iterator. This is a compile-blocking callable mismatch in the production locator, including the ordinary W3 path.

The old expression called CT_Tc::paragraphs, which returns an actual Vec, so its len was valid. The existing facade paragraph_count at `/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx/src/table.rs:3531` calls that same actual inner paragraph collection and len. Use a callable actually declared by the reacquired facade while preserving the selected-pointer, retirement and suffix boundary. This review applies no correction. No semantic RED, new scan count or compiler101 is inferred from this source defect.

## Other source assessment, no additional findings

Correctness and contract: inspected the actual dispatch path at candidate document.rs:17885, :18990, :19411 and :20481. The latch is set before each reached typed SDT/revision/nonempty simple-Field call at:17958/:17962/:17966, and before complex-Field admission at:20799. Existing empty simple-Field and opaque/context short circuits remain. A false typed admission still leaves the fact true. The initial full owner scan and complete first route share the actual same local Cell. None is retained only after successful completion and zero reached typed calls. The other modeled-event consumers pass None and do not introduce a second admission policy.

The complete first route at:23165 preserves owner read/Body selection, direct-item read/filter, containment/kind check, second owner read and physical ordinal lookup. scalar_cell_routes at:23218 examines actual already-read metadata, rejects overlap/non-strict cell start or unsupported containment, and returns optional decline. Missing later rows/range joins disable reuse at:40448 rather than jump ahead or fabricate a route. A later qualification problem cannot itself become an early operation error before a valid target.

Panics and ownership: no additional finding. physical_cell_addresses at:23627 checks table/row control boundary order and bounds, emits Cell before descendants, preserves equal-boundary order and the existing Table/Row/Cell/Control preorder. Output, stack and temporary child-vector growth use fallible reservations. It neither dereferences nor returns the raw pointers outside the local lookup. The candidate remains the owned current model. No new unsafe operation is introduced.

The actual first get_mut at:40458 retains DocumentModel::DerefMut proof retirement. Captured before-source document.rs:7986 clears opening_clone and returns the current owned CT_Document. A successful view is dropped before another body-item gateway or a legacy mutable nth fallback. View qualification/reservation decline at candidate:40465 restores the current owner's original route too when that owner had reused metadata. A qualified out-of-range address is Some(None), distinct from failed view qualification. No future F298 Arc/COW behavior is assumed.

OOXML/source: no additional finding. The selected range inventory, physical ordering, modeled/source correspondence refusal, paragraph nth and final checked snapshot remain at:40494/:40500/:40506/:40510. Actual namespace/range/owner/fingerprint fields are retained. No reader is removed because text is equal, and no unmodelled source or output is normalized. Final snapshot readers, Field construction and errors remain required. D296-L1 prevents a compiled assessment of this suffix until fixed.

Structure and caller coverage: no additional finding. Reconstructed the entire three-file diff exactly. The source inventory's217 call sites are consistent with independent raw callable-token counts, one definition excluded per function, and every recorded candidate line names its declared callable. Counts are107 owner scanners,54 item scanners,35 direct-item readers,11 opaque-event calls,6 main-cell routes and4 modeled-event calls. These are lexical source counts, not Rust compilation or runtime work. No forwarding observed-variant helper remains. comparison.rs:23589/:31169/:31343 preserve false/None. revision.rs:1542 preserves the original true include_special and None observer context. Those four sibling changes are mechanical. No comparison alignment/F291 output/F294 ownership change is claimed or found here.

## Control source and remaining evidence

Tests: zero additional findings within this explicitly incomplete source-preparation scope. The old W3 control is byte-identical to preparation1. It uses only existing APIs and the genuine60/120/240-cell W3 registry/direct-writer setup. Its last actual registry StoryId supplies full location expectation. It performs the first locator before an added layout/locator getter, declares its repeated same-state call separately, and checks six actual complete locations plus values/reopen before the intended new work predicate at OLD_TESTS.rs:40. It does not claim that old counts or OLD RED have been observed. The actual API returns a four-field cell tuple, so its .3 StoryId selection is supported by captured before-source document.rs:36355.

The proposed typed-dispatch stub uses a reached SDT admission and actual empty fldSimple short circuit. The address stub compares actual nth pointers and equal-boundary order and declines nested out-of-bounds/unsorted controls. Both are uncompiled. The additional Table/Row/Cell/Control variants, live simple/complex/control/revision Field identities and false/Err history, early/late refusal, imported opening-clone retirement, real reserve-decline transport and actual requested/returned capacities remain openly pending. Their absence is not disguised as executed coverage and is not manufactured into another finding in this bounded proposal review.

Conditional cold6/6 and warm4/4 source predictions remain predictions. No allocation, parser, clone-byte, universal linearity, Source authority, F295 whole-scalar prerequisite or timing/RSS conclusion is supplied by this review. There is no complete executable qualification controller here. Fix D296-L1 and finish/freeze the actual finite control/admission frontier before any later implementation or runtime lease. Current K/R work and forthcoming F302 test-tail integration must be reconciled by Root instead of overwriting a worker with the full captured candidate file.

## Authenticated scope and end

Authenticated all23 packet members against manifest b6c1562399c239bf82e9b0f4c5bad5757c0953475636040d6d99ef5def2b11a8. REPORT4631d3286d174a893d9e551bd6656fd96a7da92a96dbc6b3af48af99ce669298 and L_SOURCE.patch28a4b8513bae2bc02c0209cf3cac9c143a189e8d33587ee474786ffb0f7a326d match. All15 actual current source/contract/provenance pins matched at review. Before Native is cc930687f388b6ea815a50a6b886271ebb58f19799549de1781c85af8900a8b3. The original eleven-member predecessor and OLD_TESTS.rs/patch remained exact, including old patch b05ea0aa307a9c34b2dad5b8270b635727c1189d4cd801206b3465567421aef2. The source-text utility interruption remains explicitly unobserved as a child wait outcome, not a product result.

Canonical branch was sprint/s96.1 with clean status at the read checkpoint. F296 is in-progress in CURRENT_SPRINT and BACKLOG, with approved plan. Original Source/private/error/resource/physical identity,437/445/F285 protocols, F286 failures and All holds, HLD03/04/10/12, provider and final full-union/risk debts remain unchanged. No source, worker, canonical artifact, test, formatter, controller or target was changed or executed. Only this private review report was written. End review and return to Root.
