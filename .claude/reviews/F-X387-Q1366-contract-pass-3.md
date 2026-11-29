# F-X387 Q1366 and Q1371 producer contract review, pass 3

**Verdict: 1 defect, 0 smells, 0 nitpicks.** The previous root carrier mismatch is corrected. The full transitive handoff still omits an actual deferred semantic read during normalization identity retention. This is affected contract review, not source approval, compilation or runtime qualification.

## Scope and authenticated identity

Read HANDOVER.md first, current canonical plan, prior Q1366 reports, full Q1371 amendment, all three component diffs, effective image, immutable observation contract and actual recursive reader/projection/identity call sites. Authenticated all22 payloads under manifest161e403270ed726caf955cbb171094ec907bb755065b4d511a05cf4c0d108833. The before-image84500e5179be2d3894bb86216cc160fa9bec25fd49c528da20f08761652a92de matches current canonical. Proposed complete image259f2d0cebc1e7053513deb028808bfa35208d756538f222dd4894e10928f878 is393406bytes.

All29 inherited source/configuration and six additional lower pins remain exact. Independently checked all126 root-carrier census lines across11 actual files. Comparison remainsfcc88369ae5b91a578edde485c60e66d7b87caf20a957d2c97afe3757cb5a994 and properties6a6830c098f8e8ceb4521dfaba605c98610abe4f616ba357789f2debb4f47dc1. Concrete new signatures are prospective, not existing or compiled APIs.

I did not author this amendment. Prior clean assessments apply to authenticated unchanged clauses only. Only this review file was written. No source, scratch, canonical plan, progress, status, Cargo, runtime, target or UI change occurred.

## Defects

### D1, deferred revision materialization in the old identity phase loses the observation

`.claude/scratch/F-X387-Q1371-producer-proposal3-20261129/Q1371-AMENDMENT.md:108`

This clause supplies an observed parse_accepted_revision_content core but classifies the actual caller revision.rs:891 as an inactive/lazy None caller. It says Some is carried where that semantic parser is selected during the observed revision read. The existing revision read does not select that semantic parser there: its ordered branch calls parse_revision_content_with_facts at revision.rs:770, whose paragraph output has source_facts=Some at:2136. Consequently text.rs:22416-22418 deliberately retains fldSimple raw and sets simple_fields_deferred. Revision construction carries that state as semantic_fields_pending at revision.rs:771. Passing the full context through this physical reader does not construct the deferred nested Field/control owners.

The later caller is not always inactive. Actual normalized_from_plan calls retain_ordered_field_source_identities_in after its reparse at text.rs:7120. That existing identity function checks accepted paths at:12339-12343 and, when the freshly read revisions are still deferred, calls prepare_semantic_paragraph_projection at:12348. Its revision traversal at revision.rs:1849 calls physical_content_paragraph_mut, which performs the actual deferred semantic parse at:891. This is still the same observed normalization's mandatory old identity-retention phase. For an edited typed revision view containing a deferred simple Field/control, that call creates the owner whose original emitted-control association the new receipt must retain.

The proposed active carrier inventory does not extend retain_ordered_field_source_identities_in, prepare_semantic_paragraph_projection or the physical-content semantic call with that context. The Arc is nominally retained through identity checks at Q1371-AMENDMENT.md:43, but retaining its lifetime does not supply an operand to those callees. Meanwhile line47 gives the outer parse finalization of completed_consumed, and lines100/108 leave the later semantic helper on None. The immutable overlay therefore cannot reach the actual deferred adoption. Its slot either remains unconsumed at root completion or the later constructed Field/control has no completed origin. Copying an old identity/path afterward is expressly not the required producer proof.

Close this actual conditional continuation before adoption. Preserve the old physical read and the existing conditional semantic-read position, with its old Results and identity checks. Specify an observation-bearing private continuation through the real identity/semantic helpers, the correct revision-content coordinate rebase and one root builder/consumption lifetime that ends only after every required old adoption. Keep genuine inactive compatibility calls None. Do not add an eager second parse, force the lazy getter earlier, retain a borrowed context on a model, reset the bitmap or infer missing origin from equal XML/source IDs. The existing short-lock release and pending-error policy must remain.

All cited product locations are in the pinned F387 worker under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex`. Lower text.rs is558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51 and revision.rs is17d0f08ca3f78a9acd36ea323c24b589f4e61df9353f655e0ed3008f6b87b543. This is a concrete contract/caller gap, not an executed product failure or a new independently allocated question ID.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Prior D1 and other affected assessment

The previous constructor-only root mismatch is closed. IMPLEMENTATION-SEAMS now agrees with Q1371 on WordParagraphReadOutput.producer=Option<FieldProducerRead>. Both actual observed mapped/unmapped roots call the substantive CT_P read core with the complete mode and observation while preserving their old root/prefix/cursor/output operands. Compatibility wrappers remain None. The selected Initial input is optional, with no invented input0 for generated/Completed nodes.

The ordinary transitive chain is substantially explicit: direct/nested controls and revisions, simple Field summary/body/ordered-result recursion, complex projection, inline parse_content -> project_complete_inline_fields -> inline_field_paragraph_from_facts -> ComplexFieldProjection, and their original-source assembly transport. The actual inline grammar and terminal raw-run behavior are distinguished from unrelated block readers. Same-reader versus new captured-reader bases, selected intervals and synthetic prefixes avoid a blanket whole-output length check or double child offset. Generated controls have no original origin, and direct source origins remain immutable shared metadata.

One shared transient consumption bitmap, short exclusive reborrows, lock release before parsing and caller-owned immutable observation are coherent for the enumerated immediate parse chain. Nested completion_owner=false avoids resetting or finalizing the outer bitmap. D1 concerns the later actual identity continuation, not those corrected immediate operands. It must be included without changing the old lazy operation order.

No additional finding established. The immutable completion/cache, direct-origin ownership, sparse producer DAG, actual constructor/materialization/emitter/final-frame proof, passive versus legacy/enforcing sinks, Debug/equality exclusion, Source roles and measured metadata work remain as previously reviewed. No XML scan, extra getter, writer replay, receipt clone, Source credit or quota renewal is authorized. The unchanged27 literals, commands, censuses, strict opaque remainder, dual original-biased consumers, G/P distinctions, extraction/Arc restoration and all accepted clauses retain their prior applicability.

## Remaining gates

Defects:1. Smells:0. Nitpicks:0. No observed runtime, compiled signature, complete positive producer receipt or sensitivity kill was earned. Resolve the actual continuation, obtain a different affected assessment and Root adoption, then perform complete source/test preflight and separately granted compilation/qualification.

Original A1-A12/7/44/Q195/Q1305/N194 and all27 controls remain required. HLD/API compatibility, Source/resource/work/RSS, installed Native/Python/CLI, Word/schema, immutable49/seven samples, package/WASM/SemVer and final integrated acceptance remain pending. Review END. No remediation performed.
