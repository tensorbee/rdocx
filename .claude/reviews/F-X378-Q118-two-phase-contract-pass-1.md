# F378 Q118 two-phase amendment, contract pass 1

**Mode**: independent affected design contract review, no remediation.

**Reviewed**: frozen sole-plan image75071492e82d97f18615ff87c568a86952cd4b490eee80d13ffb37bfbb070e57, specifically its appended Q118 phase/map/helper contract at lines296-369. Live sole plan retains that entire image as an exact prefix and adds an unrelated1540-byte Q1126 late-allocation fixture tail. That separate finding is outside this assessment.

**Verdict**: 1 defect under existing Q118, 0 smells, 0 nitpicks. The affected phase/publication handoff is not ready for implementation. The completed partial map repair and unaffected approved contract are not reopened by this verdict.

## Independence and authenticated scope

I authored neither this amendment nor its partial implementation. Earlier read-only preparation identified the timing concern without editing source or plan. Read the amendment packet HANDOVER first and independently authenticated all10 members against manifest `ac707e3bc1f61b5607155998bdc451d3dedc527269407ac8649650110008a0e1`. Its complete prior plan is an exact byte prefix, with11675 appended bytes.

Read partial implementation HANDOVER before members and independently authenticated all20 members against manifest548c6111b59790c2c7ec3253f8a4f4a5cbc4714d5f279733caac8634b83284c8. Original Field is9535e0df39615c09f6d47f2e4c1e2fdc09021b3fa78ae0abfe51563ac6be9dc0 and partial Field is829b4fb1a4b6cdfadc34e65b480b76014ccfec5ac6805a87ff0ee093ce5b5b26. Native source seams are the current b128429f context. This report uses those frozen source images, not an active author's changing work.

The assigned report path was absent. Only this report is written. Root's actual partial24PASS/8FAIL checkpoint remains partial. No new source qualification or runtime success is supplied here.

## Defect

### D1, Q118 final copied-owner publication precedes the new maps it must consume

`.claude/plans/F-X378-design.md:304`

The amendment fixes phase A through the complete old mandatory prefix and actual copied-story reference publication, then permits new selected-owner discovery/maps only in phase B at plan308-310. The retained prior contract at plan55 requires copied selected stories to wait for final note/comment maps and receive one final reference transformation. Plan365 also prohibits cascading substitutions into generated outputs and says old outputs remain unchanged. The amended text does not reconcile those duties for a copied header whose newly discovered note/comment requires an additional cross-owner map.

This is a concrete source conflict rather than hypothetical scope expansion. Original `crates/rdocx/src/field.rs:6181-6207` seeds note allocation from selected body/comment input. Its companion helper at `field.rs:8186-8218` seeds the selected body and recursively notes/comments, without the newly promised header roster. Partial829b collects fresh copied stories and their identity maps at its `field.rs:6820-6833`, then consumes that collection for the stated one final note/comment-reference publication at `:6920-6940`. That occurs before the later old insertion/numbering and note publication which plan304 requires to finish before phase B.

A newly selected header-only note/comment can therefore add a map after its fresh copied header has already received the publication that the amendment freezes as phase A. Neither the proposed FragmentDependencyMaps result nor the style/numbering definition helper specifies a final cross-owner reference handoff for that previously copied owner. Those maps contain style, abstract and instance identities, not the missing final note/comment publication decision.

Simply moving old fallible publication behind new owner lookups would break the selected old first-error/Source prefix. Reapplying the combined map globally to phase-A output would violate the single original-owner transformation rule and can cascade generated IDs into another original key. Replacing old actual Source outputs with retained model bytes would violate their identity and producer boundary. The plan must select a concrete compatible handoff before the worker can implement this affected phase split.

Keep this as existing Q118 contract debt. No new product bug, finding ID or demonstrated runtime failure follows from the design inconsistency itself.

## Required bounded clarification

Separate the dependency-definition maps from final note/comment owner-reference maps in the phase contract. Name which actual fresh copied-owner records and original XML/storage/Source handles remain pending, which results have truly completed in phase A, and the exact final publication boundary consuming both old and appended maps. State how a newly discovered map reaches a header already allocated by the old prefix, including identity precedence and safe-reuse rules.

Preserve every reached old fallible Source/read/write/allocation/validation result and its first-error order. Preserve the exact no-new-owner call sequence. Do not rerun old Source operations to reconstruct an output, replay a whole owner merely to obtain a map, create a model fallback, manufacture a validated-output certificate or introduce Source/input roles. If the chosen handoff requires changing the previously selected one-publication schedule, that precise behavior and producer/error boundary needs an explicit same-owner amendment and independent assessment. It must not be hidden as an implementation detail.

The clarification should bind an actual copied-header/new-note or comment discriminator to the final emitted reference and copied definition, alongside the existing A/AMerge1 style discriminator. Preserve the original failure if admission or a required producer is not available. Do not claim a private signature or unexecuted source proposal is a real successful caller.

## Other affected contract assessment

No additional supported finding was established in the style/numbering portion. Retaining actual original style/numbering Arcs before destructive pruning is a concrete handle-preservation step, not another owner scan or Source producer. First-definition-per-style-ID remains explicit. The proposed source-keyed completed maps distinguish processed identity results from absent definitions and keep nonidentity replacements separate from the unchanged phase-A patch loop.

The existing style planner at `field.rs:7420-7500` has real collision/equivalence and suffix decisions to factor. Existing Native `remap_merged_numbering` at `document.rs:53919-54091` computes the actual abstract/instance maps and owns the checked allocators/publication. Factoring those definitions from body rewriting can expose their actual results without a serialized-output reconstruction. Same-document source-owned validation already has a concrete model-based check at `document.rs:53855-53889`. The amendment retains old phase-A ordering, shared abstract reuse and new-definition-only phase-B validation rather than adding a fabricated Document or another body insertion/drain.

The A to AMerge1 and newly selected original AMerge1 to AMerge1Merge1 discriminator at plan363 is source-supported by the current used-name set and suffix allocator. It distinguishes early union from preserved old allocation, and simultaneous original-key edits from cascading substitutions. New-owner edits must use actual original XML and real Source/storage handles, without replaying the whole old note/comment patch loops. Style/numbering type/borrow/visibility/consumer feasibility still requires actual source assessment. Those unperformed implementation checks are not additional defects in this review.

## Smells

0.

## Nitpicks

0.

## Remaining boundaries

Q118 is unfinished. The current partial24/32 passes do not close its full roster/maps, and actual T-LEGACY-0/F341, S-NONE context, all32 predicates, Q120/provider barriers, sensitivity, HLD/scoped/microscope/integration and final sprint gates remain required. The unrelated Q1126 fixture correction is not assessed or waived. No status, claim, provider completion or broader implementation grant follows this report.

No source/plan/scratch edit, Cargo/helper/fixture execution, binary/target/process query, cleanup, status or git mutation ran. Only this assigned report was written and prose-checked. END. Return control to INT and release the canonical report-only lease.
