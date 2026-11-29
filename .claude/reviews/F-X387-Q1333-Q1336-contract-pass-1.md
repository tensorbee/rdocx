# F-X387, Q1333 to Q1336 bounded contract review, pass 1

**Reviewed**: The8-payload scratch mechanism/test proposal49819dd4, current frozen comparison.rs fcc88369 and its relevant existing publishers, capture/guard consumers and actual qualification/diagnostic receipts.
**Verdict**: 3 defects, 0 smells, 0 nitpicks. These are prospective mechanism-closure defects, not newly executed product failures.

## Bounded independence

I authored the prior b98 implementation and seven controls, including the later Q1329 addition. I did not author this new input-owner acceptance-receipt mechanism, metadata-boundary proposal or Q1335/Q1336 correction prescription. This review is independent only for those new mechanisms and proposed corrections. It is not an independent whole-implementation review of my own earlier work, nor a claim that my old control oracles were correct.

Read HANDOVER first and all8 payloads. Manifest6874818acfd624012ca6b0340602578404362e5838452c921b786a1cb571a88c authenticates. All29 current worker source/configuration pins match fcc. Canonical plancc9d0f10 and its adopted Q1333 to Q1336 constraints match the bound image. Authenticated55 current qualification members and both6-member diagnostic packets. Read all actual body footers and four first failures, the opaque diagnostic's actual accepted/edited/original/rejected guard data and the empty-paragraph work diagnostic.

Actual LIB and8 catalogues are0. Bodies1/4/5/8 pass. Bodies2/3/6/7 fail respectively at the public opaque acceptance postcondition, reordered-control equality, invalid old-error oracle and zero-Field capture count. Those are distinct frontiers. The Q1329 block and later work/nested tails remain unvisited. The earlier b98 public-support epoch remains separate. No new command or product execution was performed here.

## Defects

### D1, the actual original-biased replacement publisher has no receipt producer

`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:64`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:26945`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:31540`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:31559`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:31590`

The proposal appends RunProperties receipts only in compared_run_xml. But a non-Field cached-result Run with changed text follows GranularAction::Replace into paired_run_replacement. That function clones the edited Run, explicitly calls preserve_unmodeled_run_properties with the original, then directly calls publish_run_source. Only its special case where both whole operands are Fields delegates to compared_run_xml. Plain cached-result Runs do not take that special case.

This is another actual producer of edited modeled properties plus original opaque properties, under the same actual Field result comparison. For example, an admitted same-instruction PAGE result changing text and b/i with original/edited x:note differences uses that source-biased publication policy but obtains no proposed receipt. The expected edited guard still carries edited opaque facts, so the new reconciliation does not cover that publication. The consumer cannot repair the omission from diagnostics or candidate output without violating its own authority rule.

Close receipt creation at this substantive publisher, including its actual selected source operands, branch/presence choice, successful publication and existing rollback/decline paths. Add the corresponding literal text-plus-property/opaque discriminator. Do not widen policy to inserted unrelated Runs or use generated output as source proof. This is a caller-census gap in the new mechanism, not a runtime result for that example.

### D2, one edited physical owner may legally receive fragments from different original owners

`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:25`
`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:64`
`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:85`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:21209`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:26837`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:26934`

The receipt contract declares different original sources for one edited owner a contradiction. Its address identifies the edited physical element and its consumer replaces that owner's expected property fact. That is not sufficient for existing Word/Character alignment, which fragments physical Runs. coalesced_granular_alignment keeps actual original/edited owner pairs separate, while the publisher selects each group's original and edited property sources independently.

An ordinary admitted result can have original Runs `one ` and `two` with distinct original opaque properties, paired with one edited Run `one two` and edited modeled formatting. The two groups retain different original RunSource owners and the SAME edited RunSource owner. This is lawful fragment provenance, not an ambiguous input owner, and merge_unit_runs does not merge those different original owners. Both calls can publish different original-owned residuals on their corresponding scalar fragments. The proposal instead treats their two receipts as conflicting, or has only one expected property location to replace.

Close the actual fragment-to-owner representation and consumption contract. It must retain the real selected producer intervals/physical owners and structural domains while representing legitimate fan-in as well as fan-out. It cannot deduplicate by equal text, reject a valid relationship as source contradiction, concatenate across owners, replace an entire edited owner's residual indiscriminately or derive intervals from candidate output. Add a fixed two-original-to-one-edited control with distinct original opaque facts, alongside the proposed one-to-many control. No execution of this case or new ordinary refusal is authorized by this finding.

### D3, newly guarded control root attributes have no original-owned receipt payload

`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:66`
`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:91`
`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:97`
`.claude/scratch/F-X387-q1333-q1336-proposal-20261129/PROPOSAL.md:133`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:25970`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:26451`

Q1334 intentionally makes actual sdt and sdtContent retained attributes observable at their entry boundaries. Existing compare_control_from_xml replaces only the inner content in original_xml and restores the original owner root, retaining those original openings. Yet ControlProperties source payload is expressly limited to sdtPr/sdtEndPr slots, and reconciliation replaces only those selected property boundaries. Its consumer receives expected plus receipts, not another original package from which it could obtain omitted root attributes.

With identical control content/type/data binding but different opaque x:note on sdt or sdtContent, the actual writer retains the original attribute. The newly strict direct guard correctly distinguishes the edited attribute. The proposed receipt has no original root-attribute fact with which to reconcile that expected entry boundary. Keeping the old public policy therefore remains incompatible with the proposed guard expansion on these concrete surfaces.

Specify actual source-owned payload and receipt consumption for these retained openings, or an equally concrete bounded mechanism that preserves their strict direct-guard distinction and existing original-owned publication. Retain exact qualified names, values, namespace/QName context and child/domain order. Do not omit the attributes, apply a global opaque eraser or reinterpret original metadata as edited. Add public paired root/content-attribute controls separately from direct metadata negatives and the sdtPr tag case.

## Smells

0.

## Nitpicks

0.

## No additional finding established

Source-owned expectation receipts are a bounded direction when earned by actual selected physical input owners and consumed only in the acceptance expectation. The proposed direct/rejection strictness, actual role/story/current path/slot checks, owned source payloads, nearest-frame requirement, no diagnostics/output authority, atomic contradiction cause and append/transfer/truncate lifecycle are explicit. They need implementation proof after the three closure defects above. Missing observation does not become a qualified display or a Source grant.

The metadata helper proposal keeps actual namespace-qualified facts and structural domain roles/ordinals, rather than treating tag/id values as owner identity. It includes aliases/local shadows, opaque unknowns, ordered events and presence. Synthetic-wrapper handling distinguishes the actual generated pre-offset binding from a same-spelling producer declaration, including source shadow and restore. It does not select a spelling-based residual eraser or change story_wrapper's tuple. The additional origin stack, source/path copies and selected-subtree work remain real required costs, not compiled or measured results.

Q1335 changes a genuinely inappropriate old oracle. PAGE/DATE has an actual recorded Ok physical correlation. Removing the one literal cached-result Run creates the intended5-versus4 physical contradiction on the pure-marker fixture. Its exact generic correlation cause is source-predicted from the owning old branch, not already observed. The prospective diff preserves the whole Q1329 block. An unexpected detached/shared/setup outcome must still stop actual execution rather than changing the predicted string. This does not retroactively visit the earlier failed body's Q1329 tail.

Q1336 preserves both current snapshot producers. guard_source_body_at captures G against the source-faithful model, and project_source_body captures P against that same source model before its own analysis cleanup. Their separate configuration/story/coordinate and graph-read differences matter. Independent G/P vectors plus literal source-graph facts are a meaningful oracle for acquisition, unlike multiplying the failed count by2. Qualification remains a different once-per-actual-guard-tree metric. Nested overlap, prepared rebinds, getters, copied scope/path/story bytes and normal/error alias lifecycle all remain explicit. New receipt and metadata observations still require actual-site instrumentation and bounded source preflight, not inferred constants.

## Disposition and evidence limits

Return to normal mechanism authoring for these three bounded gaps, then obtain a different affected contract assessment and Root adoption before implementation. This review does not amend the canonical plan or patch a source/test/evidence file. It grants no Cargo, runtime, target inspection, model constructor, Source operation, status change or approval. All actual fcc outcomes, failed/diagnostic epochs, unvisited tails, original b98 support evidence and Q1335's unexecuted prediction retain their exact roles.

Full A1-A12/44/Q1305/Q195/N194, genuine nonempty publication leaves, source/opaque/presence/ignore/story/namespace/work/resource obligations, sensitivities/restoration, scoped/static/HLD/full independent implementation microscope/integration and every final installed/native/Word/schema/hash49/RSS/SemVer/full rider remain mandatory. Only this bounded review file was written. END.
