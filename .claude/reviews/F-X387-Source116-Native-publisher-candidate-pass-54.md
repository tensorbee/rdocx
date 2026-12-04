# F-X387 Native publisher candidate pass 54

**Reviewed**: the frozen Native-only candidate and its complete forward/inverse diff against Source116, including the private effect arena, scalar-source observations, terminal action callers, rollback, work accounting and four additive controls.
**Verdict**: 2 defects, 0 smells, 0 nitpicks. The candidate is not cleared for live adoption.

## Basis and boundary

This reviewer did not author the candidate or its proposed representation. Read AGENTS, CLAUDE, WORKFLOW and microscope requirements. Confirmed canonical sprint/s96.1 and F-X387 in-progress in CURRENT_SPRINT and BACKLOG, with an approved plan. Read the relevant original domain, test and HLD-impact clauses, the supplied operative source-choice/activation contracts and the subsequent physical-scope contract disposition. Existing unrelated changes were preserved.

Read the actual candidate HANDOVER first, 14596 bytes SHA2564f6824fee47ad56755759f1f6245fc1b1c48db44f9e59f0f2226c6fd735e64d3. Authenticated all14 members of dictionary manifest2519164e42b7aacba4ccc7857ddd44e2f7ba8a48d70ac3d0a475a2c7631fb1ca and all9 INPUT-PINS. The candidate is4568163B5618824dc65852b0056f20e045e0583f6b21eeff92d5e9e4ba1d87113a5b8509. Its beforeimage is4534113B8a9ef008c030eaca0c00c554a9c130c509154525af3a60f6714a88b190e4109e. These are immutable scratch images, not moving F358 or live Native source.

Independently applied the complete forward and inverse unified diffs in memory. They reproduce the candidate and restore the entire Source116 beforeimage exactly. The old273 test attributes and four additions give277. The inspected old test changes are explicit private None arguments and the new optional Metadata field. Old assertions, literals and expected values are retained. This static preservation evidence is not a Rust typecheck or test result.

No worker, product source, canonical plan, progress, status, target, executable or controller was changed or queried. No compiler, formatter, product runtime or process probe ran. This report is the only file written. All four new controls remain UNCOMPILED and UNRUN. The historical Native17 mixed-data and public-space failures remain open product outcomes.

## Defects

### D1, Q-S961-INT-2242, the added observation path copy is infallible

`.claude/scratch/F-X387-Source116-Native-publisher-candidate-20261203/comparison.CANDIDATE.rs:33509`

After a successful old child publication, the new observation branch clones content_source.physical_path with Vec::clone. A real nonempty source path therefore adds an infallible heap allocation solely for metadata. Allocation failure can abort instead of recording unavailable observation metadata and allowing the old semantic Result and its later errors to finish. The fallible row-vector reservation at16835 occurs after this separate allocation and cannot protect it. Billing the resulting path capacity at33510 also does not make the allocation fallible.

This contradicts the selected observation failure law and the candidate's claimed pending-on-allocation behavior. It is a source-derived failure-path defect, not an observed allocation failure or runtime result.

Recommendation: either borrow an already held immutable path with the exact required association, or perform this additional copy with checked fallible reservation and a pending disposition on failure. Preserve the old writer/error sequence, charge actual reached path/header/capacity work and do not manufacture a partial successful row. A row reservation failure and a path-copy failure need distinct reached-prefix coverage.

### D2, Q-S961-INT-2243, failed effect storage can erase actual publication activation

`.claude/scratch/F-X387-Source116-Native-publisher-candidate-20261203/comparison.CANDIDATE.rs:30148`

record_publication_effect sets only effects.pending when its vector reservation fails, dropping the effect that identifies an actual successful property, scalar or whole-Field publication. record_field_execution has the same loss at30160-30161 when it cannot retain a completed child execution. The state does not separately retain whether the lost record represented a changed publication or only a nonactivating Retain.

The nested consumer exposes the consequence at47128-47149. A DescendantExecution with selected0 and pending=true is classified inactive at47136. Its invalidity is placed in retained_pending, which is merged into pending only when another selected effect exists. A successful changed child whose effect recording failed can therefore become selected0/pending=true at its first summary, then selected0/pending=false at an enclosing summary with no other active effect. Conversely, treating every pending-only state as activation would incorrectly change the documented retained-only outside-domain policy. The two situations have already been collapsed into the same representation.

The contract requires actual publication to determine activation independently of metadata availability. The candidate has no live protection gate yet, so this report does not claim an observed accepted document or a currently executed outside-domain downgrade. The implemented producer/summary handback nevertheless cannot faithfully carry the selected disposition required by its future consumer.

Recommendation: retain a lossless actual-publication discriminant before fallible record storage, separate from retained-only metadata failure. Propagate it and its pending state through child summaries, arena transfer and rollback even when no detailed row survives. Preserve the distinction between a real changed publication with unavailable proof and a Retain-only operation. Exercise nested storage-failure propagation after a genuine publisher success, together with retained-only and late-old-error contrasts.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checked without additional findings

The compositor effect comes from the actual nontrivial successful writer, and the policy outcome retains the original diagnostic Boolean plus the actual appended policy index. Ignore/equal-property returns remain RetainedOriginal. Actual property publication is not inferred from a diagnostic or policy record alone. Both-Complex whole publication records its actual reason and IDs without relying on ordinary conversion-witness growth. See comparison.CANDIDATE.rs:44925-45078 and45470-45482.

The scalar observer is attached to the old selected restore/fragment operations. The boundary-space receipt is recorded after the actual Writer insertion. The deletion-name adjustment follows that old name rewrite. Root-only namespace retention was traced through the unchanged restore_extracted_root implementation at31657-31753, which removes root declaration ranges and retains the descendant suffix. The candidate's suffix check at16849-16866 is at the known old opening boundary, not an XML substring search or another original-source permission. Complete final wrapper/ancestor coordinate transport remains a separate unimplemented requirement.

Paired Replace excludes preparatory publication and projected no-op. Both granular loops record after the actual action and old unbinding succeed. Whole-run and marked inline-control actions record after their old revision writer succeeds. Source rows retain existing FieldPolicyRunSource metadata Arcs, not strong lower FieldSource handles. Current role, slot and scalar-bound checks are substantive local validation, while the missing original-context checker is not impersonated by them.

The flat arena avoids a recursively owned effect tree. On ordinary successful transfer, its child effect-range relocation, summary end relation and policy-window relocation agree with the scope-local suffix scheme. The old policy-owner remap remains before local consumption. Reverse traversal skips the contiguous child interval rather than interpreting child policy indices as direct parent effects. No additional index-remap defect was established. D2 prevents approving its failure-state representation.

Rollback extends the existing mark with effect length and pending state and truncates discarded suffixes. Old source/policy/postcondition checks remain in place, and no lower provider getter, fabricated Some context, source allowance or replacement gate was introduced. The fixed private representation growth is real resource debt, not a measured RSS claim.

The row-envelope exclusion was checked against the exact pinned input grammar. prepared_field_result_owner creates CT_P, whose original paragraph reader selects Inline SDT ownership. The pinned control reader owns r/fldSimple/revision children in that domain and retains p/tbl/tr/tc raw, with nested SDTs inheriting Inline. That does not supply the typed Table/Row required by the generic marked_table to mark_control_owned_rows route. The exclusion does not qualify arbitrary model mutations or waive their existing source/admission requirements.

The legal inline-control equal-signature fallback at43620-43664 still returns original source or invokes the old publisher with None, then records its existing OriginalCurrent policy. Before full context-consumer adoption, its nonactivating retained-source choice must be accounted for by a concrete existing policy handback or an explicit observed cut. This audit did not establish a separate defect merely from the absence of the new row, because the existing control and source-policy proofs remain present and the final consumer is explicitly outside this candidate. It is not credited as completed scalar-context coverage here.

## Remaining qualification

The HANDOVER explicitly leaves complete wrapper/ancestor output-coordinate recipes, the original header/context provider, the normalizer, top-level whole-conversion protection and paired-host Q2179 outside this candidate. Those are unfinished integration requirements, not successful proofs. Local run-payload coordinates must not later be treated as final Field-result coordinates without an actual terminal copy/splice handback. No literal search, guessed wrapper length or sibling geometry qualifies that transport.

Actual positive source-bound scalar/effect and nested-arena controls, meaningful failure-prefix controls, compilation and affected old tests remain required after correction and a separately authorized apply/check. The four current source-only controls do not establish successful completed Field input membership or a working final context gate. Namespace-provider source applicability and F358/F387 parser reconciliation remain separate barriers.

The review ends here. Remediation and independent successor assessment are separate phases. No live adoption, full protection closure, LOCAL/provider completion or final acceptance follows.
