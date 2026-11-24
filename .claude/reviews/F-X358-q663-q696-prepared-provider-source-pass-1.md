# F-X358 Q663 to Q696 prepared provider source pass 1

**Reviewed**: Independent source assessment of the sealed44-member six-image candidate `.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123`, including120 sequential edits,12 complete diffs and15 new prospective test bodies. This reviewer did not author the source.
**Verdict**: 3 defects, 0 smells, 1 nitpick. Source selection remains blocked.

## Defects

### D1, document capture calls a private text-module associated function

`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/document.rs:4070`
`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/document.rs:4086`
`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/text.rs:3588`

The two new publication-window append paths call `crate::text::DirectRubyMetadataFailure::next_length`. Its defining associated function is plain private fn inside the sibling text module. The public-crate enum visibility does not make that associated function accessible to document. These calls cannot compile. Resolve the callable/privacy mismatch while preserving the actual checked-size policy and selected public API. This is a static source finding, not a claimed executed compiler diagnostic.

### D2, invalid backing can escape as an unsupported displacement

`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/raw_xml.rs:140`
`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/raw_xml.rs:143`
`.claude/plans/F-X358-design.md:6768`

begin_checked calculates a candidate physical/logical displacement from the claimed input length and returns Ok(None) for a nonzero, non-BOM displacement before checking that the claimed input suffix is the actual live reader suffix. The actual pointer check occurs only later through checked_position at153. Thus an invalid expected backing can be labeled unsupported without any Correspondence cause. The governing Q684 producer table distinguishes a genuine other displacement mode from a contradiction with the claimed live backing relation.

For a reader over `<r><n/></r>` after its actual Start, logical position is3. Supply a distinct allocation containing `x<r><n/></r>` with claimed opening1..4. Its extra byte produces candidate displacement1, so the function returns unsupported before checking the unrelated allocation. The one ordinary byte capture still runs, but the new failure output remains None instead of recording Correspondence. No runtime execution is claimed for this source counterexample. The equal-length copied-backing test only reaches displacement0 and does not distinguish this wrong branch order. Validate the genuine live backing relation before accepting an unusual displacement as unsupported, retaining expanded-mode and old semantic error policies.

### D3, preserved private None facades have no remaining caller

`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/ruby.rs:961`
`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/fixed/ruby.rs:1072`

The private complete_fragments and parse_ruby_content compatibility functions are now unused. Every actual call, including the ordinary path, goes directly to its prepared-capable counterpart. A complete literal-reference search of the defining module, including unchanged tests, finds only these two declarations and no calls or function-value uses. They are not cfg(test)-only definitions and have no local dead-code allowance. Root supplied the exact current crate-root inner attributes, which contain no allow(dead_code).

These disconnected private functions introduce dead_code warnings and cannot pass the mandatory strict Clippy gate with -D warnings. They also fail the stated live ordinary None-facade caller equation. Reconcile real ordinary callers and the selected compatibility seams without suppressing the warning, inventing consumers or changing protected old tests. This is a static lint/caller finding, not a claimed Clippy execution.

## Smells

None.

## Nitpicks

### N1, completion proof cites a different provider

`.claude/scratch/F-X358-q663-q696-prepared-provider-source-20261123/SOURCE-PROOF.md:51`

The proof cites fixed/document.rs8344 for the prepared formatter's delivered-aggregate completion. That line belongs to an older returned-model source provider. The actual new format_paragraph completion is fixed/document.rs9832, outside the old-Result closure and before final error selection. Correct the supporting citation in the next preserved packet. The inspected formatter code does perform the required completion, so this is an evidence citation error rather than a missing-completion defect.

## Source equations and protection

Authenticated the complete manifest SHA-256 `941ab5019be5b67281de6eed9d8aa2f1e743c9402958432731f918607b416c2f` and all44 members before and after assessment. Every beforeimage is byte-identical to its own fresh authority baseline. Independently replayed all120 sequential UTF8 byte edits, reproduced all six fixed images, applied all120 inverses and recovered all six complete beforeimages. Independently reproduced all12 complete unified diffs, including headers. Reproduced all98 literal source-index rows. These are ordinary byte/text checks, not Rust parsing or compilation.

The selected files contain995 old test attributes and15 additions: text2, document10 and core3. Independently checked byte-exact old test body/helper suffixes in all six images, with existing module/import prefixes retained. All16 explicit private returned_run_inputs None statements remain exact. Other213 protected controls reside in unchanged compiler rows, so their preservation is inherited through those exact rows rather than newly semantically audited here.

Compared every virtual row with the fresh own authority:5567 metadata,220 Rust/Cargo content and13 selected descriptors. Only the six authorized source rows change, with fixed-image sizes/hashes matching the actual retained files and modes unchanged. All214 other compiler rows and all7 other selected descriptors remain exact. This is the retained virtual recipe, not a walk or fresh authentication of an actual product tree.

The disclosed91 earlier working equations are not approved source by reuse. This review assesses the complete current120-equation candidate against fresh baselines. No stopped afterimage or old controller/helper/process record was opened or treated as authority.

## Other assessed source boundaries

The source keeps the frozen210 common capture shape separate from future Q694. Old public plain2/mapped4 and the selected checked5 remain distinct. The ordinary Mapped None path reaches the original substantive capture body immediately. Independently checked that entire original semantic body remains verbatim through its next method boundary. Required semantic WordFieldInput, maps, parser flags and native Result are not replaced by the optional numeric map. D1 and D2 still prevent acceptance of the complete checked route.

Inspected the six-vector prepared extension, direct existing slice_for_ruby_observation calls, actual event-derived positions, checked map growth and independent old/new map handling. The Q691 owned Ruby function receives Vec ownership before forming its short raw borrow, then ends that borrow before the actual typed/raw move. Q688 keeps Properties/Text/Base PlainInput selection separate from raw Plain. The main ComplexFieldProjection remains literal None, while the Ruby-line companion disables only new observation on the actual Field/Begin domain. No new semantic parser, capture retry or second emitter was found in the changed route.

The retained fragment emitter uses one actual piece visitor, old actions first, separate new map output and an independent new cursor. Zero-root handling retains the old borrowed/clone policy. The completed new fragment map alone receives word_only normalization. Mixed Some requests retain separate map operands and the old three-result tuple. The actual new fact allocation update follows the one emission and ends its observation borrows before installing owned bytes.

The prepared kernel classifies the actual incoming TextWalk before the old candidate clone, retains actual displaced storage only at the successful commit, and records actual same-item mutations, including equal/empty replacements, as generated. Unsupported routes release optional staging at the selected frontier. The terminal helper uses the necessary paired frozen/current walk and a separate conditional existing frozen returned-block traversal. These are distinct operations, not an executed serializer, a presence-only preclone scan or a measured one-scan claim. No source relationship is discovered by equal bytes or map equality.

Q696's helper checks the sticky cell before optional work, preserves literal inherited returned-block and validator Results through immediate pre/post checks, and moves each actual helper-local register failure into the cell before any later operation. The coordinator calls the helper once, checks the cell before interpreting Result/None, retains only actual inherited errors in its separate owned slot, and attempts the observing factory at most once. The inspected actual factory errors precede bind. Every delivered aggregate completes after the selected old write/admission/close result, including old Err and prebind factory Err. Actual old Err wins first. Typed conversion occurs only after old success. A real earlier factory Err precedes a newly generated completion-only mismatch. There is no bound-path fallback, fake capture, expected_previous repair or second final write.

These are bounded static source observations, not a clean overall assessment or measured borrow/runtime/funding qualification. D1 through D3 require remediation and another independent source pass.

## New test source and execution limits

Read all15 new bodies and their support code. The new refusal slots reject actual newly requested numeric-map, association-reserve or bound-frame metadata work. The corresponding call witnesses count actual reached helper/validator/factory/final-write/completion/admission/close/error sites. They do not assign provider success, Root, model, output or work allowance. The direct descriptor-omission and shortened-map tests exercise real existing guards and real lease restoration.

The prospective late-namespace three-mode test requires the actual helper/final-write/admission/close/old-Err witnesses and compares literal actual old errors. Its mode0 requires delivered completion on old Err. That is an appropriate qualification prerequisite, but remains unrun and cannot establish the desired frontier by source inspection. A missed prerequisite must remain an actual failed test. All15 new bodies, all old controls, RED/GREEN, strict checks, formatting, sweeps, mutants, guards, final union, provider/funding/B3/Native, SemVer and formal/final gates remain pending.

## Read account and disposition

Read the full candidate handoff, ACK, source/lifetime/error/caller/test/read/protection/roster/reuse/result and Root clarification records. Read the changed production bodies, new tests and required surrounding definitions in only the six authorized frozen before/fixed images. Mechanically reproduced all full-file equations. Current documentary scope used the bounded governing adoptions and the previously consumed Q696/Q697 contracts. Original PINS were not recursively traversed. Artifact and actual product paths inside ordinary records remained inert.

For D3, explicitly requested the missing crate-root attribute fact from Root. Authenticated both supplied members under `.claude/scratch/F-X358-q696-source-review-crate-attributes-20261123`, manifest `98865171ba9ebb972c42014afd3f717982d67433af8deaf317a3273c99f2c498`, and read only that inventory and HEAD1-10. No other214 source body was opened. An initial combined proof/source output truncated, so only later bounded excerpts and complete retained proof reads support this report. No truncated middle is credited as consumed evidence.

No actual tree, target, compiled artifact, executable, Native/C++, archive, held worktree, controller/process/helper record, network, compiler, parser, formatter, test or runtime was accessed or run. No source/shared record/status/ID was changed. Only this review report is written. Return to Root for remediation. Review END.
