# F-X358 Source16 namespace prefix4B applied pass 7

**Reviewed**: frozen prefix4B, 12 changed existing Rust files and their 3289-line forward diff set, against the current adopted Source16 namespace contract and its clean contract pass3.
**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Basis and boundary

This is an independent applied review. This reviewer did not author the F358 source. The preceding Native contract review ended before this task. Read prefix4B HANDOVER first, 2278B SHA25618d6d9526ddf56b9a7d969e8c5b5885831a281a04063d46a2afd3c9bab246155. Authenticated every member of the actual repository-relative array58 manifest6ed04e5e06aeace1ad4838b7fb86a9d348450bd018acc1ea3a6b73716c202d1a.

The bound canonical plan is1957789Bcdc2174bbf730d5674920e19de12537676c9cde6094e85fc6660d91476e315d2. Worker HEAD/Base is11b52ba62cc2a321667e669f3afc8729e813ef3a. Read its operative namespace acquisition, representation, seven-method, value-rule and resource clauses, the independent clean namespace contract3 and applicable AGENTS/WORKFLOW/microscope rules. F358 remains in-progress. No live worker, source, progress, canonical plan, status, target, executable or process was changed or queried. This report is the only file written. No Rust, formatter or product runtime ran.

Root reports actual prefix4B CHECK58357/e7eae2 outer0 authenticated36b26f, with exact source/index guards,0errors and20warning messages. That is compilation only. All old46 plus new4 whole bodies and the seven-method external client remain UNRUN. The namespace increment remains unfinished. Other raw carriers, complete group/detach/ordered-edit/COW transport, construction metering, the same-pass consumer and current/read/own-hold work are explicit later debt. This review does not manufacture findings merely because that unclaimed work is pending.

## Defects

### D1, Q-S961-INT-2240, new context APIs bypass the existing owner admission

`.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX4B/text.FINAL.rs:18053`

The new CT_R method acquires namespace data and directly invokes from_xml_with_prepared_observation. The old public CT_R entry calls admit_word_reader first at18045. The substantive run core at18150 has no fallback admission. The same omission exists at every new public owner boundary:

| Owner | New entry in frozen PREFIX4B | Existing admission seat |
| --- | --- | --- |
| CT_R | text.FINAL.rs:18053 | text.FINAL.rs:18045 |
| CT_P | text.FINAL.rs:31828 | text.FINAL.rs:31848 |
| CT_Body | document.FINAL.rs:17195 | document.FINAL.rs:17485 |
| CT_Tc | table.FINAL.rs:3555 | table.FINAL.rs:3657 |
| CT_Row | table.FINAL.rs:4071 | table.FINAL.rs:4124 |
| CT_Tbl | table.FINAL.rs:4552 | table.FINAL.rs:4656 |
| CT_Sdt | content_control.FINAL.rs:2425 | content_control.FINAL.rs:2441 |

These new entries pass None for the old control cursor even where the old entry creates and supplies admitted.controls. The checked acquired opening is namespace constructor data, not the existing whole-owner source admission. The approved contract explicitly requires the old source admission and typed construction to execute once under the supplied context, at canonical.md:10894-10910.

This omission bypasses existing constructor/resource/structure qualification and forced consumed-owner close validation. admit_word_reader at document.FINAL.rs:12865 clones the real positioned reader, forces check_end_names=true at12875, then validates the actual owning close and performs source admission. The new direct calls do none of that. A concrete discriminator is a genuine consumed q:r opening with its matching active resolver, but a mismatched closing QName, using a caller Reader configured with check_end_names=false. Namespace acquisition still succeeds. The new run core reaches its local-name End handling without the old forced QName check, while the old public admission refuses. This is source-derived evidence, not a claimed executed result.

Recommendation: restore the corresponding existing owner admission once before typed construction, using the actual acquired semantic prefix/context and correct owner role. Preserve its exact resource/error disposition and its actual admitted controls handoff where the old public route supplies one. Do not blindly reuse a fixed legacy w seed for genuine q/default-context partners, add another parser, delegate to a stricter checked-replacement API or enable unrelated output collectors. Add genuine all-seven valid-context and malformed-owner/old-admission controls, retaining the existing paired-zero-child positives and all old methods' behavior. Root registered and adopted Q2240 during this pass. No remediation was performed here.

### D2, Q-S961-INT-2241, part wrapper End discards the still-active parent frame

`.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX4B/header_footer.FINAL.rs:330`

The header/footer outer loop holds one namespace value. A started hdr/ftr applies its declarations at308, but every End replaces that value with a new closed empty frame. Footnotes/endnotes at footnotes.FINAL.rs:188 and comments at comments.FINAL.rs:157 use the same reset pattern. These operations do not restore an enclosing lexical wrapper.

Nested recognized wrappers are an existing admitted reader shape, not a hypothetical future domain. document.FINAL.rs:25004, part_reader_dispatch_retains_only_original_binding_updates, constructs an outer q:hdr with repeated nested q:hdr wrappers followed by q:p siblings. The part reader's global wrapper classification at4004-4019 and persistent semantic dispatch law at4023 cover this existing behavior. Metadata must describe its actual lexical scope without changing that semantic dispatch.

Use an outer q:hdr declaring q=W_NS and x=urn:outer, an inner q:hdr declaring x=urn:inner, then a paragraph containing a Field after the inner close but still inside the outer header. The physical parent of that paragraph has q=W_NS and x=urn:outer. Current inner End instead resets namespace to Closed(empty). That false frame is supplied to CT_P at header_footer.FINAL.rs:279 and then its Field capture. It reports known absence of q/x where real inherited bindings remain. The persistent word_prefixes vector cannot repair the physical frame and must not be used as its substitute. The same problem applies to nested recognized notes/comments wrappers. This is an applied scope-data defect even though the later strict namespace consumer is unfinished.

Recommendation: retain and restore the actual physical frame at each visited wrapper Start/End, separately from the intentionally persistent semantic dispatch vector. Preserve the existing helper-consumed child boundaries so a paragraph/note/comment close already consumed by its child does not pop the outer scope twice. Restore an invalid live ancestor as invalid rather than clearing its failure by constructing a new empty frame. Add admitted nested-wrapper Field controls with inherited bindings, local shadow/reset and following outer siblings. Verify both the actual decoded frame and preserved old model/bytes/errors. Do not reject the existing admitted wrapper shape to avoid this transport. Root registered and adopted Q2241 during the pass. No code was changed by this reviewer.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other bounded checks

The acquired resolver parent uses one actual clone/pop, preserving lower undeclarations rather than folding bound-only level output. URI acquisition uses decoded_and_normalized_value with the real opening decoder. The supplied active context remains unchanged, owner local/QName is checked, and metadata-only observed_opening failures remain sticky Invalid on old complete-reader paths. New-method bad-context refusal remains distinct. The initial new controls cover hidden resets, decoded URI, wrong owner/context and caller resolver preservation. They do not yet exercise D1 or D2.

RetainedNamespace capture distinguishes Unknown, actual StoredScope dictionary agreement, actual assembled Pieces and sticky Invalid. The run capture pairs real bytes with the physical parent frame, and run-kind assembly takes that same captured operand. Mixtures with other raw carrier kinds are not relabeled complete. Current source grouping/detach/COW and broader deferred transport are explicit unfinished scope, not proven successful by this prefix. Source/Original roles, model equality and the retained producer receipts remain independent. InlineRunSource's manual PartialEq preserves its prior semantic fields instead of allowing new namespace metadata to grant model equality authority.

The optional root_attribute_value_prefixes extension retains the old None dependency rules and borrowed values. Its selected checked mode uses one ASCII walk and first-colon handling, preserves unprefixed xsi default dependence and the existing unprefixed MC rule, meters reached byte/token/capacity work and leaves partial extraction invalid on overflow. The same-pass owner consumer and full construction resource integration remain pending. No helper-only Some control is treated as full namespace acceptance.

All12 full forward and inverse diff files were independently reconstructed from their bound before/final images and matched exactly. A completed read-only lexical scan found1280 original test bodies with unchanged string and character literal sequences, no removed old test names and exactly four new namespace bodies. Diff inspection attributes the old body changes to private context/carrier operands and the new namespace field spelling, rather than fixture or expected-value replacement. This literal/inverse evidence is not a Rust AST, type, runtime or complete semantic-equivalence proof. The earlier slow read-only scan was interrupted without file writes, and only the completed successor supplies this evidence.

The four additive bodies are namespace_value_work_preserves_rules_and_short_circuits, all_seven_consumed_owner_namespace_methods, namespace_acquisition_preserves_hidden_resets and namespace_acquisition_decodes_uri_and_checks_owner, each with the fx358_source16 prefix in text.FINAL.rs:79457 onward. All remain UNRUN. No output baseline, source permission, error expectation or public outcome was changed by this audit.

## Disposition

Q2240 and Q2241 require separate normal remediation and a different affected successor review before the planned whole-body runtime gate. Old failed compiler epochs remain preserved. The successful ordinary check and this bounded audit do not complete the namespace phase or F358. Current-source applicability, full retained lifecycle/consumer/resources, external client, scoped/LOCAL/provider and all final gates remain due. This pass ends after writing this report.
