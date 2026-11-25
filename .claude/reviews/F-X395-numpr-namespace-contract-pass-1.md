# F-X395 numPr namespace repair contract, pass 1

Verdict: 0 defects, 1 smell and 0 nitpicks. The omitted numPr consumers and transformed-image proof are concretely covered by the proposal. Restrict the new retained-local decoding and overlay to scoped Publication before application. No semantic failure or runtime result is inferred from that structural issue.

## Scope and independence

I authored the integrated F397 property-order donor and F396 RTF donor, but no F395 product implementation or this repair proposal. This pass assesses Q1005/Q1006 against the ended namespace source-pass findings. It does not independently re-review my donor behavior. Language Q1003/Q1004 is a separate approved amendment and is not folded into these images.

Read HANDOVER first and authenticated all17 ordinary members of active395 `.claude/scratch/F-X395-Q1005-Q1006-numpr-proposal1-20261125`, manifest `1eee04ee92ac8adeda983f41c9fc69303e18cd3fd36f8e6a55196ddeca7069a6`. PROPOSAL.md is `6c57cf2d8cce892cf2fbaa3b0894e05bb0c85c6a635c44178df8b74546ddb371`. Read the complete proposal and all three forward/inverse deltas, their actual complete before/candidate images and two test bodies. Independently regenerated all three forward and inverse diffs from those images and obtained exact equality. The proposal is unapplied, uncompiled and unrun.

Packet citations below refer to those immutable files. Existing source citations refer to the preceding source1 fixed image identified in the proposal, not a later moving candidate.

## S1, new owner-scope decoding runs on paths that discard its result

Citations: packet `candidate-paragraph_properties.rs:1687-1701`, `current-paragraph_properties.rs:1637-1653`, `PROPOSAL.md:13-15,23`. Supporting source1 `crates/rdocx-oxml/src/text.rs:5941-5960,31627-31646`.

The candidate unconditionally decodes raw_namespace_declarations from the prepared numPr start, copies source_context into an owned Vec and overlays every retained local declaration. Only afterward does it select that result for scoped Publication. Source instead uses its original source_context, and ordinary Publication uses None. Both paths therefore perform the new decoding and map construction but discard its result.

This is not a newly proved namespace error. Prior Source qualification already parses the actual local declarations, and prior ordinary Publication registers its numPr emitted scope, which also consumes them. I cannot establish a new supported-input semantic refusal merely from this earlier extra pass. No runtime was executed. The concrete smell is redundant mandatory work and an unnecessary fallible producer on paths whose selected direct behavior is meant to remain unchanged. It contradicts the proposal's intended separation without supplying those paths any needed value.

Compute and retain the owned declaration/overlay data only when scoped is true, with that data and its borrowed pairs alive through the final child and End. Preserve the actual Source context equation and ordinary None equation, without introducing a replacement scope, parser, flag or new fallback. Keep the existing Source/no-frame transform bypass inside write_num_pr_transformed_leaf. This correction needs no invented semantic failure or changed fixture expectation.

## Q1005 consumer and transformation assessment

The proposed owner context is captured before qualify can add a generated declaration. It includes actual retained numPr-local declarations and excludes any later generated binding from the original operand. The existing emitted numPr scope remains live through all children and End. Selected ilvl/numId leaves, extras at boundaries0/1/2 and both raw/extra tail alternatives receive that same context. Typed Tail::Revision keeps its existing substantive retained-revision publisher. The actual sort keys, current-value/removal decisions, multiplicity and order remain unchanged. See `candidate-paragraph_properties.rs:773-846,1687-1804` and `PPR.diff`.

Unchanged nonplain leaves and ordinary raw extras/tails now reach context.write_raw. A plain removed leaf still emits nothing under the old policy. Canonicalized, replaced and scrubbed leaves use one substantive transformed-leaf helper, including the extras scrub branch. The helper's Source/no-frame branch immediately invokes the old numbering writer with its old output prefix and emission. Its scoped branch invokes that writer once into a private record, preserving the existing prefix validator and decoder before the new meaning proof. See `candidate-paragraph_properties.rs:709-771` and source1 `crates/rdocx-oxml/src/numbering.rs:821-936,949-957`.

The generated root scope is earned from the actual produced Start/Empty, retained through the write and dropped on error. The helper checks original raw under that actual produced destination before checking the final produced image. These are different necessary checks. The first can detect a fresh declaration retargeting an originally absent MC/XSI token. The second covers remaining external dependencies of the final selected bytes. A final-only check would not prove original absence once a declaration had become local to that image. No new declaration is placed into the original context and no prefix validator is weakened.

The emitted object is exactly the produced Vec. In emission mode it is obtained from the existing new_source_record_output, after the same existing leaf writer. The temporary record's outer guard ends before final transport. prepaid_xml_transport then covers the same produced byte slice written once to the real destination. There is no second leaf writer, post-check stripping or different emitted image. This follows the existing PPr modeled-record pattern, not a new preparation framework. See packet `candidate-paragraph_properties.rs:729-770`, source1 `text.rs:6236-6260,6418-6434` and the unchanged source1 PPr modeled-record preparation. This is a source-level correspondence assessment, not a measured runtime or allocation claim.

## Proposed tests and Q1006

The six-row raw-boundary body derives a real complete frame from the ordinary smartTag input, verifies missing paragraph w, actual ilvl/numId raw storage, boundary extras and foreign-ins raw tail before publication. The three absent-w rows require the specific namespace error and exact unchanged sentinel. The matched numPr-local w=urn:local controls preserve all three flag occurrences in order and exercise unchanged, replacement and removal policies, with value and reopen assertions. The real local declaration also makes omission of the original retained-local overlay observable. See `candidate-text-with-tests.rs:54897-55027` and TESTS.diff.

The second body uses a real default-Word parsed ilvl without a previous value, then makes a normal current value assignment. Its actual stored prefix premises distinguish the absent rdocxWord MC token from the bound control. The existing typed leaf writer can introduce that prefix for a missing qualified val while its QName validator does not validate MC token meaning. Thus this is a meaningful prospective discriminator for original-versus-produced checking. The bound case must publish/reopen value2, and the absent case must refuse with exact sentinel atomicity. No Source or synthetic publication is supplied. See `candidate-text-with-tests.rs:55031-55075`, TESTS.diff and source1 `numbering.rs:851-880,885-936`. Actual compilation and qualification must still establish each first frontier before any RED/GREEN credit.

The separate Q1006 consolidation removes the cited repeated scoped predicates and identical note local-name branches. Its before/candidate equations preserve Source/Publication selection and all emitter arguments. Page-border scoped is captured before the same unchanged branch work. No namespace policy, output or new interface is selected by that mechanical delta. See CONSOLIDATION.diff and its exact inverse.

## Limits

No new defect is established in the bounded repair mechanism beyond S1's structural issue. Defects: 0. Nitpicks: 0. Q1003/Q1004 remain separately governed. Original source1 findings and all historical RED/GREEN epochs remain unchanged. No proposal has been applied or compiled by this review. Combined source freeze, actual focused controls, unchanged eight-case/20-view/HTML7 obligations, full implementation microscope, mutation campaign, scoped checks and every final union/Word/schema/hash49/CI/SemVer rider remain due. Current mutants remain HOLD.

Only this canonical report was written. No source, test, plan, progress or status changed. No Cargo, runtime, process inquiry, network action or cleanup occurred. End of this bounded contract pass.
