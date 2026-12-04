# F-X387 Source116 protection contract pass 2

**Reviewed**: the 150-line Q2232/Q2234 revision, the 222-line operative Q2233 revision2 and its 9-line final binder, with the earlier header/context contracts and exact Source116 reader and Native source.
**Verdict**: 1 defect, 0 smells, 0 nitpicks. The physical scope acquisition contract remains incomplete. No implementation or acceptance permission follows.

## Basis and independence

This reviewer authored none of the proposed mechanisms. Read AGENTS, CLAUDE, WORKFLOW, microscope and design closure requirements. Confirmed canonical sprint/s96.1 and F-X387 in-progress in CURRENT_SPRINT and BACKLOG, with its approved plan. Existing unrelated modifications were preserved. This report is the only file written. No product source, progress, plan, status, target, executable, controller or process was changed or queried. No Rust, formatter or product runtime ran.

Read the prior independent pass1 report, 10185 bytes SHA2569845cc61161606b30d50f6942699fe28bcb8f022ccd0506ef725e05c3bc82eb5. Its three findings are Q2232, Q2233 and Q2234. Authenticated the Q2232/Q2234 revision HANDOVER27766B63ca8085c147231a6c93bf1253f347bfcc5c21ca61a2aef55c0f5af597250bae and both members of dictionary manifest553f0947cbfc7948ecbc4363cbe30f1e6be1c68de56bce2f413badcad2f865ec.

Read Q2233 final HANDOVER2398Bd03c4039e0a380f4f5165e8ce5b85a489a608ca557908aef4d2e46ee6c64c6d6 first, then the complete operative revision2 HANDOVER39588B3e3d7024f062ec57e097f8e24a4c69fe5bacebd2e7a5e958a4b7d53c800042ce, including its normative scalar amendment. Authenticated both dictionary2 packets076c84e2b17386a1f301bdb217f52ad140ab403033d7f7da19c648fa4a7dd447 and5a40ebfd39d5d380db0882ec1f7a989f2e7d7e2a29238dc2947988868e983da8, and all9 operative INPUT-PINS. The final binder corrects the opening claim that no source was read. It does not change the mechanism.

Authenticated the original mixed dictionary1 and context dictionary2 packets, Native Source116 array32 and lower reader dictionary3. Native is4534113B8a9ef008c030eaca0c00c554a9c130c509154525af3a60f6714a88b190e4109e and lower text is2825901B064e03fcbd2d32dee65de7c8f98015abad21d40a10f6cd68c7a0d09e7ad72ae7. Independently verified frozen properties495761Bc084167af19963299acf64a8c4522f8ba86c987ba03d54d998059ff1900b7179 and frozen lower document1561191Bc501e844f657ee33788639120b78b67fce65f0ccc6f4109d5e0f7999f376b2de against the actual Source116355 hash-string dictionary. These are not the different moving F358 or canonical source trees.

Historical Native17 Root41080/ddfce8 remains15PASS2FAIL0ignored. Its mixed-data and public-space failures are real. Same-form and later tails remain unvisited. No new test outcome or semantic RED is supplied by this audit.

## Defects

### D1, Q-S961-INT-2236, original physical scope has no concrete acquisition and handback

`.claude/scratch/F-X387-Source116-Q2233-context-normal-form2-20261203/HANDOVER.md:77`

The normalizer requires actual normalized inherited namespace bindings and xml:lang/base/space from a closed original part. The proposal says an existing original physical scanner's NsReader/resolver and XML ancestor stack supply a private OriginalFieldPhysicalScope, then binds it at capture_field_occurrence. It does not identify that scanner, an executing callback, a source-selected scope payload or a callable transfer into the occurrence/enrollment. The numeric result tape at HANDOVER.md:18 contains events only, so it does not independently supply this missing ancestor data. Keeping the scope private to Native could be sound, but still requires the actual producer and handoff.

The stated input path does not establish the claimed NsReader seat. In `.claude/scratch/F-X387-Source116-protected-inputs-20261203/comparison.FINAL.rs:5339`, story_document_with_input invokes the lower observed document endpoint after constructing its existing wrapper. In the exact Source116 lower document image `.claude/scratch/F-X387-Q2179-causal-basis-20261202/document.rs:15564`, admission completes before the substantive observer begins at15594. That parser creates a plain Reader at15604. The existing admission implementation at document.rs:9722 also creates a Reader and retains its separate private namespace-depth state. Neither cited path currently returns the proposed physical scope to Native.

The current enrollment at `comparison.FINAL.rs:15202` holds the executed read, physical part, hash and copy mapping. The lower FieldInputReadState at `.claude/scratch/F-X387-Source116-input-reader-basis-20261203/text.FROZEN.rs:2631` holds completed constructors, views and input ownership, without the proposed parent-scope handback. Existing source-root helpers over closed or synthetic fragments cannot establish an original ancestor's inherited xml context merely from a namespace seed. The proposal itself correctly forbids that substitution at HANDOVER.md:77-85.

This leaves a concrete source-readiness gap for a Field under an original part/body/container namespace shadow or inherited xml:lang/base/space. An implementer must either invent another read, use fragment/model defaults or leave required original meaning unavailable. The first two violate the selected contract, and the last cannot qualify genuinely supported healthy source. This is a contract finding, not an executed claim that a specific unimplemented control fails.

Recommendation: select and name the exact existing executing Reader, admission or whole-part ancestor callback that acquires this data. Specify its concrete optional observation and success handback, normalized frame representation, closed/open state, exact original source coordinates and transfer through the same executed read/enrollment into each selected occurrence. Preserve admission-before-observer ordering, old Result priority, failed-prefix work and inactive None behavior. If the lower substantive reader is selected, provide its actual cross-layer payload rather than assuming a Native NsReader exists there. If an existing Native whole-part scanner is selected, name its function, caller, original part identity and actual owner/start association. No new parser or retrospective source scan. Reconcile the current F358 physical-frame provider and actual source applicability separately before implementation.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Prior findings and checked mechanisms

Q2232's corrected lifecycle map is source-supported. It includes eight calls with seven numeric site values, both Empty-Simple routes and actual complete-result stage6. The pre-COW numeric token does not hold FieldSource strongly. Actual publish_complete_complex_result takes and drops its qualification Arc, mutates source at text.FROZEN.rs:20885, moves the completed result and routes, then stages6 at20951. Shared replacement stages7 at23486 after real raw replacement and selected constructor binding. The revised pending/completed and old-held-view laws distinguish Weak disassociation from genuine strong-holder COW, without reacquiring current cache as original source. See Q2232/Q2234 HANDOVER.md:11-33.

Q2234's activation reconciliation preserves canonical F-X387-design.md:34. A parent-only same-form change remains a separately executed characterization, not a newly invented unconditional refusal. The mandatory active-shell negative first earns an actual supported property or descendant publication. The proposed property effect comes from the real compositor success at comparison.FINAL.rs:44748, together with the actually appended policy at44548. Diagnostics, source inequality and EditedModeledOriginalOpaque records alone do not activate it. The latter branch also occurs in the scalar replacement at50176. Scope-local policy suffixes after existing owner remapping and checked descendant summaries avoid forwarding another scope's local policy indices. No further activation defect was established in this revised mechanism.

Q2233's earlier abstract alignment seam now has a concrete finite mechanism. The tape comes from actual accepted reader/typed-slot events. The normal form retains strict opaque barriers, empty owner events and multiplicity, while allowing only source-qualified transparent scalar lanes and complete known-context coalescing. Unknown attributes and property residues cannot be deduplicated by equal values. Actual property effects discharge only their correlated original-opaque policy. Both-Complex and ordinary whole-Field emission check directly before their actual success boundary, rather than relying on ordinary witness growth or an unexecuted tracked-result sink. Paired-host Q2179 remains an explicit required and unfinished route. See operative Q2233 HANDOVER.md:115-148.

The normative scalar amendment at HANDOVER.md:153-222 closes the initially questioned scalar-only route without imposing false cross-input attribute equality. Its exact source trace is real: publish_run_source at comparison.FINAL.rs:44000 passes separate shell/content/property sources, preserve_run_source at33063 retains the original run shell and restores selected actual content children, and source_text_fragment at33022 performs its real boundary xml:space insertion. The proposal records source/slot/scalar/output choices at those successful operations and joins them to terminal action publication. Preparatory50035, projected no-op and Retain alone do not create changed effects. Partial cuts retain complete source coverage and do not retire an unrelated parent, raw child or property residue. Whole-Field conversion has no invented scalar source-choice rows, preserving the observed public-space refusal requirement.

The old residual helper is not a substitute for the new text-opening observation: properties.FINAL.rs:5041 treats valid xml:space as alternate-modeled and omits it from strict residual attributes. The proposed tape expressly retains that actual opening data. Namespace/value rules distinguish ordinary attributes, default-dependent xsi:type, existing MC token behavior, opaque values and Unknown versus established unbound. Their interpretation contract is concrete, but D1 prevents claiming their original ancestor data is callable yet.

No separate outer-shell defect is established merely because ResultRoot has an empty physical opening. Existing clean_simple_complex_source at comparison.FINAL.rs:45652-45728 rejects unconsumed Simple-root attributes, and result_source_budget at28628-28680 keeps full outside lexical slices around claimed child holes. The actual earlier parent negative passed. These strict existing source and global proofs remain required by the proposal. They are not replaced by scalar action tokens.

## Applicability and remaining evidence

This is a contract assessment on exact Source116. Canonical adoption of additive Rust descriptors and work fields, exact API/HLD/SemVer treatment, actual implementation and meaningful controls, independent applied review, scoped LOCAL/provider qualification and all named final gates remain pending. A sound contract is not executed acceptance.

Prospective lower text.rs observation edits overlap the active F358 namespace implementation on a different source epoch. Root confirmed that only F358 currently owns product source. Before granting another lower writer, reconcile the concrete current parser/provider signatures and source applicability, then sequence exclusive file ownership and required integration. This scheduling constraint is not an additional contract defect and does not justify borrowing moving F358 code as current Source116 proof.

The pass ends with this report. D1 requires separate normal remediation and a genuinely independent successor assessment. No source grant or product outcome follows.
