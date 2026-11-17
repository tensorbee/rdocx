# F-X386, full design contract, pass 2

**Reviewed**: Complete sole draft,72991bytes, SHA256 `c9f0bc200b0286bba54ad4deee2bb3257e4010bfbcc2d15c9ac4a8a32414af18`, latest progress, actual pass1, Q183/Q184/Q189 rulings, applicable HLD and workflow contracts, current Native/lower producer and resolver code, and public consumers. This is an actual nonauthor contract assessment, not an implementation microscope, plan approval or execution grant.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Read the repository guidance, generated design/microscope/risk adapters and canonical commands, and the complete A1 to A12 contract. Root granted an exclusive report-only lease for this file after the read-only verdict. No other canonical file changed. F386 remains draft, pending and unclaimed. No product implementation was supplied or executed.

## Defects

0 defects. Pass1 D1 and D2 are closed in this revised contract.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q183, separate current supported and original opaque authority

The new contract at `.claude/plans/F-X386-design.md:119` makes property_source an edited-presence/supported-slot authority, not wholesale edited raw property ownership. Its bounded compositor at :133 keeps original raw rPr as the patch/root/opaque base, applies the edited supported projection and preserves original prior independently. Both-present mixed opaque changes have a required compatible success, literal current/prior/destination values and old diagnostics. Only actual absence or empty-shape contradictions justify the named new refusal. This closes the earlier conflicting authority instructions.

Checked the actual patcher at `crates/rdocx/src/comparison.rs:13206`, original-baseline serialization in publish_run_source at :20563, raw root restoration at :14177 and separate prior restoration at :13300. The existing publisher supplies complete original property serialization, while modeled_run_properties at :22165 is the separate comparison projection. The plan does not silently substitute a stripped modeled baseline or edited opaque shell for the original source. It also requires original unsupported projection before BOTH paired inserted publications at :23811/:23849, before projected equality and wrapping.

Read the current equal-content publisher, both inserted publications, granular source routes, direct preservation call and unchanged source-role call sites. The complete caller table at plan :164 and signature family at :52 retain selection and destination arguments. Granular cloned runs use the actual left/right physical sources rather than cloned addresses. Virtual Field comparison remains separate. Additional right-source cloning/admission is limited to the real non-ignored modeled delta where it is newly needed. No-op, ignore, original text and prior authority remain distinct.

A4/A11 and C3/C13 require pending current and original prior, both resolved/reopened destinations, namespace dependencies, diagnostic observations, source-less refusal and compatible mixed positives. This is an implementable contract, not evidence that the future compositor already passes.

## Q184, complete selected-consumer disposition

Read both RenderState constructors at `crates/rdocx/src/revision.rs:608` and :1076, ordinary selected revision rendering at :2630, property-owner selection/rejection at :2578/:2871, retained-owner processing, contextual markers, numbering and descendant validation. The new operation-local map has explicit initialization and discarded-owner handling. Its owner keys stay local to that render operation.

Plan :183 retains original prior, descendant, leaf-transport, namespace and retained-child error work before new selected validation. Wrong-kind owned attributes are validated only when their revision is selected. Legacy, foreign/unknown-version and unselected behavior remains explicit.

The direct numbering path at source :2963 consumes selected markers itself. Its descendant helper at :3278 does not validate the marker's own opening. Plan :198 now calls the selected helper on EVERY original selected marker after existing retained output and before BOTH successful numbering returns. It retains source input order separately for new checks without replacing the old work/error ordering. Both ins/Reject and del/Accept are covered. A9/A10/C11 include empty/nonempty retained results, selected malformed-owned, unselected/plain/foreign positives and an old retained-child failure. This closes pass1 D2 rather than treating child-only validation as sufficient.

## Q189, coherent persisted three-state representation

The grammar at plan :31 has exactly one expanded attribute, `{urn:rdocx:comparison:run-property-provenance:1}state`, and exactly prior-absent/current-absent/current-self-closing. The former absence local name is opaque, not an active alias. Both and old value aliases are not admitted state values. Prefix spelling grants no authority. Missing, foreign and unknown-version attributes preserve legacy handling. Valid owned imports declare meaning without an authenticity claim.

The mutually exclusive producer proof at :35/:123 is consistent with the actual lower reader. `crates/rdocx-oxml/src/text.rs:9301` ignores a direct Empty rPr as properties, while a Start rPr uses the Properties action at :9312. Modeled Option presence therefore cannot recover physical absence versus self-closing presence. A real source-correlated None-to-Some delta cannot also have an absent/self-closing current None destination. Both models None do not manufacture a property-change revision. Paired empty Some(default) remains distinct, including F291's scalar control at current comparison.rs:32973.

The current-self-closing state carries information otherwise lost when a pending change forces a paired owner. The resolver action at plan :192 runs after original inner rendering/errors, retains root QName/attributes/bindings and permits only ordinary separator whitespace after selected removal. It emits an actual Empty element, rather than absence or paired empty. Meaningful child/comment/PI/CDATA or retained revision conflicts refuse without loss. Unmarked paired roots retain paired behavior. The accepted-owner map stores only the two current actions and does not become persistent provenance.

The prior shape has an independent existing raw route. preserve_prior_property_sources at comparison.rs:13300 copies the actual original prior shell. Rejection renders that prior at revision.rs:2905. append_children_to_element at :3694 returns the element unchanged when retained bytes are empty. This supports preserving raw self-closing or paired prior form without inventing another state. The actual historical R-empty outcome corroborates its bounded full-Reject path. The plan explicitly retains paired-prior and partial/retained-output tests as new evidence, not inferred passes.

Immediate paired inserted publications also have explicit absent, Empty and paired shape rules at plan :160. They cannot use a pending state to evade actual inserted-owner shape. Original opaque/root obligations remain the same authority split as Q183. Changed separator whitespace has a declared source-composite policy rather than an unsupported promise to copy all edited lexical whitespace. Untouched source still retains its byte contract.

## Full acceptance, consumers and remaining qualification

The whole A1 to A12 set and literal12-row lifecycle matrix at plan :287 were reviewed, including the separate P/E-P inputs sharing one matrix row. Each admitted new row first qualifies literal raw/model input, inspects actual pending revision kind/count/state, saves and REOPENS THE PENDING redline, resolves both actions independently, saves/reopens each destination and repeats comparison against literal policy-projected values. Actual story_revisions emptiness remains separate from an empty diagnostic result. Paired/whitespace-empty controls, root-attribute/namespace cases, conflicts, selectors and old-error controls remain required.

Native compare/compare_with_options, all/author/date/id resolution and actual story_revisions retain their concrete signatures and defaults. Python compare stages a candidate through the existing authority boundary at `crates/rdocx-py/src/document.rs:15256`. Its actual revisions tuple getter at :17312 delegates to Native story_revisions. Counted resolution and held-state behavior remain required through installed public calls. CLI compare and revision list/accept/reject retain separate actual revision counts, selectors and output packages. Existing WASM/load/save and affected accepted-view consumers have an explicit preservation/final-rider disposition, without an invented API.

The tests distinguish scalar identity, direct/related/cell/control physical owners, both changed insertion sites, cloned source roles, zero/one/multiple revisions, selected/unselected changes, malformed owned values and placement, legacy compatibility, unknown raw payload and namespace aliases. Genuine compiled sensitivities are required for the plausible wrong rules. Source-only controls or the implementation's own package postcondition cannot replace literal public lifecycle expectations.

F291 is an integrated completed LOCAL provider. The possible F386-to-F387 LOCAL edge at plan :231 is proposed only. Its actual local public compare/resolution/source/selector gate, clean implementation microscope, scoped evidence and integrated ancestor must exist before any future formal provider completion or consumer start. Reviewed status, historical probes or this clean contract report cannot supply those facts. Word, installed/schema/resource and final union debt remain attached even if a later legitimate LOCAL prefix is adopted.

No change to comparison defaults, lower IgnoreEmptyProperties, global None/empty equality, revision kind/count/selection, public model fields, source quotas or numeric budgets is authorized. Resource work and actual changed envelope bytes retain checked charging. The HLD work list, risk routing, immutable49 prohibition, seven samples, installed Python3.9/3.12/CLI/typing, applicable schema/WASM/archive/publication, F286 actual final-source resource/timing and full sprint gates remain explicit.

## Compatibility and actual Word gate

The output extension is an intentional serialized compatibility change with SemVer/F321 review, despite no public getter. The retained official ECMA Part3 text at `.claude/scratch/S96.1-restart-20261116-1/F386-mce-primary1/ECMA-376-Part3.txt:356` and :371 supports local MCE attributes/declared Ignorable prefixes. It does not establish Word retention. Unknown-attribute removal remains allowed by the cited processing clauses. The draft claims neither PreserveAttributes nor Ignorable as an actual native result.

A12 requires actual Word16.115 pending-redline open/save retention of ALL three states, followed by Native/installed resolution and actual repeat emptiness. This is mandatory and UNOBSERVED. Marker loss fails the gate and requires a separately reviewed decision, rather than a metadata waiver, equality change or hidden runtime fallback. Design closure is not application compatibility acceptance.

## Independent source applicability and audit limits

Independently rehashed all358 current compiler-input rows from Root's F386-SOURCE2-CANONICAL-PRODUCT-APPLICABILITY1.json:99321030bytes, zero hash/size differences. Compared the actual historical Native after removing ONLY the recorded279-line diagnostic insertion. The inverse recovers the entire current1382423byte comparison.rs exactly, SHA256 `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`. Current revision.rs remains `7e1d4c0f86426f0f354bdbaf3664fa16905c4153d33a0f6d46d517208b9e731b`. This corroborates whole-product source applicability and the357other-input correspondence.

Historical Source2 six initial comparisons, twelve resolution branches and211 raw rows retain their existing actual evidence review9a350056 and source limits. Their mismatches already exist after resolution and persist after reopen. They are not newly executed current RED, repaired results or future target/executable authority. This pass did not reexecute that collection or reauthenticate its large binary/archive union. The retired target was not read.

No plan/status/progress/HLD/source/Git/HOME/Target mutation, candidate or project function/import/AST execution, Cargo/compiler/policy/control, process probe, network, Word operation or cleanup occurred. Only the leased review report was written. All future typing, actual branches, fixed-source gates, new malformed/shape/resource controls and native retention remain unexecuted. Review ends and the exclusive report-only lease returns to INT.
