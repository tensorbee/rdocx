# F-X374 reader boundaries contract pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent affected assessment of the different author's Q1569 amendment. I authored the earlier resource direction and original F374 work, so this pass does not independently approve those unchanged mechanisms. It assesses the new outer-reader ownership/caller classification and two-file extension only. No source, scratch proposal, progress or canonical plan was changed. No Cargo, runtime or target action occurred. Only this report is written.

Authenticated all6 members underced25831d6667db0e4275a2984a05dcaa4c4841b7c9b563af001f4526ad54a25 and handover1251150398e9aa559acd95be336824b22ecef9b26902a12ef71d8c13d1dc5b60. All12 consulted file pins and7333 current worker inputs match. Verified all116 inventory rows against their actual source lines across11 files. They are textual admitted-source references, not116 complete runtime owners or a complete caller graph.

## D1 the shared scoped paragraph reader is selected before its true outer fallible callers

`.claude/scratch/F-X374-Q1569-reader-boundaries-proposal1-20261130/BOUNDARY-AMENDMENT.md:48`

`crates/rdocx-oxml/src/document.rs:8297`, in the pinned F374 worker.

`crates/rdocx-oxml/src/document.rs:8537`, in the pinned F374 worker.

`crates/rdocx-oxml/src/document.rs:8756`, in the pinned F374 worker.

The inventory row selects private parse_source_paragraph_with_properties at8825-8860 for complete paragraph/properties/maps settlement before successful handoff. That helper owns a local AdmittedWordSource at8835, returns only CT_P and commits the paragraph owner before returning. Three actual production callers continue old fallible work after that helper succeeds:

- source_paragraph calls it at8305, then performs ordered_normalization_children and register_original_fields at8316 onward before publishing ordinary/read facts.
- template_replaceable_texts calls it at8546, then returned_block_inputs, normalization, Field registration and the actual template text reader at8554 onward.
- format_paragraph calls the thin parse_source_paragraph adapter at8756, then actual prepared replacement, normalization/Field registration, final_word_source, generated admission and close_source_namespaces before its outer Result returns.

A pending bounded RAW failure settled inside the shared helper can therefore preempt one of those later reached old errors. Merely postponing settlement without an explicit live receipt handoff also fails, because the helper's local admitted owner otherwise disappears on return. These consumers are not closed by the116-row admitted-reference inventory: their later calls do not themselves contain an admitted-source substring. The proposal's general no-inner-settlement rule at21 does not specify the required ownership transfer here, and its row48 affirmatively names the earlier boundary.

The template-row row at47 correctly includes old work after checked-table parsing. Apply the same full-call-chain reasoning to every real scoped paragraph consumer. Specify which true outer Result owns the receipt and all-outcome debit, how borrowed private readers return or share that live ownership without early settlement, and where success-only publications wait. Preserve direct standalone reader settlement where it is actually outermost. Do not infer a concrete new implementation inside this audit, add a global/Drop workaround or weaken old-error priority.

Add fixed later-error partners on the real affected outer callers, establishing the original old cause independently before combining a genuinely pending RAW refusal. Existing provider later-part errors remain necessary but do not cover these distinct postparse failures. This is a material callable-closure defect in the proposal, not an observed applied product failure. No amendment source is applied.

## Supported parts and limits

The two additional provider files are genuine owners. `footnotes.rs:98` performs ordinary admission and the borrowed parser continues through all notes before owned success at196. `header_footer.rs:246` performs ordinary admission before the full watermark/root/paragraph/unknown-child loop and owned return at339. Their complete part Results can substantively own settlement without another parser, public API or new file. The proposed borrowed note reader correctly must not settle its parent's receipt early.

The proposed settle_raw generic has actual document and footnote result instantiations. Old Err first, sticky refusal distinct from unavailable proof, no locks across recursive parsing, all-outcome scoped debit and preservation of old-unbounded roles remain coherent selected requirements. Checked complete P/R/Tc/Tbl retention versus consumed/unbound and metrics-only roles is explicit. No additional defect is established in those unchanged requirements or the two-file extension.

The proposed ten-file shipping union,116-reference inventory,12 consulted pins and prospective provider controls do not establish complete outer-caller closure. Revise D1 before adoption/application. Actual resource accounting, complete initializer/Result migration, source/runtime controls, omissions/restoration, F387 union, HLD, working review, LOCAL and final riders remain pending. Existing compiler-fix2 typing evidence is unchanged and supplies no semantic GREEN for this amendment.

Defects: 1. Smells: 0. Nitpicks: 0. END.
