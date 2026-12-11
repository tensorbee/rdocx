# F-X395 qualification observer contract, pass 1

Verdict: 0 defects, 0 smells, 0 nitpicks in this bounded test-observer amendment and Q974 test-premise review. This is not a full F395 microscope or approval of a Q974 production mechanism. All three proposed bodies remain UNCOMPILED/UNRUN.

## Scope and identities

Authenticated all14 ordinary members of active395 `F-X395-Q977-Q981-Q974-test-source1-20261125`, manifest `60f2cabdbdf87d6684ba4b7e1699aebb28443d391e42f9ede04c44ec488fb83c`. Read HANDOVER, PROPOSAL, full FORWARD diff, BATCH, config, proof, before/fixed source and actual producer/consumer code. Governing Q981 amendment is canonical360e5116. The immutable fixed snapshots are fixed-engine.rs, fixed-html-lib.rs and fixed-text.rs. Existing production remains unchanged. No source, worker progress or Cargo operation occurred in this pass.

The old Q977 exact whole-label failure and Q978 unrecognized Code/HTML-code-tag failure remain historical unqualified frontiers. Neither receives retrospective cause or success credit. The new observer must earn its actual current outcome.

## Q977, actual source-owned glyph aggregation

The observer at fixed-engine.rs:41345-41383 selects actual TextBox WordSourcePath owners before reading label text. Its original physical owner_children must be [body,1,0], followed by the sole textbox paragraph children[0]. This matches the actual registration path at engine.rs:907-978: the original paragraph path is extended by real projected run and drawing indices, and shape.text_body registers its own paragraph nodes. Source binding at engine.rs:857-904 remaps the nested body nodes. The assertion therefore does not choose a source by matching the desired label or by a receiver paragraph ordinal.

The real painter path is paginator.rs:3810-3846 to render_shape_text:4782-4827 and render_paragraph_lines. Text leaves carry each shaped segment's actual text and source at6064-6085. A single original string need not be one GlyphRun. The revised observer requires at least one selected leaf, exact concatenated literal box-a or box-c, each original scalar start equal the previous end, each extent equal that leaf's Unicode scalar count, and exact final literal scalar extent. The type is compatible: oxml-layout output.rs:112 uses u32 character coordinates. All original shape/parser/raw-body/initial-save, layout, fragment, navigation and ordinary glyph assertions precede it unchanged. Warm/fresh equality and final noMutation still follow it unchanged.

This is a meaningful owner- and interval-qualified assertion, not concatenating all text until a label happens to appear. Wrong body, drawing, textbox paragraph, missing segment, duplicate segment, noncontiguous source range and changed text cannot satisfy it. The fixture is LTR ASCII, so requiring the collected paint order to cover its logical scalar sequence is bounded and does not claim general bidi order. Source registry part identity is inherited from the actual document fixture and only its two textbox owners are selected. The borrowed observation print uses already-collected leaves and source paths, adding no layout, parser or selection call. The prior failure is still not called a split until actual new observations establish that fact.

## Q981, actual HTML and Markdown consumers

The same carrier now names recognized HTMLCode at fixed-html-lib.rs:2217 and requires it on the actual projected child runs in both modes at2289-2297. Explicit U bold=false and inherited x/V bold remain independent premises. This is the approved recognized style, not a new HTML Code feature.

HTML's emit_run_start at emitter.rs:470-498 and css.rs:173-205 implements direct bold/italic/underline/strike/super/subscript tags, without a code-style tag. The full exact HTML expectation at fixed-html-lib.rs:2326-2330 correctly requires unbold U, strong x/V and the two distinct real destinations, without code tags. It preserves the existing hyperlink and noMutation obligations.

Markdown is_code at markdown.rs:966-976 recognizes HTMLCode directly. Marks.overlay at719-734 lets explicit false clear inherited bold. collect_run_segments:1124, collect_field_segments:1170-1205 and collect_paragraph_segments:828-850 carry the actual code/property/link facts. Code cores are converted by code_span before emphasis at1546-1550. push_inline_segment:869-915 then encloses the already-rendered label in the actual destination. Thus backticks belong inside each link label, not around the link syntax or URL. The existing outer_link.or(field_link) precedence stays unchanged.

The new exact Markdown string at fixed-html-lib.rs:2332-2336 is source-supported for this precise fixture: unbold code U, bold code x labels inside separate one/two links, and bold code V between them. Each linked x and the standalone V is rendered in its own segment. Its code core begins and ends with backtick punctuation, with no ambiguous same-segment neighboring letter or crossing emphasis span, so the current delimiter algorithm retains the expected double-star strong delimiters. The general escalation at markdown.rs:1628-1672 still applies to other boundaries. This review does not create a universal delimiter spelling rule. The exact source prediction must now be observed in a normal run, and an actual new lexical frontier must be preserved rather than automatically repinned.

The unchanged subsequent hyperlink counts, empty-link suppression, other modes, physical handles, source/current state, serialization and noMutation remain required. The existing HTMLCode fallback control at lib.rs:1592-1605 independently illustrates Markdown code versus HTML plain text, without replacing this new fixture's own result.

## Q974, genuine carrier properties RED premises

The appended lower test at fixed-text.rs:53683-53806 uses the existing parser helper at39946, real simple Field XML, actual SDT content variants and actual Ins/MoveTo physical_content_paragraph_mut. The helper's real signatures and return types are available. It does not fabricate Source metadata or alter a parser policy. Its one/two Field depths and five physical routes yield20 prospective views across both preserve-field-owner modes.

The actual field must have a parsed source owner, expected scalar, expected nested count and simple_field_source eligibility before carrier properties are changed. That eligibility at text.rs:17948-17962 specifically requires an unchanged parsed Simple Field. Rechecking it after assigning properties to the real carrier distinguishes editing the carrier from changing the Field cache or source. Real materialization, field/leaf shape and explicit child false all precede the property comparison. A failure at any of those premises is unqualified setup, not inherited-formatting RED.

The two leaves separate inherited defaults from explicit false. The comparison expects the original direct paragraph's legacy noninheritance, the original direct SDT Run's existing overlay, and newly expanded revision/SDT Paragraph inheritance. Existing overlay at text.rs:18694-18718 is parent.clone followed by merge_from(child). actual property semantics at run_properties.rs:2325 and2357 preserve explicit Some(false) and child style override. The new test accumulates property differences across all qualified views rather than stopping at the first missing inherited value. Exact model, serialization and physical accepted paths remain stable in every view. It does not count missing or changed leaf shape as a property defect.

The existing content-control parser has the actual paragraph variant construction at content_control.rs:3238-3283, and the existing materialized revision tests supply the same genuine deferred-owner entry. No compile/signature incompatibility was found by this source review. Compilation and all these real parsed shape premises remain pending, including nested Field scalar/child counts. No claimed old20 results or repair mechanism follows from source constructibility.

## Batch and limits

BATCH requires scoped three-crate all-targets CHECK before fresh lower/layout/HTML libraries and positive exact catalogues. Three bodies can then run independently with their individual premise and semantic outcomes preserved. There is no unrelated Q97614, Native, PZQ12, earlier eight controls, oracle, whole suite or baseline replay. Existing source guards and before/fixed inverses bind the test-only delta. Build or discovery failures stop dependents. Product remains frozen through the batch.

This review closes the observer contract for prospective execution. It does not close Q974 inheritance, Q975 HLD, all F395 A1-A9, local mutants, scoped gates, independent full microscope, or final integrated namespace/schema/reader/Native/hash49/CI/SemVer obligations. No runtime result is invented and no fixture expectation is waived. End of this review pass.
