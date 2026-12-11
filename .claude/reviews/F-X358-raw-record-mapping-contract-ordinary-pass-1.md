# F-X358 raw-record mapping contract, ordinary pass 1

Independent review of ruby_cow_review's RAW-RECORD-MAPPING-PROPOSAL.md, 43 lines. Verdict: 0 defects, 0 smells, 0 nitpicks. The proposal is ready for a narrowly targeted READ-ONLY ingress/role trace, not yet ready for product-source selection. Its two explicit unresolved mechanisms are genuine prerequisites rather than fabricated completed transport.

Root supplied fresh report preflight355541. I did not author this proposal. My earlier F358 publication/mechanism notes are excluded and are not attested by this review. The source below is inspected for factual correspondence only, not a retrospective independent approval of my prior implementation. No compiler/test/parser/candidate execution, old helper/controller, process probe, Git/remote operation or remediation occurred. Only this review report is written.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Three actual producers and the available map

The proposal correctly separates RootAttributePlan semantic reconstruction from retained binding synthesis and lexical local-declaration capture. Current private `crates/rdocx-oxml/src/text.rs:804` decodes/normalizes attributes, resolves expanded names and rejects duplicate expanded names before storing owned values. write_record at `:878` regenerates a root-attribute record through FieldXmlStart and escaping. This is not byte-slice transport of the original root. The actual emission-aware emit_in branch takes new_source_record_output and discards its returned map at `:866`. The ordinary capture wrapper supplies None at `:907`. These are direct inspected source paths, not inferred runtime loss. See proposal `:9-11`.

The two other current run producers are distinct. The retained-binding branch at `text.rs:10804` reconstructs names/resolved values into a synthetic root record. The local-binding branch at `:10817` selects actual root declarations, copies their lexical attribute value representation and constructs its own record, with the additional local-binding flag. Neither complete record is the original run root. Proposal `:21-23` preserves separate flags/order/slots and distinguishes exactly transported lexical chunks from generated syntax and decoded reconstruction. A single guessed root map would not establish any of those transformations.

Current WordSourceMap::with_word_range requires a length-matching transport range at lower `document.rs:1189`. TemplateWordCapture::raw_range and returned_raw_map resolve actual registered borrowed/returned allocation ranges at `text.rs:3200` and `:3184`. They cannot discover origins by finding equal attribute values. Proposal `:13` and `:25` preserve that distinction and do not repurpose Text events for attributes.

The mapped retained-root routine really is available and different. `text.rs:30719` accepts an actual map, validates raw length, emits retained slices using their sliced word_only maps, and emits inserted/escaped pieces as generated. It can return the actual completion map. Proposal `:35` correctly limits reuse to retained fragment completion and does not pretend this semantic reconstruction routine is RootAttributePlan's missing transform map. No new parser admission or authority follows from that reuse direction.

## Emission context and work are not closed

FieldXmlEmission::new_source_record_output at `text.rs:6005` uses the existing normalized ledger and capture, marks new_source_record and creates a real output buffer. NormalizedWordOutput::write at `:3768` separately checks local/aggregate bounds, generation/retained/prepaid status, mapped transport and actual borrowed/returned raw capture before extending its map and bytes. Returning the produced map is therefore an existing concrete mechanism. It is not permission to create a new ledger or make arbitrary reconstructed bytes retained input. Proposal `:20`, `:25` and `:29` state this correctly.

However the actual checked reader has no demonstrated emission-context ingress yet. WordFieldInput at lower `document.rs:3202` contains initial-delivery/map/registry, and its cursor at `:3349` propagates those facts. ScopedWordOperation::source_document at `:7653` owns field_work but currently invokes CT_Document::from_xml_admitted_with_properties using ScopedDocumentInput containing registry, delivery/publication and returned-read collector at `:7672`, not a threaded record emitter. The existence of field_work on an ancestor does not prove its allowance, borrowing lifetime or parser-error timing supports these new writes. Proposal `:31` explicitly requires that trace and a stop if the existing context cannot lawfully supply it.

The next factual trace must identify the actual whole-document and relevant selected item/note/comment/inline reader ingress, the already selected work/capture object, which prior source/model inputs funded it, how the context reaches the three record producers, and its lifetime through successful/failed typed parsing and fallback. It must cover fieldless as well as Field-containing inputs. It must preserve first property/namespace/parse errors and avoid a second normalization. Do not infer either support or impossibility merely because the current cursor lacks a field, and do not assume attaching a cloned emitter handle funds it. This exact private adaptation is not specified as ready code by this proposal.

## Downstream normalized record without a Word span

The second unresolved disposition is also concrete. template_read_source_output at `text.rs:4468` registers actual returned raw allocation maps using word_only. returned_raw_map later slices that actual map, and NormalizedWordOutput::write combines it with the current output using with_retained_word_source at `:3831`. The latter, lower `document.rs:1225`, forwards only word pieces/events from the supplied record map. A map whose rebuilt bytes have no word span is not automatically promoted to one. This supports the proposal's prohibition on treating a generated record as Original, but does not by itself prove every caller has the right role or charge.

Actual source_model_document_from_read at lower `document.rs:6915` resolves returned_block_inputs and passes its Text/raw/Field handbacks into that lease before the substantive writer. The missing trace must follow an actual successfully normalized attribute record through run-extra fact collection, returned-run resolution, word_only insertion, root-record replay/attribute application, later current-state clone and final output. Determine exactly which generated and transported chunks are charged at each real producer and what authority the final map carries. Confirm that a generated-only record can remain observable with the current work policy, or report the precise private role/cost blocker. Equal bytes, a preserved record pointer, a current clone, model baseline or nonempty map length cannot grant source credit.

Proposal `:33` makes that obligation explicit and does not choose a new origin/allowance or silently omit the facts to pass. Its no-Word-input record disposition must be closed by the concrete trace before source selection. No runtime success/refusal, double-charge outcome or numeric allowance sufficiency is established by this review.

## Bounded readiness and preservation

The proposed four existing lower files and concrete private bytes/map/facts transport are a plausible boundary, subject to the actual callers above. The discriminators at proposal `:41` cover the meaningful producer differences: changed encoded length under normalization/escaping, lexical versus resolved declarations, QName-valued attributes, local shadows/aliases, zero/one/many slots, fallback, wrong correspondence and actual current copy. They require ordinary byte continuity together with checked read/return/copy/write and earlier-error/sticky/work evidence. No pass or kill is claimed.

Selection conclusion: request the exact additional read-only ingress and downstream generated-record role/cost trace. Do not resume the four-file implementation solely on this proposal or this zero-finding review. The unresolved stops are candid scope boundaries, not defects to manufacture or waive. After factual closure, INT must explicitly select the private source adaptation and applicable evidence. Q370/B3/B4 and paired Field/clone/display/lock/projector obligations remain open.

Direct hashing authenticates all 20 sealed lower-stop manifest members, manifest SHA-256 `693255146914b2837c640d01755a685413e351c2b3b828da914540d3d2daca2d`. All four current lower files match that packet's unchanged BEFORE/PREPARED hashes. Reviewed proposal SHA-256 is `4524d09b900b3613c50858ec5b23bd112a5588aae9da7cd3ef01837b11e51511`. No source, proposal, plan or packet changed. This review ends with the report.
