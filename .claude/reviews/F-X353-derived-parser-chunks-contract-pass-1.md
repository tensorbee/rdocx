# F353 derived-parser chunks supporting contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: coherent bounded direction with concrete pre-source blockers. The contract does not establish a working chunk parser, adopt a core API/scope change, prove derived-copy success or authorize implementation. I authored earlier independent supporting reviews, not this proposal.

## Authentication

Read HANDOVER first, full CONTRACT/PINS, applicable sole-plan/progress and actual lower/core source. The output was absent and Git-untracked. Manifest `a879b784738ce9642c4e8b55cc11dc828c6f85bd95bf073c49f002161b9dad37` authenticates all three members. All 19 pins match actual hashes and lengths, including canonical lower text77b779b1/document3863ab1f, core raw_xmle603414b and the preserved supporting packets.

Let P mean `.claude/scratch/F-X353-derived-parser-chunks-contract-20261121/CONTRACT.md`.

## Actual current versus summary

P:13 correctly distinguishes the admission helper's actual current term from ParsedFieldSummary. The latter contains affine work/maxima and adds child/ordered terms. admit_initial_field_capture separately computes current through legacy_field_work_bytes before forming its checked source-work result and final summary (`crates/rdocx-oxml/src/text.rs:4929`, `:4996`). Returning that already computed value beside the completed summary can avoid reversing an affine formula or guessing from raw length.

The stated equality with a newly parsed model has a concrete arithmetic basis. InstructionSyntax stores work from the same base/argument/switch functions, then adds actual cache length. Materialization preserves those strings/operands. Field::parsed installs the same cache/metadata with no legacy author, and normalization_input_work uses the corresponding legacy additions (`crates/rdocx-oxml/src/text.rs:31375`, `:31504`, `:7534`, `:6993`). This supports the proposed same-state current value, not arbitrary edited Field state. P:21 retains complete checked admission/child/maxima evaluation before either return. No successful current is returned early on a later summary failure.

Construct/MeasureDerived and DerivedFieldMeasure are explicitly proposed private types, not fictitious existing callables. Their Result<Option<...>> retains canonical None versus success and does not turn unsupported image evidence into zero work (P:25 through P:57). Exact initial inherited scope remains the envelope argument, while actual root declarations still govern parser metadata. No new work formula or input activation is supplied by the finite number.

## Pieces, copies and parser completion

WordXmlInput is a real Clone/Copy Read/BufRead input over slices/pieces. It currently lacks the proposed checked bounded-window method (`crates/rdocx-oxml/src/document.rs:1305`). P:62 through P:70 retain actual Source/replacement-owner lifetimes and checked logical geometry, and require cross-chunk lexical probes rather than probing each chunk independently. Such geometry does not qualify an owner.

Simple ownership and branch semantics remain on the same parser. Ordered and conservative possible-nested branches genuinely parse a synthetic paragraph and retain child semantics before admission; they cannot be replaced by arithmetic metadata (`crates/rdocx-oxml/src/text.rs:11788`, `:11859`, `:12785`). Filling the existing synthetic paragraph Vec directly from a window avoids a preliminary result coalescing Vec, but does not remove the real subtree/parser allocations. P:77 through P:87 preserve these distinctions and ordinary mapped registration order. Metric mode may omit the root FieldSource/model materialization only after the relevant real None/errors/admission checks. It does not mint facts, a Read row or publication membership.

For Complex, the actual stack computes admission/metadata before assembling the root source, but actual completion validity and later grouping/transfer work still exist (`crates/rdocx-oxml/src/text.rs:15543`, `:15574`, `:15694`, `:15734`). P:93 through P:103 explicitly require complete extent/form/source coverage and one isolated valid root, prohibit first-End early return, and retain later checked summary/postcondition proof. Shared-run, nested, annotation/control/revision/hyperlink/opaque transfer cases are not silently claimed equivalent. Mandatory isolated positives cannot simply be discarded as Unknown. The proposed metric hook therefore remains conditional on substantive shared factoring and postcondition proof.

## Concrete core blocker

The core obstacle is real: capture_element and capture_element_in currently require Reader<&[u8]>. The same loop is also used by mapped capture (`crates/oxml-core/src/raw_xml.rs:12`, `:21`, `:206`). A split instruction can span actual chunks within one run. Pre-coalescing that run is not generally a smaller substitute, since an isolated single-run Complex may occupy the entire Field. P:107 discloses that extra full-derived buffer rather than hiding it as an adapter.

The prospective generic plain-capture signature has two named intended consumers, while candidly noting the chunk instantiation does not yet exist (P:117 through P:125). Changing this existing public function and adding the existing core file is a scope/API decision, not automatically authorized by a two-lower-file design. Existing caller inference, function pointers, raw-XML/API compatibility and SemVer remain due.

Mapped capture's actual proof depends on the remaining slice pointer/length, logical position, initial event and BOM displacement (`crates/oxml-core/src/raw_xml.rs:49`, `:59`). P:127 preserves it and leaves the exact shared generic-loop/slice-specialized mechanism unclosed. It permits neither numeric/equal-byte substitution nor a duplicate capture loop, one-implementer trait or core dependency on WordXmlInput. Capture writes actual Events, including matching-End/GeneralRef/EOF behavior, so raw concatenation is not an equivalent general replacement (P:129).

## Readiness limits

P:135 counts real recipe, descriptor, event/run/result/subtree, text/property/metadata/child allocations and drop work. Omitting aggregate root materialization is not a zero-copy, constant-cost or budget-fit claim. P:137 retains canonical None/Err timing and Pending new allocation failures. Its metrics path does not fabricate an empty-source Field or confer G4 authority.

Actual prepared-chunk versus constructed-current comparisons, all Simple branches, isolated Complex single/multi-run postconditions, slice/chunk capture behavior and failure-order controls remain future evidence (P:139). The exact core signature, mapped-proof sharing and isolated postcondition stops are explicit at P:141. Scalar locking, complete images/facts, Native binding, G3/G4/resource feasibility, F333/F362 and all LOCAL/scoped/HLD/microscope/full/final gates remain open. These disclosed gaps are not additional demonstrated defects. No source modification or execution occurred in this review.
