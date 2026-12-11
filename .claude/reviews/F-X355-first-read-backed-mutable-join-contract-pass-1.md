# F355 first read-backed mutable join contract, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed the sole-plan proposal at .claude/plans/F-X355-design.md:1133 and matching progress appendix at .claude/scratch/F-X355-progress.md:1070, applicable lower source/runtime handovers and the exact ordinary definitions cited below. I supplied earlier adjacent F355 analysis and authored earlier lower reader components. I did not author this new Ruby/Root proposal. This review does not recertify those earlier components or their runtime.

Direct hashes match canonical Native6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87, paragraph0346648860ff22a0f37f6ab830ead67379ac903069a2e4d46af2fa73ea9c4b7a and OPCef62a59206f09973ff89dfce86666042122eaafe360811ee99153a62cee6df47. Their exact records also match SOURCE155-RECONSTRUCTION.json. Retained lower document62bc7139 and tabled7754f32 match the control-cell source handover. Source155 archive custody is recorded in control-cell-run1/HND.md, not independently re-extracted or broadly reauthenticated here.

## Actual route and mutation

Native crates/rdocx/src/document.rs:11718 selects the actual reader-backed whole-item emission, then repeat_source and finish_source. Its earlier cache reuse at11705 bypasses that emission owner. The proposal expressly requires a current-group/matched-addition eligibility decision before reuse, rather than claiming that branch already supplies the new correspondence.

The old mutation path at crates/rdocx/src/document.rs:24037 first searches borrowed slots and only then applies Arc::make_mut to the selected enclosing BodyContent. Top-level tables are excluded. paragraph_mut at42547 returns the leaf wrapper, and crates/rdocx/src/paragraph.rs:1356 performs the proposed alignment edit. No mutable table-cell capability follows from this route. Retiring comparison handles before COW and stamping the successor after mutable loans end is consistent as a proposed invariant. Actual group storage, wrapper adaptation and safe successor transport remain unimplemented prerequisites at .claude/plans/F-X355-design.md:1151.

## Writer, provenance and errors

Retained control-cell-source/fixed/crates/rdocx-oxml/src/document.rs:7538 checks the real Source before locking successful read facts, admits the selected owner, derives body-index inputs, registers Field origins and creates the output lease. Its whole-item writer runs before extraction, explicit lease drop and emitted-source admission. returned_body_owner at5949 includes the actual control owner. The proposal preserves this substantive owner and requires the missing selected-row to nested invocation relation within it. It does not substitute a paragraph writer for the control item or infer invocation identity from bytes.

The fresh-read selection at crates/rdocx/src/document.rs:30120 distinguishes scoped source_document from ordinary from_xml. Hinted and kept reuse precede it. The byte guard at30105 checks an existing producer binding and cannot establish one. Publication at33228 pairs the actual installed package Arc with emitted Source, while crates/oxml-opc/src/package.rs:1181 and1197 retain or replace real part slots. None establishes a later reopened input allocation or every row's Original lineage. Retained lower document.rs:1273 keeps original_range private and requires contiguous same-part Original pieces. The proposal correctly leaves that association inside a future qualified producer handback.

Q573 at .claude/plans/F-X355-design.md:816 retains reached old fallible work and required cleanup before new needed metadata delivery, preceding final live installation or success return. The new proposal does not authorize an earlier metadata return from the item writer, discard old Field/read-map/admission failures or claim universal rollback. Exact private error carry remains open.

## Result

No contradiction was found within this bounded proposal. Matched invocation, fresh input/package pairing, cache-hit disposition, COW successor stamping, ordinary emission, funding and full domain/provider acceptance remain explicit gates. There is no new public callable, carrier or source lease. No Cargo, target, source/shared edit, runtime, helper/controller/process or held-tree work occurred. Only this review was written. The pass ends here.
