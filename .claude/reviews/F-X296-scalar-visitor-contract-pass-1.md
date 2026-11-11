# F-X296 scalar visitor source contract review, pass 1

Independent reviewer: cell_picture_review. Proposal author: scope_successor_design_review. Reviewed L only. The review excludes this reviewer's earlier K/R proposal.

**Verdict**: 0 defects, 0 smells, 0 nits in the bounded scalar visitor and conservative reader-reuse contract. This is a source-contract review, not whole F296 approval, implementation review, successful compilation, measured work or runtime qualification.

## Actual reviewed state

Read the complete frozen `/private/tmp/s961-f296-scalar-visitor-closure-1/REPORT.md`, SHA256231738d3af346a7bba89dd7c4b00a3e2001eb1b342dd6cdaa6a5237e2204f9ed, HANDOFF, SOURCE_PINS and actual referenced source. MANIFEST SHA2569e1551427e430caeef5d4796d147537cc4f4022f78660397d9b01550f85df8b1 and all4 members authenticate. All14 non-plan source pins match current files. The one plan pin intentionally predates Root's bounded canonical adoption. Current canonical F296 plan SHA25605e1a5871b1ce53b9b62473b650e5170a42c479557dcc32a8f89c49e09d8700e was read completely. Its operative L statements at24 and34-36 incorporate these facts and remain draft/unclaimed, with Q06 open.

Current Native document source SHA256cc930687f388b6ea815a50a6b886271ebb58f19799549de1781c85af8900a8b3, table source6a0b7f142747c184c3d658c94e7c9506a03383166c9e232afa98f4253f27d81a and OXML text source15e1cac011906adbcdd1be1da022dec85bd0ebac5cdf4d181279dd188d171854 match the packet. OXML table/content-control/revision sources also match their declared pins. No source drift is hidden by the metadata adoption.

No source, plan, fixture or controller was changed. No product import, compiler, test, generator, parser execution, native action, timing or allocation observation ran. Only this private review file was written.

## Defects

None.

## Smells

None.

## Nits

None.

## Correctness and typed-order assessment

The proposal correctly separates actual facade selection from physical-source routing. The scalar at `crates/rdocx/src/document.rs:40281-40339` first clones, selects the real modeled cell, writes the model, scans complete source owners and visits TableCell owners in their original order. Invalid cell selection remains before writer errors. The proposal retains that order and the entire first modeled_main_cell_route at23157, including its two owner rescans and first-needed direct-item read. It does not substitute the plural API.

The typed preorder matches nth_cell_in_control/table/row/take_cell at23362-23482 on the declared recursive domain. Table and row controls are visited at each boundary in original vector order before the row/cell. A cell precedes its nested table/control content. The existing PhysicalCellNode stack at23485-23571 supports that order by collecting forward then pushing children in reverse.

The recursive qualification is necessary and correctly stated. nth filters the complete control vector by each current boundary, whereas the existing peekable traversal can stall on an out-of-order entry. cell_count_in_table/row at23589-23608 also counts controls which an out-of-range boundary prevents nth from reaching. Declining the whole affected body-item view on any nested unsorted/out-of-bounds boundary avoids silently compacting those count holes. Equal boundaries remain valid in original order. Optional qualification or reservation failure returns to the old nth result at the same route point, rather than becoming an empty successful inventory or a new error.

## Reader-effect and private-identity assessment

The proposal's no-typed-dispatch domain is deliberately stronger than a field-free lexical test. modeled_story_event at document.rs17881-17959 dispatches real control/revision/simple-field parsers. The checked paths are OXML content_control.rs2461, revision.rs500 and text.rs12724/11598. Field::parsed advances NEXT_FIELD_SOURCE_ID at text.rs7479 and stores the physical owner identity later exposed by source_owner_id at8264. A parser returning false can already have constructed nested objects. Recording before actual dispatch, not after success or from names alone, preserves this distinction.

The second required dispatch family is present in scan_story_items at document.rs20779-20798. typed_complex_field_candidate_is_admitted at20149-20255 reconstructs the actual fragment and calls CT_P::story_complex_field_sources at text.rs21175, which invokes the real paragraph parser. The proposal captures that call fact as well as modeled-event dispatches in every initial/first-route reader. It retains the entire legacy scan/nth schedule if any such call occurred, without fake ID increments or constructor replay.

The non-dispatch path still has real XML and namespace errors. The proposal preserves the first actual inventories and all their errors, including direct_story_content_items at15446, its section-root filtering at15405 and scan_story_items' unconditional Text/CDATA decoding at20753-20770. story_field_instruction_has_name at text.rs31064 uses parse_field_instruction at31056 with an empty materialized Field vector. It is not an undisclosed Field constructor. Source-operation registries are not arguments to the inspected plain inventory path. The claim is limited to this pinned reached call graph, not a universal scanner-purity assertion.

Zero dispatch on the complete first inventories is a same-input, same-call fact. The actual owned XML is not mutated between later routing queries. It therefore qualifies reuse of those particular inventories without predicting admission on another byte allocation, mode or operation. Controls/revisions can still decline despite being field-free. No claimed combined positive activation for those excluded states follows merely because the typed visitor can represent their model preorder.

## Ordering, errors, namespaces and lifetime

The routing contract preserves the first containing direct item, its required Table/ContentControl kind and the target position among contained physical TableCell owners, matching document.rs23157-23198. A global route-map qualification failure is optional acceleration decline. It cannot move a later defect ahead of a valid target or skip an earlier unrouteable owner. If used, the existing map at23101 is a qualified metadata optimization, not substitute source ownership.

At a matching actual address, the real CT_Tc::paragraphs count remains at its old boundary, OXML table.rs2467. The proposal explicitly avoids eager paragraph enumeration. The selected story_range_paragraph_spans at document.rs13247, source-order restoration, count correspondence, requested paragraph error and final story_range_paragraph_snapshot at32775 remain actual checked reads. Metadata reuse supplies no paragraph content or Source allowance. Complete returned story kind/part/index/fingerprint/path remain required.

The pointer view has a real owner: the same untouched cloned candidate. Its pointers are compared only, never dereferenced or converted into reference authority, and are dropped before mutation or return. No model, Arc, Weak, source receipt, history or policy epoch is retained. The candidate stays alive for selection and the final read. Fallible reservation covers output, stack and child frontier growth, with checked cardinalities and complete old fallback. Actual temporary capacities and selected facade relookup remain counted.

I separately checked the apparent mutable-selection concern. Legacy candidate.document.get_mut access clears its candidate-local opening_clone through DocumentModel::deref_mut at7987. The only same_opening_clone decision in current production source is opened_plain_body_paragraph_facts at35654. The scalar's final story-range source/snapshot path at30973-31054/32775 does not call that batch helper. This does not establish a mandatory returned-value or first-error defect in the proposed same-call immutable pointer selection. It does not license unrelated clone/read authority changes. Implementation review must still inspect the actual generated ownership and final-reader call graph rather than assuming that changing a borrow is always harmless.

## Structure and evidence assessment

The proposed helper is substantive qualification/traversal in the existing document module using its existing PhysicalCellNode. It adds no trait, generic type parameter, public observer, module or source file. It does not manufacture ordinal affiliation or replay allocator IDs. Existing original source readers and selected snapshot remain the policy owners.

The proposed controls distinguish sorted/duplicate versus invalid nested boundaries, early/late owner errors, initial selection versus writer refusal, positive/declining typed admission, simple/complex Fields and real final paragraph correspondence. The four named carrier functions exist at document.rs56499,66872,70084 and70130. Their existence is not execution or proof that all new assertions already exist. A future implementation must demonstrate real dispatch false and typed-view activation on a supported growing subject before any reduced-work credit, alongside retained fallback cases. Merely counting a helper entry is insufficient.

## Remaining debt and stop

The contract supports a bounded qualified mechanism, not unconditional linearity. The first complete route retains three owner scans in total with the initial scan, plus the first direct-item reader. One-cell or declined inputs may gain little or no scan benefit. Revisited/nonmonotone body items, map/typed fallback, clone/writer/final readers and all capacities remain visible work.

Actual implementation, borrow/type correctness, genuine predecessor work sensitivity, complete semantic/refusal/private-identity agreement, F295 budget proof and installed consumer/final hash/schema/native/typing/WASM qualifications remain unperformed. K/R and Q06 were not reviewed or approved. Whole F296 remains draft, and F286's actual failures, omission/mandatory-state/history/calibration/RSS obligations remain unchanged. The review pass ends with this file.
