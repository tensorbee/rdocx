# F-X387 retained-input enrollment contract pass1

Independent complete mechanism3 changed-contract review. Verdict:2 defects,0 smells,0 nitpicks. No mechanism adoption, source fix or execution was performed. Both findings concern the prospective contract, not a claim that unimplemented code already failed.

## Identity, independence and scope

Authenticated all five COMPLETE-MANIFEST3 members in F-X387-Source41-whole-input-bridge-direction1-20261201. Manifest SHAadb7000b45f1a2d407981bea516c04ddfd65368a405a85706dd0e4da4659c558. Read COMPLETE-MECHANISM3 in full,29545B/ca2b78e9d8c1d4b2d866293b76ccb67dd06ed3598bcd6127fd18f93167c386b1, the complete caller census, exact31-unit work schema, identity and handover. Their earlier sealed alternatives remain historical where mechanism3 explicitly supersedes them.

Source41 is3701255B/43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3. Progress is236829B/9679ecf6a4ddabd50eaa94b7bf325b6e3068444b6302a3601261e6ac8138d35a. All355 current source inputs match the frozen source map. Lower citations below use the matched worker crates/rdocx-oxml/src images. Upper citations use the immutable Source41 AFTER-comparison.rs. No moving F405 source is treated as an implemented bridge.

The input contract reviewed is the immutable702708B/0da0245e prefix. During this pass Root adopted the separately reviewed Q1724 metadata contract into current794414B/c68988808e83cea1f133c5b9374c801e90aac3c92d9c80e104817b852ee391ef. Authenticated that the entire saved CANONICAL-BEFORE-Q1724.md0da prefix is exact. This does not adopt mechanism3 or change Source41, and does not require replaying the unrelated metadata review here.

I authored no f407 retained-input enrollment mechanism or F387 product. My earlier NORMAL getter/result-view investigations were different, unselected avenues. This review independently assesses f407's complete retained-INPUT chain, not those proposals. It does not independently re-review my Q1724 prose. The prior genuine Source39 causal report establishes producer=None in the selected control-owned creator and strict proof refusal. That remains the repair trigger, not proof this proposed mechanism works.

## Defects

### D1. The selected Weak pairing point crosses an existing exclusive-access barrier

The five direct pairing sites in COMPLETE-MECHANISM3.md:184 include the complex binding at text.rs20543. record_input_field is specified to retain Weak<FieldSource> at COMPLETE-MECHANISM3.md:178. COMPLETE-CENSUS3.json's raw_pairing.direct_Field_pairing_sites repeats that exact point, while its mutation census covers Arc::make_mut only.

Immediately after that binding, existing crates/rdocx-oxml/src/text.rs:20557 evaluates Arc::get_mut(&mut parsed.source).expect("newly constructed Field source"). This is an operand of the if-let tuple, so it is evaluated even when publication_local_start or publication_sources is None. It is not protected by those earlier tuple elements. A live Weak prevents Arc::get_mut from yielding exclusive access, even with one strong Arc. This is the documented distinction from Arc::make_mut. See the official [Arc::get_mut contract](https://doc.rust-lang.org/std/sync/struct.Arc.html#method.get_mut).

Thus inserting the selected Weak association at the named post-binding point can turn a successful old complex constructor into a panic before its old normalization/registry Results. The proposed later complex refresh after19591 does not undo an earlier panic. The existing seven make_mut-site census does not close this get_mut barrier. The broad instruction to preserve old Results does not specify a safe exact handoff past it.

There is a related borrow boundary at the selected grouped binding: the binding assignment text.rs:22136 is still inside the Arc::make_mut source borrow begun at text.rs:22124. publication_owned and field_owner_id remain used through text.rs:22151. The prospective record_input_field(&Field) call must be pinned after that mutable-source borrow ends, not merely after the binding assignment. Otherwise the claimed direct insertion is not a borrow-valid implementation point. This belongs to the same incomplete Weak-insertion timing contract, not another independent finding.

Close the exact pairing boundary after the existing exclusive access and relevant source bookkeeping, without replacing get_mut by make_mut, forcing an extra COW, skipping old publication facts or replaying a constructor. Preserve the intended final actual source allocation/slot association and count its real Weak work. Add a directed ordinary complex construction with the optional publication operands absent, as well as the genuine grouped path. Do not weaken the Weak identity requirement or change input permission to evade the barrier.

This is a contract defect requiring a safe-point specification. No source application exists, so no runtime panic is claimed to have occurred.

### D2. The complete receipt-work schema omits newly executed validation scans and temporary layout storage

COMPLETE-MECHANISM3.md:231 selects the existing append_field_source/finish_frame/complete_selected algorithm for the NEW retained-input endpoint. The exact work schema defines receipt_piece_visits as Input/Generated pieces at COMPLETE-WORK3.json:140, receipt_control_visits as selected constructor origins at COMPLETE-WORK3.json:145, receipt_opening_visits as selected opening/path entries at COMPLETE-WORK3.json:150 and receipt_capacity_bytes as receipt Vec/path/String storage at COMPLETE-WORK3.json:155. identity_lookups is restricted to constructor/holder/raw-view/input indexes.

Actual crates/rdocx-oxml/src/text.rs:3258 first clones the selected field_layouts Vec, before completed_observation can decline. Then text.rs:3270 iterates EVERY constructor control, including unselected controls. For each relevant candidate it traverses layout ranges at text.rs:3272. For every selected original it searches observation.controls at text.rs:3283, including unsuccessful comparison candidates before the match. The loop and range-selection work are not equivalent to the number of selected origins or emitted Input/Generated receipt pieces.

This gives a concrete discriminating case: retain the same selected Field recipe and receipt, but add unrelated controls to its containing constructor. The per-call complete_selected scan increases although the selected-origin count does not. Multi-range layouts and late/no observed matches likewise add range/search comparisons. The temporary cloned layout Vec also has actual capacity and copy work before a later observation refusal. It is not a newly built receipt Vec or a path/String allocation under the pinned capacity definition.

These operations are newly executed by the proposed endpoint. Historical constructor-build work cannot account for their repeated per-receipt cost. Existing complete_selected has no loop observer that makes them visible in the selected31-unit snapshot. A global constructor HashMap lookup being O(1) does not eliminate this separate validation scan. This finding does not claim that the scan algorithm is prohibited or that its performance is unacceptable.

Close the actual validation-operation and temporary-storage unit mapping, with explicit observed definitions or additional named units/caller/reset/read census. Count real early-refusal prefixes, the unselected-control/layout tests and the observed-control search at their actual iterations. Do not add a counting traversal, infer a bill from final success or silently redefine selected origins to mean every inspected candidate. Add an independent selected-receipt/unrelated-constructor partner and a failure after the real layout clone. Preserve all existing31 units, old94 meanings and quota/Result semantics when adopting the corrected complete measurement contract.

## Other complete requirements assessed

No additional defect, smell or nitpick is established in these areas:

- Retained original INPUT and current normalized output are explicitly separate. A valid original input descriptor does not claim the current normalized result, and G/model/graph/payload currentness stays required. A result-only slot is not renamed a whole-Run recipe.
- The out observation shares the existing substantive reader and preserves old admission, body finalization, optional failure and property/map handling. It remains available after old Err for honest work. Reuse invalidates proof rather than renewing enrollment. Default/inactive paths do not acquire a Source or account.
- Same-read live input and actual reader displacement are authenticated at the real factory callback. reader_input_origin document.rs:3223 validates the live suffix identity and0/3 BOM displacement. Completed constructor/holder/slot/input membership checks and Weak current-source matching prevent equal-byte/owner-id/path shortcuts. Foreign/equal-text and detached/COW views remain negative.
- The caller census includes cursor named/Self builders, bind_capture, paragraph destructures/forwards, producer reborrows/continuations, initial paragraph/control callers, output contexts with None, grouped raw view and actual model-loader custody. The observed F405 endpoint is a future exact same-parent composition barrier, not a currently callable provider or permission to add an independent root.
- Existing package input Arc, wrapper copied interval and generated prefix/suffix are kept distinct. parser_span and the input-to-part recipe project known identity across actual BOM/wrapper transforms. They do not discover ownership by matching coordinates. No extra package read/hash scan, reader/getter/writer or Source conversion is selected.
- The Native join requires the same actual part Arc and ordered complete copy/Generated coverage. It preserves occurrence ordinals and refuses gaps, ambiguity, foreign parts and insufficient individual slots in shared Runs. The fourth actual source_child_observed copy-map handback remains an observation of the successful old copy, not another materialization.
- All existing physical proof/domain/canonical-cell/role/parser/map/hash/model checks remain. Original instruction-child absence cannot be repaired by an ancestor or mere root agreement. Existing source/model lifecycle errors retain their old stage and cause.
- Observation lifetime is bounded by its one read and actual model/enrollment ownership. Its constructors/input descriptors are owned metadata, not a retained model forest or operation history. Weak records do not strongly retain FieldSource values. Nominal source footprint is distinguished from copying, exact allocator usage and RSS. This does not remove D1's separate exclusive-access issue.
- The numeric work snapshot is available without dependency cfg(test). Monotone delta merging avoids rebilling a root per Field, with separate lower versus Native allocation ownership. Poison/overflow cannot grant proof, reset an account or replace an old Err. These general rules do not close D2's omitted actual validation units.
- Required positives, seven-site pairing coverage, original four geometries, grouped/clone/main/related/BOM paths, strict foreign/stale/missing-child/refusal partners, old error order and source restoration remain mandatory. The exact tests/counters and all implementation/HLD/API/working/LOCAL/scoped/final evidence are unimplemented or unqualified, not claimed passed by this proposal.

No source, plan, progress, scratch, HLD, target, compiler or native action was performed. Only this review report was written. The pass ends here and returns control to Root.

## Root documentary epoch annotation after review END

The metadata adoption described above was794414B/c6898880 before the Q1746 punctuation-only correction. The committed sole plan is794431B/356404af080f6fd69ef221371f391758379a797d18d2b01158c1c42fc689a91c. Its entire original702708B/0da prefix remains exact. The17-byte canonical difference changes only prose sentence framing in an incorporated metadata route rule. This annotation preserves the returned original report separately and changes no product finding, reviewed input mechanism, source epoch or runtime claim.
