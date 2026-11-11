# F-X297 owned cell decline contract review, pass 1

Independent reviewer: Codex, scope_successor_design_review. Packet author: s96_parallel_readiness, as assigned by Root. I did not author this owned-decline proposal. I authored its earlier internal-callback source investigation, which receives no new independent-review credit here.

Bounded verdict: **0 defects, 0 smells, 0 nits** for the current-Box ownership/result/physical-gate contract. Future COW full-slot replacement remains explicit technical debt. No whole F297 approval, implementation, callback runtime observation, exact all-state equivalence or F286 repair follows.

## 1. Authenticated source and scope

Read the complete152-line REPORT, retained pre-correction report, PRE_HANDOFF_CORRECTION, source pins, current canonical F297/F298 contracts, the full actual local publisher and its real Native/binding callees. All four sealed members and all nine source/contract/lineage pins match at initial and final authentication.

- Input MANIFEST SHA256: `fc76baad5f697ccd4b94071aa374430ddabe5839453713aa3214cbaf2f02e081`.
- Current REPORT SHA256: `919fccd0bf2600a4f60ac092f32200e59c375f7ba1362cf252e1984e2e14237e`.
- SOURCE_PINS SHA256: `6d474e3c680ad0bf49bc25140277f899b891e9b0763d1d9158467f24eb25a805`.
- Preserved old report SHA256: `f4ba8c5a1725bb501c8f9e54cd22ed0afb874c021c3b25f8ce5dda23231d0273`.
- Current Native document source: `cc930687f388b6ea815a50a6b886271ebb58f19799549de1781c85af8900a8b3`.
- Current binding document source: `c2979bd93d7e8deeaa0c48a2da0b8ccf6e4883f69f997d060f088aeeb618e5d9`.
- Current binding table source: `b3e9be2dbee1db5be29329e32c32030b618d12f24ef0f962ee92b46a174e2756`.

Independently enumerated all24 explicit old false sites inside apply_local_cell_edit. They exactly match PRE_HANDOFF_CORRECTION's recorded lines:11692,11697,11700,11703,11706,11712,11721,11727,11732,11735,11741,11757,11770,11774,11777,11783,11787,11795,11804,11807,11810,11910,11913,11964. The retained report differs solely in26 versus24 at the count sentence. Count is navigation, not semantic acceptance evidence.

No product/parser/import/compiler/prototype/build/test/serializer/native/runtime/count/timing operation occurred. Only static source/file reads and metadata hashes were used. Only this private review report was written.

## 2. Findings

Defects:0.

Smells:0.

Nits:0.

## 3. Actual callback boundary is narrow

Candidate `REPORT.md:15-27` retains the genuine five-call roster for private PyCell::edit, outside pymethods at `crates/rdocx-py/src/table.rs:2074`. Width :2696 uses the unchecked signed Length conversion and Native set_width, not a new nonnegative policy. Vertical alignment :2710 converts before handle validation. Shading :2737 converts Python color before entry. Border :2760 keeps integer conversion, color, edge and style order, then Native width-before-color validation. Margins :2781 keeps ordered top/right/bottom/left validation before assignment. Actual Native bodies are table.rs:2749, :2777, :2789, :2813 and :2849, with border checker :564 and twip checker :398.

These actual closures change selected properties only. They do not call user Python callbacks, source readers or allocators for document IDs. Other .edit calls in this binding file belong to PyTable, PyRow or TableLocation, not this helper. Removing a repeated fixed internal property computation is therefore distinguishable from changing a public callback contract. A test closure failing on its second invocation is not evidence that customers can supply it here.

The public doc-hidden Native direct_body_table_cell_candidate remains a genuine FnOnce surface at Native document.rs:40092. It resolves the direct table, checks the actual LocalCellSource, validates selected cell grammar, clones the table, calls its closure once, then performs real singleton body resource validation before Some. None does not establish callback execution. Err must propagate without property replay or use of a partial candidate. Candidate `REPORT.md:27` and `:124` preserve this independent contract.

## 4. Two exclusive slots can retain declines without an extra clone

Candidate `REPORT.md:31-61` specifies a concrete private Option<CT_Tbl> result and keeps the existing boolean signature as its compatibility wrapper. None means actual old local success. Some returns the original computed table on the exact old false path. Err remains Err and never authorizes fallback. Paragraph.text and Cell.text retain the old boolean/discard policy and actual retirement/publication arguments, including `try_local_cell_paragraph_text` at binding document.rs:11620-11677 and Cell.text at table.rs:2549 onward.

The proposed two local Option slots preserve exclusive ownership before and after the existing block construction at binding document.rs:11790. Before it, the CT_Tbl is moved directly out of the candidate slot on false. After it, the same exclusive BodyContent::Table Box can be destructured and moved out. There is no Arc to recover at ANY of the24 false exits, all of which precede replacement Arc construction at:12088. No table.clone, reparse, try_unwrap fallback or saved alias is needed merely to retain a decline.

Actual word_block_owners at binding document.rs:5366 borrows the supplied block and returns owned WordBlockOwners fields, whose declaration at:5350 has no model borrow. Actual Native body_item_owners at document.rs:36406 independently clones a singleton, validates, serializes and scans it. The proposal keeps all that actual work and the actual returned candidate/read effects. It cannot substitute a fabricated owner count or count this reader work as removed.

On success the original block moves into the same actual replacement Arc, retains its existing native_table clone at binding:12096, prepares/commits revision and updates Native/owner/index/piece state exactly as before. The two-slot design does not promise compiling borrow scopes without adjustment, universal allocation failure safety or zero total table copies. Existing initial Native clone, staged whole-model clone, reader clone and successful local native clone remain explicitly charged work. Source and actual future implementation review still determine correct ownership.

## 5. All false, error, reservation and commit phases stay distinct

Candidate `REPORT.md:65-82` correctly separates the current publisher's phases:

- pieces/context/count/alignment/before/membership/index/selected/publication/first-story/textbox-link declines at binding:11692-11787 occur before the candidate Box and after-reader. Returning a table may not invoke or recover a later source/certificate reader early.
- Real after-reader at:11793 can error or return None. The subsequent counts/membership/link/complete-route declines at:11804-11810 preserve that completed read. There is no shortcut to avoid its Source/Field/resource effects.
- Full previous-owner walk, address/key matching and old-unmatched/newborn-property refusal at:11827-11913 precede any retained result. Parent-family refusal at:11964 is the final boolean decline. Real bucket/facts/route work remains.
- Live reservations at:12031-12058 and prepare_scopes at:12064 are fallible error paths, not declines. Actual earlier successful reservations remain part of the old live state on refusal. No Some result can hide these errors.
- Replacement/native clone and commit_scopes at:12088-12108 retain exact order. A commit failure never becomes a fallback table. After successful commit, actual Native install/owner/index/cell-route/piece updates through:12155 retain the current no-recoverably-fallible-operation boundary.

The wrapper must drop an owned decline before returning false, as `REPORT.md:53` specifies. Property reuse may hold it longer, but this is explicitly disclosed lifetime change, not an invisible normalization of the old algorithm.

## 6. Genuine direct-body join gates reuse

Candidate `REPORT.md:84-99` leaves old Python conversion, handle validation, current_related and live mutable borrow at table.rs:2079-2082. It keeps actual local-route lookup, public Native candidate and complete local publisher before inspecting the NEW optional reuse gates. Local success/error cannot be overtaken by the extra join traversal.

The actual facade table ordinal must resolve through Native content_index_of_table at document.rs:40597 to the SAME direct body_slot used by the candidate, and validated row/cell must equal that candidate's route coordinates. current_related must be None, with no intervening publication. That is physical current membership, not typed Eq, same text, a cached fingerprint or a forced direct route. Failed join discards the table before the old staged/replayed fallback, with no new error.

TableLocation::Related at binding table.rs:138-151 still refreshes the actual story table and uses edit_story_table. It cannot use this optimization merely because its model resembles a direct body table. Current missing route/Native None retains its complete old fallback. Source-only bool compatibility does not supply omission-mode eligibility. The extra immutable table traversal has real work and is not declared free.

## 7. Current Box bridge restores the actual old memo state

The source-supported composition is candidate `REPORT.md:105-112`, not direct access to Native Table.inner. That field is pub(crate) to the Native crate at `crates/rdocx/src/table.rs:1339`, and body_children is a read-only slice at document.rs:36465. No cross-crate assignment or nonexistent mutable body getter is available.

On the same unpublished full Native staged clone, commit_direct_body_table at document.rs:40139 must run FIRST. It retains the actual LocalCellSource assertion, moves the CT_Tbl into the Box payload, crosses DocumentModel::DerefMut at:7985, invalidates layout and sets the memo to initialized None. Its proof applies to the clone's same main-part allocation/name/root/body context at:7893-7938, not a newly computed model-equivalence certificate.

Then the real TableLocation::Body edit calls actual Document::table_mut at:39500 and actual Table::cell at Native table.rs:2450, preserving both exact out-of-range errors and physical traversal. The property callback alone is omitted. table_mut invokes invalidate_layout at document.rs:27771, which restores the old uninitialized unsavable memo and clears actual derived layout caches. Reverse ordering would overwrite that final state with initialized None and is therefore invalid. No new source/parser callback is inserted by these existing calls, though the extra invalidation remains actual work.

The five setters preserve topology, and the same-slot/cell join supplies the old target. This is sufficient for a falsifiable current-source engineering contract, not an actual runtime all-state result. adopt_property_edit at binding document.rs:12161 remains unchanged: real pieces assemble/inventory or whole owner inventory, exact relocation/index preparation, pending piece installation, or Conservative checked publication. Its saves_as/prepare/commit/installed-state routes at:11580-11605 stay real. No owned-return optimization may bypass them.

## 8. COW and memory debts remain explicit

Candidate `REPORT.md:114-120` correctly forbids mechanically adapting the installer to make_mut of the displaced shared payload then overwriting it. That would add an unnecessary old-table clone. Future Vec<Arc<BodyContent>> composition requires an owned whole selected-root replacement before the later real mutable-table access, preserving opening invalidation, source qualification, old-root drop and target errors. The packet does not claim current Box source proves this future mechanism.

The alternate doc-hidden installer signature at candidate:118 is explicitly UNSELECTED. Its invalid input, rollback and public API contract remains open. It is not an existing export or permission for binding to access Table.inner. This review closes only the selected current existing-call composition, not that alternative or F298 integration.

Actual ordinary Field clone uses clone_fields(None,None) at OXML text.rs:2111 and clones its full private source/receipt/span/result fields at:2252-2321. That supports preserving payload state, but not a blanket Field-free or parser-pure inference from LocalCellSource. Candidate `REPORT.md:126-130` requires full pending/private/Field/revision/source state controls rather than XML or Field::PartialEq alone. Holding the returned candidate across the real full staged clone changes temporary strong counts/drop order. The proposal explicitly leaves real lifetime/equivalence/memory proof to those controls and F286, with no extra retained fallback alias.

All existing F286 mandatory31/30 observations, Source/error/resource/callback and held-state requirements remain. The302-byte LocalCell output mismatch and28-ID BindingPieces mismatch stay failed. NativeAll/PythonAll remain held, not newly executed failures. The current proposal cannot infer eligibility convergence, normalize the comparator or call either blocker repaired.

## 9. Unperformed controls and handback

Candidate `REPORT.md:138-152` supplies actual current carrier anchors and meaningful expected control domains: all five properties on true/early false/post-reader false/Native None, genuine Err/reserve/commit refusal, stale block and topology history, different direct/controlled/related slots, first conversion error, complete immediate memo/opening/private registry/Field state, callback counts and actual creation/drop/clone accounting. Exact future source/controller/list/artifact/runtime gates remain unperformed. No missing-symbol/Arc-literal build failure can be semantic RED.

Full broader F297 save/current-source/pending-piece work, F295 provider, F298 future replacement, original public/numerical/final union and F286 repair/calibration/history/RSS remain open. This bounded source-only clean review supplies no implementation lease, partial completion, public callback guarantee or memory result.

The phase ends with this private report. No candidate, source, canonical plan or earlier evidence was modified.
