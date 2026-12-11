# F-X387 retained-input enrollment contract pass2

**Verdict: 1 defect, 0 smells, 0 nitpicks.** Q1747's prospective timing remedy closes the two cited exclusive-access boundaries. Q1748 closes the cited scan omissions but still needs a measurable storage-unit definition for the actual BTreeMap indexes. This is a changed-contract assessment, not implementation, runtime or provider qualification.

## Scope and independence

Read the entire469-line COMPLETE-MECHANISM3, the entire91-line Q1747-Q1748-AMENDMENT1, both exact work schemas and the complete amended caller/census structure. Authenticated all5 COMPLETE-MANIFEST3 payloads, manifest adb7000b45f1a2d407981bea516c04ddfd65368a405a85706dd0e4da4659c558, and all7 Q1747-Q1748-MANIFEST1 payloads, manifest cbe24c87235a7772935f16833eb62b06ca3b608f5cd2be17bc7ef815db4679e3. The amendment is18547B/202c664adf8a6580761ac6d7f66aa776806e33827a3a92755561fab5189139ae. Its embedded original census equals COMPLETE-CENSUS3 exactly. All original31 work-field definitions and invalid are exact, with nine additional usize members.

The operative reference remains Source41, upper AFTER-comparison.rs3701255B/43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3, and the original0da contract preserved within current794431B/356404af080f6fd69ef221371f391758379a797d18d2b01158c1c42fc689a91c. The eight inspected lower text/document/content_control/table/revision/comments/footnotes/header_footer files match that epoch's source355 map. The moving worker has other comparison/properties differences, so this report does not claim that its entire current tree is Source41. Upper source citations use the immutable AFTER-comparison.rs, and the lower citations below use those matched Source41 files.

I authored none of COMPLETE3, this enrollment remedy or its new work/census material. I authored earlier F387 work and current F405 reader code. That code is not reviewed here. The F405 same-core/account composition remains an explicit future implementation and integration barrier. I did not review my own source as independent evidence, change any source/progress/helper/plan/HLD, or run Cargo/native work in this pass.

## Defects

### D1. Q1748 requires an unobservable BTreeMap backing-capacity bill

The new receipt_temporary_capacity_bytes unit explicitly includes local-index and completed-descriptor backing capacity at `.claude/scratch/F-X387-Source41-whole-input-bridge-direction1-20261201/Q1747-Q1748-AMENDMENT1.md:55`. The normative storage paragraph includes the local-index tables and completed-observation cache and requires actual capacity growth times concrete element size at the same file's line67. The exact public schema repeats backing-capacity growth for temporary recorder/completed-observation/index storage at `.claude/scratch/F-X387-Source41-whole-input-bridge-direction1-20261201/Q1747-Q1748-WORK1.json:200`.

The actual completed_observations cache is BTreeMap<usize, Arc<FieldProducerCompletedObservation>> at `crates/rdocx-oxml/src/text.rs:2543`. The actual input_slots index is BTreeMap<usize, usize> at `crates/rdocx-oxml/src/text.rs:2551`, populated by the original collect at line2568 and subsequent insert at line2588. The completed cache actually allocates entries at `crates/rdocx-oxml/src/text.rs:3724`. These are not the observation's separate HashMaps and cannot consume their capacity definitions. The supported [BTreeMap API](https://doc.rust-lang.org/std/collections/struct.BTreeMap.html) exposes len but no backing-capacity query.

Thus the prescribed existing-container implementation cannot report those indexes' actual backing-capacity growth as specified. Replacing it with len times entry size would be a logical payload measure, not a measurement of B-tree node capacity. Using sizeof(BTreeMap) would report its inline representation, not the allocated tree. Neither the prohibition on allocator-overhead/RSS claims nor the correct Vec-capacity rule supplies the missing distinction.

Close this narrowly in the prospective schema and its actual-site/caller definitions. Explicitly separate observable Vec capacity and concrete descriptor payload from a truthful logical entry/storage unit for the existing BTreeMaps, with unknown tree allocation overhead retained as unknown. Preserve the actual collection, real reached insertion/failed-prefix work, all original31 meanings and the no-extra-traversal/allocator-policy/Source/quota rules. A directed index-growth partner must read that selected unit rather than require a fictitious capacity method or calibrate an allocator total. No new Rust failure or measured undercount is claimed because this mechanism is not implemented.

This is the remaining storage-measurement closure of Q1748, not a new permission or request to replace the maps.

## Prior findings assessed

Q1747 is closed at the prospective contract level. The candidate owns only the actual read-state/holder handles and scalar site/slot/source identity at amendment line11. It holds neither a source Weak nor a source Arc before the exclusive-access barrier. The five direct sites stage without affecting Arc::get_mut. The actual complex get_mut tuple operand at `crates/rdocx-oxml/src/text.rs:20557` remains before valid-path enrollment after the old budget, registry, annotation/cache and summary work at amendment line23. Invalid paths drop the candidate. The four simple branches converge after the existing mapped.register Result, with old body/registry failure retaining no enrolled source, at amendment line29.

For the grouped path, stage occurs outside the whole mutable-source block and enroll follows the existing registry/publication block at amendment line25. This matches the actual source borrow at `crates/rdocx-oxml/src/text.rs:22124`, its last source-field use at line22151, and registry/publication work through line22177. The final derived complex path is after its old COW, registry/result and route/summary work at amendment line24, matching `crates/rdocx-oxml/src/text.rs:19591` and lines19631-19656. The independent expected completion-holder operand and actual final binding/source revalidation prevent a self-derived holder comparison. Seven preparation sites and four converged finalization expressions are consistent with these real paths. No replacement of get_mut, source-retaining stamp, early forced COW or old Result replay is selected.

Q1748's original scan/copy omissions are otherwise concretely closed. Amendment lines51-61 preserve selected-origin units while adding actual all-candidate control predicates, bulk layout-clone entries, evaluated layout predicates, and observed-control search candidates. The required observer positions match `crates/rdocx-oxml/src/text.rs:3258`, line3270, line3272 and line3283, including early decline after the clone. Partition-point/take-while/all work remains measured where evaluated, not by another traversal. Temporary Vec/descriptor and operation Arc-copy accounting are explicitly separated from final receipt storage and existing state/read-index holds. D1 above limits the storage conclusion for the BTreeMaps only.

## Other composed requirements checked

No additional defect, smell or nitpick was established for these requirements:

- Original retained INPUT is separate from the current normalized result. The complete constructor/holder/slot/source-view/read-membership checks remain mandatory. A scalar address is neither dereferenced nor sufficient authority. Raw Arc aliases can remain eligible, while unobserved replacement/COW or detached views cannot be repaired by bytes, owner ID or path equality.
- The seven actual source handoffs do not add a reader/getter/serializer or producer replay. Pending association resolves only at the same successful actual completion. Result-only bindings stay excluded. Missing instruction children and insufficient individual shared-Run slots remain strict.
- The same substantive admitted document reader owns the out observation. Default/inactive paths remain allocation-free for this observation, reuse invalidates metadata without resetting work, and old admission/body/reader Results keep their stage and priority. The final numeric Body parent is independent of cursor/map/observer presence. Some-parent composition awaits the actual F405 provider implementation and reconciliation.
- Actual package Arc and one-read custody, known BOM/wrapper displacement, generated prefix/suffix, child-copy ordinal and full ordered Native join remain distinct from parser coordinates. Main/related/model custody and all named helper/initializer migrations retain their complete census. No bounding interval, equal hash or ancestor creates a missing edge.
- The expanded public snapshot has40 usize members and sticky invalid. Reset/read/initializer and Native checked delta merging retain original31, old94 and separately adopted metadata11 distinctions. Real candidate state/holder clones and logical candidate size are observed before later old failures. No inactive None cloning, live-state reset or per-Field cumulative-root rebilling is selected. D1 does not alter these conclusions.
- The optional recorder field's real containing-type size must flow through existing sizeof observations without duplicate header billing. Its observation locks are leaf numeric updates and do not enclose allocation, recursion, old producer work or another observation. Native snapshots precede baseline locking.
- Directed ordinary complex/get_mut, simple success versus registry failure, genuine grouped borrow, unrelated-control growth, multi-range/late-match and post-layout-clone refusal partners are explicit. All original geometry, foreign/read/role/group/missing-child/old-error/Body-parent controls and source-restored sensitivities remain required. None is claimed run.
- The additive doc-hidden API/schema/HLD/SemVer inventory, caller closure, applied independent review, whole working/LOCAL/scoped/final gates and unchanged original fixtures/oracles remain pending. This prospective review does not qualify a Rust artifact or authorize source adoption by itself.

## Smells

0.

## Nitpicks

0.

Only this report was written. The review ends and returns control to Root.
