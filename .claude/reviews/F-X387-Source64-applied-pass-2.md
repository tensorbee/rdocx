# F-X387, Source64 affected implementation, pass 2

**Reviewed**: Complete Source63 to Source64 comparison.rs increment,205 added and63 removed lines, including all three remediation units and all actual changed callers. Different reviewer from the Source64 author. Source63's unchanged scopes are not reviewed again as a confirmation pass.

**Verdict**: 1 defect,0 smells,0 nitpicks.

## Identity and evidence

Read Source64 HANDOVER first and the prior complete Source63 three-defect review ae93d974a5e77c16c7a9b033e645a48bec6592b1f340ea37b081de0d241fd2ac. Read all changed source, full diff/inverse, caller/error census, new tests, original and changed receiver/enrollment paths and actual three cited repairs. All20 flat members authenticate under manifest `5c8f903077de9ebbdd7ea56da52fcd16b915960c4c61718fc6562f4034dd10de`. All7109 tracked byte images and modes match the actual worker. Exactly comparison.rs changes, with7108 paths preserved. Its4039255-byte current image authenticates as `bde11724ab767755e5cd2a86d0fea5176d78e224814b5b94d5889c7ad1edf3d8`. Sole canonical1074343-byte plan remains5cf306a9dbdf055f976e7f8261974156e8ecb3dbba8a0d7a3f127becf29c0bb5. The actual progress ACK precedes the source change.

## Defects

### D1, Q1908 work can still disappear on the final unavailable aggregate handoff

`crates/rdocx/src/comparison.rs:12131`

When the test aggregate's RefCell is already borrowed, try_borrow_mut at12083 returns false. The merge sets only the receiver's private previous.invalid and returns false at12131. Final Drop ignores that false result at12171 and then destroys both this receiver and its private baseline. No pending delta or persistent unavailable/invalid marker reaches the aggregate. Thus completed root work can disappear while the observable input_read aggregate remains unchanged and invalid=false.

A concrete private carrier is a successful story_document_with_input call followed by dropping its returned NativeFieldInputRead inside F387_GUARD_WORK.with while holding cell.borrow(). That path performs an actual read, reaches the newly supported nonpanicking aggregate-borrow failure, and permanently loses its sole remaining work owner. Reading the aggregate after releasing the borrow sees neither the root prefix nor a failure indication. This is static source analysis, not a newly executed test. TLS teardown is separately allowed to make the channel inaccessible, but an ordinary temporary RefCell borrow is not teardown.

This retains the Q1908 invariant on a different final-handoff branch. Normal old-error unwinding is repaired, and replacing the old Err with a borrow panic is correctly avoided. Preserve that behavior while ensuring a failed final observation cannot leave a falsely complete valid aggregate. Retain a durable pending/failure disposition that an available aggregate consumer must observe, or otherwise ensure this ordinary borrow-unavailable state cannot silently consume the final work owner. Test final Drop under an actual held aggregate borrow, release it, and assert the prefix or explicit unavailable/invalid result. Also retain the existing zero-delta successful Drop and exact old-error controls. No extra product reader, reset or invented work estimate is selected by this finding.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Prior findings and checks without additional findings

Q1907, Source63 D1: repaired. The original single wrapper observation is attached at49949 before the two-role loop. Both roles share the resulting genuine private enrollment Arc with actual clone observation at49961. Both old role/source/part/window assertions remain. The existing physical hash is computed once and reused. No observation Clone, equal-byte identity, dropped role or extra substantive parse is introduced.

Q1908, ordinary Source63 D2 paths: NativeFieldInputRead owns the actual observation and sole Mutex baseline inline. Each successful story wrapper returns it before the second reader, owner correlation, HeldRevisions and guard span scan can fail. Both compare_body inputs move with their owners, so a first-side capture Err drops and reconciles the already executed unused second side. The exact owner moves into enrollment rather than creating a second baseline. Metadata-only consumers use its same record_work method. Failed raw wrapper readers retain their original explicit prefix merge and old Err. Baseline poison is recovered with invalid state, lower work snapshots recover their own poison, and the new Drop does not add a product Result, XML operation or Arc allocation. The remaining unavailable-aggregate gap is D1 above.

Q1909, Source63 D3: repaired. The original main-read map is an inline one-entry array at12257. from_read_pieces borrows a concrete slice and clones only inline Range values into the one actually retained placement Vec. Wrapper callers can borrow their already produced copy vector. The removed independent temporary Vec is not charged by an estimate. Retained capacity and nominal enrollment storage are still observed at their actual sites. The plain/BOM test discriminates the one retained vector and unchanged final Drop delta.

All three newly authored units have substantive executed-versus-unexecuted read, second-reader, HeldRevisions, span, actual duplicate-section correlation, first-capture refusal, plain/BOM mapping and storage assertions. They remain UNRUN. Their old-error assertions and existing tests do not weaken the prior oracle. The complete lower43 schema, lower source and recorder, actual DocumentModel/loader, source identities and unrelated files remain exact. No new public API, generic, source permission or numerical allowance appears. The inline owner is substantive custody plus finalization, not a forwarding-only wrapper.

## Remaining qualification

Remediate the remaining Q1908 branch in a distinct source phase and obtain an affected independent review. Source64 has no compiler, formatter or runtime result. Actual F405 contextual provider composition, full44 cells/Q195, complete feature microscope, LOCAL, HLD/API/client/SemVer and final riders remain due. No source/progress fix, compiler, formatter, runtime, controller, process probe, target or held-tree operation occurred. Only this report was written. END.
