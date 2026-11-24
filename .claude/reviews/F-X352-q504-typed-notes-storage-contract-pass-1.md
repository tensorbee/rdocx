# F-X352 typed notes storage contract, pass 1

Independent contract review of q511's bounded typed-notes proposal. The reviewer authored the referenced held-input inventory and the separate typed-comments proposal, plus adjacent caller/provenance research. Those artifacts are comparison context and are not independently certified here. The reviewer did not author this typed-notes proposal. This pass does not assess the comments proposal or the pending actual Document-component runtime.

## Authentication

Read HND, complete CONTRACT, PINS, MANIFEST and the eight explicitly pinned ordinary inputs. All three packet members and all eight input byte lengths/full hashes authenticate. Manifest SHA-256 is60db9ecf906e897ee56c25cfd384c538932952f8ffad6fee86b1323d7826e440. CONTRACT is d171060a0fdd75d3149919a4cb2f2c6261b3d341f38278bd0d63f52414b8864f. Historical plan/progress observations remain contextual time-of-read snapshots. The durable Document candidate3e1a28d1 is a source comparison image, without a new outcome claim in this contract pass.

FN denotes /private/tmp/s961-f352-model-acquisition-current1/crates/rdocx-oxml/src/footnotes.rs, hash097ff0800ba28f91a06f8edfae20e803a6b2bf0f091c553605982d20c26b1100. LD denotes .claude/scratch/F-X352-q504-document-root-storage-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs, hash3e1a28d1ba123fb392794393bc15d4fe97f1fb256c0218011dfd90d2de5a259a. LT denotes .claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs, hash25880bab318a1c475c12d464c8f934be783fc331aaa5ae6d5fa7c6908461485f. ND denotes /private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/document.rs, hash6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87. FN:54 and equivalent references below resolve to those exact paths and lines.

Output was absent and untracked before writing. No source, shared record, Cargo/formatter execution, target, script/controller/generator, process record/probe or held tree was read or changed. No predecessor manifest was recursively authenticated.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Concrete type and traversal assessment

The type census is exact. CT_Footnote at FN:54 owns only id, NoteType and Vec<CT_P>. CT_Footnotes at FN:67 owns only Vec<CT_Footnote>. Both derives clone their actual owned fields. NoteType at FN:21 has four concrete variants. Neither container has root/note raw XML, a namespace vector, mixed attribute bag or a hidden source record to observe. Numeric ID and enum spelling are scalar metadata. The temporary parser prefixes/raw_type at FN:118 and FN:130 are not additional held fields, and the parser returns the stated three note fields at FN:171. Writer-created declarations and numeric/type attributes at FN:252 and FN:263 are output, not input storage.

The proposed two nodes, corresponding kinds and address/key arms suffice for this component. Public fields permit the existing document.rs dispatcher to enqueue actual notes and their Paragraph successors directly. No accessor or footnotes-module source change is required. No slot, helper, synthetic Body/BodyContent conversion, parser, writer or generic traversal is needed. WordOwner and old model/depth admission remain unchanged. The new acquisition-only node variants do not pretend notes already belong to that old product admission enum.

Reverse iteration of actual notes and actual paragraphs fits the existing LIFO scheduler at LD:35383, preserving sibling processing in stored order. It visits every held element without consulting ID or type. This matters because get_by_id at FN:84 filters to Normal and returns the first matching ID. Using that semantic selector would miss separator storage and distinct duplicate-ID values. The proposed direct enumeration does not inherit its filtering.

Distinct collection/note kinds and actual object addresses distinguish wrappers, real entries and overlapping Paragraph roots. The existing owner Complete check at LD:35388 skips aliases of the same actual owner. Existing Paragraph observation at LD:35475 owns its real raw/context and transitive children. Direct notes are genuine borrowed values already consumed by write_notes_root_in at FN:232 and Native serialized_note_fragment at ND:18293. Their existence does not authorize standalone reacquisition when called inside an inherited operation.

## Failure, borrowing and cost

The proposal preserves actual enqueue fallibility at LD:35181, owner/Finish reserve before dispatch at LD:35392 and complete-result validation at LD:35410. Zero direct byte slots does not mean zero metadata work or infallible empty-note traversal. Any reached reserve/checked observer failure remains the existing fixed acquisition Err and cannot expose partial bytes. The contract makes that distinction explicitly and does not claim an allocator outcome.

Borrowed collection/note/paragraph values remain live and unmoved for the fold. No new owned child list or raw buffer is built. The result is an owned complete usize with no escaping loan or parent. Existing shared transitive source/payload nodes retain their existing observer behavior. Notes/paragraphs themselves are owned Vec entries, so the proposal correctly avoids inventing note-level Arc sharing.

## Independent controls and limits

The fixture values are independently specified. A CT_P::new at LT:18379 has empty lists/propertiesNone. Giving the Normal note one owned raw extra `<a/>` contributes4. Giving a Separator note with the same ID7 one owned raw extra `<bb/>` contributes5. Collection9, repeat/direct-note/direct-paragraph overlap9, and individual repeats4/5 are coherent and discriminate first-only, Normal-only, ID-keyed or duplicate-root accounting.

Real CT_Footnotes/CT_Footnote Clone delegates to the actual CT_P clone at LT:17355. For these raw-only fixtures its extra_xml clone at LT:17364 produces separately owned nonempty buffers. The proposed pointer checks and original/clone union18 therefore test actual owned-storage distinction rather than content equality or a serialized estimate. The contract limits that claim to these fixtures instead of asserting every possible transitive model clone is deep.

Native genuinely holds Arc<CT_Footnotes> at ND:8491, and clone_for_staging shares its handle. Two asserted Arc aliases of the same target remain9, not18. They are distinct from the real typed clone control and do not key the wrapper addresses. Empty/scalar-only notes across all NoteType variants contribute0 payload bytes while retaining metadata traversal. No expected total is initialized by a parser, writer, candidate observer or mirror fold. These remain proposed controls, not executed tests or candidate-clone renewal permission.

The contract explicitly keeps Native retained root namespaces at ND:8495 and actual package/raw buffers outside this component. It does not recover discarded XML or claim complete note-part preservation from these small typed structs. The same Rust types' endnote capability does not create a persistent Native endnote model or make a later parsed object an independent entry root. The separate production forest, MODEL initializer, numeric state, parent/API, Source/Original authority, refusal/finalizer/provider and formal gates remain open. No source lease or implementation/runtime result follows. The review pass ends here.
