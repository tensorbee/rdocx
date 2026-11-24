# F-X352 typed comments storage contract pass 1

## Independence and authentication

Independent assessment of Ruby's `.claude/scratch/F-X352-q504-comments-storage-contract-20261122/CONTRACT.md`, SHA256 `13b4c95eba9eb6457bf8c7c8fcab2617b8f59bd55999ffaa85e42dd1197cc321`. The reviewer authored adjacent unit-refresh, Document-kernel and package raw-part work, not this typed-comments proposal. None of those authored artifacts, including raw-part facts, receives an independent attestation through this review.

Read HND, full CONTRACT, PINS, MANIFEST and the exact cited ordinary Rust definitions/operations. All three members authenticate under manifest `5644af90f6f3c11def5eb7440c2e06e79683e86c08e6018ae2aa3090e04a8fa4`. All nine direct inputs match their complete bytes and hashes. D denotes the frozen prepared document.rs3e1a28d1, C comments.rsffaf152a, X comments_extended.rs3155e7a9, T text.rs8200ac32, N Native document.rs6ba15d67 and K content_control.rs7031f3ed at the full paths in PINS. Source/build status statements are bounded to that packet's observation time, without inventing a later qualification or denying subsequent Root evidence.

No source/shared record was changed. No Cargo, target, script, generator, controller, process evidence, executable, probe or held tree was used. Only this report was written.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Verified component and callability

The field census at CONTRACT.md:13-27 is exhaustive for C19/C35 and X17/X27. Comments owns by-value CT_Comment entries and their actual Vec<CT_P>. CommentsEx owns by-value metadata entries with no paragraph/raw-entry child field. Root and entry mixed attribute bags remain distinct from scalar author/date/initials/identifier/status data. No dedicated namespace vector or per-entry/per-paragraph Arc is invented. C463 and X265 capture final stored normalized attribute values, so acquisition can classify the existing Strings without another decode or namespace reader.

The proposed two root node/kind additions at CONTRACT.md:35-43 preserve the old WordOwner admission graph. The one new CommentExtraXml slot at CONTRACT.md:45 separates entry raw ordinal coordinates from root ExtraXml coordinates under the same part owner. Root ExtraAttributes and entry ContentAttributes similarly prevent name/value coordinate collisions. Equal owned entry payloads retain different ordinal keys, while an overlapping actual paragraph root uses the existing Paragraph owner key. No standalone individual-comment entry is promised by these part-root components.

Both proposed three-input module-local helpers at CONTRACT.md:51-67 own substantive field observation. The Comments lifetime links actual immutable paragraph loans to the existing queue lifetime, following K5332's concrete observer pattern. CommentsEx queues no child loan, so its acquisition loan need not be tied to the part reference. The Comments two-pass schedule at CONTRACT.md:71-76 first observes the actual metadata and then queues actual paragraphs in reverse for the existing LIFO order. It requires no temporary child list, parser or synthetic Body. The Ex schedule at CONTRACT.md:78-82 correctly creates no successor.

Existing D35188/35226 observers provide checked arithmetic and fallible reserve before membership/byte commit. D35181 enqueues fallibly. The scheduler enters each actual owner at D35383, checks Active/Complete, reserves Finish and validates completion before exposing usize. CONTRACT.md:90-94 preserves those full-Err semantics rather than returning partial bytes or inventing recoverable old allocator behavior. The helpers read held fields only and add no public context or initialization API.

## Independent storage controls and limits

The Comments fixture at CONTRACT.md:100-110 has independently consistent storage totals. Root namespace8 plus root raw4 gives12. Entry namespace9 plus entry raw4 plus actual paragraph raw4 gives17. Thus one part is29, an actual repeated root/direct-paragraph overlap remains29, a real owned typed clone together with its source is58, and one copied root with two independently owned entries is46. T18379 creates the actual empty paragraph shape needed to isolate its four raw bytes. Root and entry equal raw bytes remain separate selected slots.

The Ex fixture at CONTRACT.md:112-116 has root12 and entry9, yielding21. Repeated actual Arc targets remain21, a genuine typed clone pair yields42, and a single root with two independently owned entries yields30. The mixed two-kind roots at CONTRACT.md:120 total50. C56 and X36 actual new/default constructors have empty vectors, so the proposed empty roots contribute0. No fake paragraph or Body contributes hidden default state.

Real Native sharing is grounded by N8499/N8505 and clone_for_staging at N27842: optional typed part Arcs are shared. Keying the actual target, rather than wrapper addresses, supports those repeated-root controls. C18/C34 and X16/X26 derive Clone over owned part/entry data. The proposed fixtures contain no transitive shared Field/drawing/revision graph, so their selected raw/String clone buffers are genuinely separate. The contract does not generalize that bounded clone fact to every possible comment graph or use COW snapshots.

CONTRACT.md:126-128 accurately leaves raw package parent buffers, related roots, complete Native membership, MODEL initialization, cross-crate parent/refresh entry, numeric E, Body N/refusal and final acceptance open. The proposed tests remain unexecuted source-backed controls. This clean assessment permits consideration of only the two typed part components. It grants no source lease, public API, provider, Original/Source credit, complete forest or formal readiness. Review pass ends here.
