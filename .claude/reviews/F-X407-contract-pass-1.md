# F-X407, complete draft contract review pass 1

Result: 1 defect, 0 smells, 0 nitpicks. The draft is not ready for approval. This is an independent contract assessment, not implementation or execution approval.

## Scope

Reviewed the complete232-line sole draft, SHA-256 `c606edf25701e4c464edd9edc0d493cd021d0eefa1c3b6197726f63b27ffd160`, its cited current HLD intent, actual Root callers and comment readers, and the overlapping frozen F381 ProductSource1 projection. Root remains on sprint/s96.1. All four product pins in the draft match the actual Root files. No implementation, runtime, helper import, formatter, progress or shared-state change was performed.

## Defects

### D1, the private-reader migration omits the real pending F381 selected consumer

`.claude/plans/F-X407-design.md:81`

The proposed migration says the optional set is used as Some only by this proof and that every existing caller is strict and migrates with None. That is true of the pinned integrated Root census, but not of the concrete pending F381 change that this draft must coexist with. The frozen F381 worker already adds `selected: Option<&HashSet<i32>>` at `../rdocx-s961-f-x381-codex/crates/rdocx/src/comments.rs:4532` and passes Some from actual modern fragment transport at1374. That consumer does not request F407's final affected-root proof. Its selected graph deliberately omits marker inventory at4535, whereas F407 also needs original/final marker counts and affected retained ancestry.

The draft names reauthentication of concurrent F381 template changes at42 and reconciles F381 output expectations at146, but neither defines ownership or integration of this shared comments-reader operand. The exact proposed caller list consequently excludes a genuine selected consumer, and the declaration that Some belongs only to F407 cannot survive either integration order. Merely adding None to old Root calls does not close the shared semantic contract.

This also matters for selected-key ambiguity. The actual F381 projection collects unselected paragraph identities at4555, then skips their definitions before selected ownership construction. Its independently recorded D1 in `.claude/reviews/F-X381-product-applied-source-pass-1.md` identifies the missing selected/unselected collision rejection. F407's requirement for unambiguous selected linkage at76 is appropriate, but the draft does not say how the common reader will enforce that requirement for both consumers while skipping genuinely unrelated logical validation.

Before approval, reconcile the concrete shared-reader signature, selected versus affected operand semantics, caller census and integration readiness with that actual pending consumer. Preserve the strict None path and reject selected ownership ambiguity involving an unselected definition without introducing an unrelated logical gate. This requires an explicit coordination contract, not an assumed completed F381 provider or an invented formal dependency cycle.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Assessed contract boundaries

The two proposed finalizer consumers are real. Production render_grammar prepares/reopens at `crates/rdocx/src/template.rs:3282`, and the genuine selected Source/Bytes publication helper does so at6309. Both commit only afterward. The proposed finalizer preserves the old preparation/reopen Result before new proof, leaves the general preparation helper and infallible commit primitive alone, and does not validate provisional imports. The existing no-change return also remains outside new proof.

The affected-set policy distinguishes physical main/glossary owners, actual related story targets and decreased marker components. It explicitly preserves unrelated logical owners, requires actual raw definition/companion identity, and refuses unavailable affected proof. Retained root, parent and descendant checks do not authorize graph edits. A retained reference-only point is valid under the existing ownership law. A genuinely removed whole thread is distinct from a retained unanchored root, and a copied root cannot supply an old root's anchor. The plan does not authorize GC, reparenting, reanchoring or padding the failing source.

The final-boundary law retains older parse, allocation, callback, writer and reopen errors before the new owning refusal. New refusal is inside the staging transaction. Its template-prefixed Other payload has the existing Python ValueError mapping, while existing native and binding errors retain their own mappings. Legacy, versioned, formatter, genuine Some/Bytes and installed Python consumers are distinguished. No unavailable Python formatter endpoint is invented.

The Source/work section does not grant authority from marker or graph facts. It keeps actual operation ownership, Bytes inactivity and old limits, and requires real scans, copies, capacities, simultaneous buffers and failed-attempt work. The additional original staging clone/flush is explicitly new work after old candidate preparation. Its private observation routing and preservation of the six-slot protocol must be established by implementation and the named controls, rather than inferred from the proposed subsection. No resource result is established by this draft.

The F381 A5 crosswalk retains historical1673, the original28/51 bank and actual OLD frontiers. It requires explicit INT adoption of exact original-input refusal and separately authored coherent positives, retaining original definitions and parent linkage. Those positives must have legitimate source topology from initial authoring. No deletion or extra anchor can convert the failing input into a claimed success.

Q1615 is not a new finding here. The historical OLD S-SOME failure was an unnecessary late-publication counter assertion after actual Source construction and imported.source Some had succeeded. The accepted source-derived correction uses one actual selected Header, its physical part/StoryId and source_parent Some at `../rdocx-s961-f-x381-codex/crates/rdocx/src/document.rs:63026`. Those corrected assertions and new modern work have not executed. The draft's separately due Some qualification can validly refer to that new runtime and corrected roster. It must not be interpreted as requiring a positive late-only publication count or treating the original Source branch as missing.

The LOCAL contract retains actual OLD/FIXED graph and error frontiers, healthy counterparts, affected work, genuine compiled sensitivities and installed Python qualification before completed provider-prefix credit. Proposed selectors are identified as prospective. HLD updates, scoped verification, independent working review and all original Word/schema, hash49, resource, installed union, CI, SemVer and sprint-final gates remain due. No pending gate is reported as a passed result.

Review ended without remediation.
