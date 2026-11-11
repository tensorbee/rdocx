# F-X299 local relationship uniqueness receipt review, pass 1

Independent source-only review. **0 defects, 0 smells, 0 nits in the bounded leaf-property proposal.** This does not approve general B/C, the whole F299 draft, source implementation, a dependency provider, a timing result or omitted graph/Field/readback/ZIP work.

## Independence and exact custody

Scope (`scope_successor_design_review`) directly confirmed authorship of `/private/tmp/s961-f299-graph-readback-closure-1`. I did not author this leaf proposal. I authored an earlier separate private-owner gateway input which this packet cites as lineage. That earlier input receives no new independent-review credit here.

- MANIFEST.json SHA256: `bc9f96c455fbb8ad0f8f7b01de9623fa8d0c04025b802a50041e7a4cf22352a7`.
- REPORT.md SHA256: `daa92fe7151934e0647b9c8b4473b1d9ba8dae46f8722d05e7af3037e65a362e`.
- SOURCE_PINS.json SHA256: `b35eb9001a007cf6bf91f469cf325275fff242ef2c4deb928de1e9c1c232ef96`.
- All three sealed members and all 12 pinned source/contract/lineage records matched exact hashes and lengths at this pass.
- Current canonical F299 draft matched its pin `06fec35ef2d9914055acbe99adab678bd2ab65cdcec8595909b353bcccd4f187`. It retains B/C and final obligations pending.

Read the complete report/handoff, exact producer/predicate/checker, mutation/rebind/merge and shared package/signature call paths, current draft and relevant actual Word/PPT consumers. No code, canonical, candidate or evidence input changed. No product, XML parser, compiler, serialization, fixture, test, import, native action or measurement ran. Only this private review file was written.

## Findings

Defects: 0.

Smells: 0.

Nits: 0.

## Narrow successful-property proof

The proposed edit is only the part_rels.values loop at `crates/oxml-opc/src/package.rs:763-765`, as specified in candidate REPORT.md:25-38. Map identities, owner-map identities, content-type identities and package-level relationship IDs remain in their original order at package.rs:759-762. Each part set either satisfies actual is_as_read or runs the unchanged validate_ids checker. The root set is deliberately unoptimized.

The producer supports this exact local property. `Relationships::from_xml` at `crates/oxml-opc/src/relationship.rs:162` creates one real ID HashSet at167. Both owned Relationship branches insert the actual parsed String ID and refuse duplicate insertion at183/196. The only successful source constructor at223-227 stores the real raw bytes and cloned successful item vector. Even unusual accepted XML can supply only this parsed-item property, not a complete schema/write/character receipt. The packet keeps that distinction.

`Relationships` at relationship.rs:145 has public current items and private next_id/source. Relationship derives concrete PartialEq over String metadata at135. The original item vector is inside a private immutable Arc, not a callback, Field or publicly mutable source collection. Derived Clone shares that source. `new` at153 and derived Default have no source. They cannot qualify. Source assignments in shipping code are the actual successful parser construction. No public arbitrary proof setter was found.

The existing predicate at relationship.rs:715-723 requires source existence, recomputes the actual numeric-ID maximum, requires complete source.1 == current items, and requires the canonical read counter. `update_max_relationship_id`975 and `next_relationship_number`981 preserve parse failure-as-nonnumeric and u32 wrap behavior. If this predicate is true, every current ID and its multiplicity is identical to a sequence whose parser rejected duplicate IDs. Therefore the old validate_ids at726-736 can only return Ok for that actual set. This is a concrete property implication, not outer package Arc or model equality as Source authority.

Public items edits, reorder, type/target/mode mutation, duplicate insertion and divergent counters either make the predicate false or exactly restore the complete proven current value/counter. In the latter case local uniqueness is legitimately still true without a retained epoch. add/add_external640/653 and add_with_id668 preserve their existing counter/items semantics. rebind_for_import validates both real/proposed sets237-240 and seeds its final source through actual from_xml378. merge_for_import likewise reparses its final source480. There is no mutation path that can silently change the private parsed item vector to a duplicated arbitrary current vector.

## Error order, ownership and work boundary

Candidate REPORT.md:59-67 correctly limits the functional argument. Skipping an old check whose result was necessarily Ok does not change which unqualified set's InvalidRelationship is returned first in the unchanged map iteration. The predicate adds complete metadata comparisons and a counter scan, with no new Result channel or retained graph state. It does not replace allocator, scheduling or panic behavior with a universal source-level guarantee.

The graph phase has one immutable self borrow. No owner or reference outlives it, and no mutable current set can be introduced concurrently through a safe alias to these concrete String/vector fields. No new Arc, Weak, buffer, proof object, flag or capacity is introduced. `Relationships::to_xml` at488 STILL executes its own validate_ids489, then existing raw-source preservation490-493 or normal writer. The report explicitly keeps that second real check. Its old parse/rebind/next-ID/source semantics remain.

Avoided HashSet construction/insertion in one graph-loop check is a meaningful prospective work unit. Complete String equality/counter scanning, all remaining HashSets and writer work still exist. No constant-time, allocator absence, RSS saving, causal bottleneck or ordinary release measurement is established. Test-only OPC counters would not automatically instrument a Python binding's release dependency.

## Shared consumer audit

| Actual reach | Assessment |
|---|---|
| Eligible in-memory reread | package.rs:337 preserves its real unmodified baseline precondition. validate_graph369 still runs every other identity check. Content-type/relation serialization, changed/retyped XML character checks428 onward and metadata reparse remain. Neither source receipt nor bare successful open replaces them. |
| Full serialization/ZIP | serialize718 calls the SAME validate_graph719, then current content-type/root/part relationship writers, sorted part/entry identities and forbidden-character checks. write_to303 still prepares serialized entries before constructing the ZIP writer. This proposal therefore changes work on this shared path too, not just PPT in-memory reopen. Candidate REPORT.md:42 and137 discloses that scope explicitly. |
| Signature creation | signature.rs:190-199 calls validate_graph195 BEFORE certificate/key material parsing. The candidate retains root/full unqualified part-ID checks there, so an actual duplicate still precedes signing-material errors. All later signature/opaque/policy checks remain independent. No signing API/policy permission follows. |
| Word | Actual `crates/rdocx/src/document.rs:28005-28019` uses package.reread on both source-qualified save-comparison sides or actual write_to fallback. Actual reopen at28572-28587 likewise uses reread or write/read. Ordinary Word save/sign methods also reach these OPC producers. These are affected functional consumers of the shared leaf, despite the F299 story name. Future implementation scope must qualify them, not claim PPT-only isolation. |
| PPT | `crates/rpptx/src/lib.rs:8145-8155` keeps current Parsed/no-Parsed reopen and real ZIP fallback. checked_commit8164 retains independent debug whole-ZIP reference. commit_owned_parts8109 still forces selected retained root XML and observes signature invalidation. Shared local uniqueness does not alter any of those producers. |
| Ordered/no-hit replacement | PPT try_replace_text6243-6249 and try_replace_all_expected6256-6282 retain staged_package(false), ordered cascade/count mismatch behavior and publication isolation. Local relationship uniqueness cannot replace current modeled writer/Field/source admission, which the report leaves unchanged. |

## Larger authority remains unclosed

Candidate REPORT.md:81-107 and131-139 retains the right boundary. Existing package test3293 proves a successful read can still have an owner `/` whose emitted `_rels/.rels` role collides on write. Retyping checks3331 onward prove same payload Arc does not establish current XML-character classification. These are source carriers, not new executed passes. No successful Relationship parse or is_as_read result discharges either invariant.

PPT Parsed exact part allocation/record/relationship/note guards, changed-part Field scanners and authoritative Field rescan errors remain distinct. Presentation::validate and validate_relationship_scope at PPT lib.rs:21728 still inspect actual references/targets/report policy. An independently parsed set installed under another owner proves uniqueness only, not relative target ownership. Unknown source, signing, retyping, malformed model and unsupported relationship shapes keep their complete current validation/fallback.

The candidate does not supply a general operation-to-changed-graph/Field/source/error table, persistent immutable per-entry authority, a changed-slide-only validator, bounded allocator/address sequence or full B/C approval. It requires a later finite test/body/count/artifact roster and explicit shared Word/PPT/serialize/signature applicability before implementation. Its stated HLD04/HLD12 impact is for this leaf, not a replacement for the whole F299 HLD worklist.

F295's actual provider, original issue389/403/catalogue protocols, F286 exact mandatory/equivalence/held/history/calibration/RSS and preserved28-ID/302-byte failures, all final installed/schema/native/hash/WASM/package/typing and consolidated timing gates remain pending. No new public map choice, dependency edge, budget, carry, source waiver or implementation lease is approved.

End of this bounded independent review pass.
