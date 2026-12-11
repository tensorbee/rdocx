# F-X296 immutable K/R lookup contract review, pass 1

Independent reviewer: Codex, scope_successor_design_review. Candidate author: s96_parallel_readiness. I did not author this K/R packet or its metadata companion. Prior scalar/suffix source work receives no new independent or runtime credit here.

Verdict: **0 defects, 0 smells, 0 nits** within the finite immutable lookup and call-local collision contract. Actual implementation, source compatibility, work sensitivity, full F296 and final source/memory/consumer gates remain pending. This review is not adoption or a provider completion.

## 1. Exact custody and actual metadata drift

Read the complete149-line REPORT, API_AND_PHASES, both metadata companion files, the current canonical contracts and actual package/relationship/Word/PPT load sites. All three candidate members and both companion members authenticate. Initial authentication found all10 pinned sources/contracts exact. The later guard ACTUALLY failed before any report write on F295 metadata. No product executed and no candidate pin was refreshed.

- Candidate MANIFEST: `817df08a164493e5c041e580b52f0497ac42effb9c4824c5bf3612c567cb6cfd`.
- Candidate REPORT: `1a4855a4d7f283549105c50e50594cf8a543aa8472553825c01286d807a95bc7`.
- API_AND_PHASES: `671deafc3cfc0bdbd2306aaf7631280bf8b153f0a97252cff89eba8451f0c204`.
- SOURCE_PINS: `c06c13a28bca76596415e91864a496da5e57580f17ed13730dca653691957635`.
- Companion MANIFEST: `a2c2d4a219b49b8564f979f61362c8f37fb0f1d477011f3adb918d86c1025305`.
- Actual package.rs: `886e30764dafd53ce1bb821de310ee7c3b44954fd25d7934d5f81b9866dba43d`.
- Actual relationship.rs: `5e07bc613aa50b30f9d5d8dcc1e599ca7fbde1bbfd7adc954ab65b9b4c5c6f80`.
- Current F296: `686b9708c5436f66a7819997f21f11ca566576cc2aebf7d76054e83acba63192`.

The actual failed final guard raised `AssertionError: .claude/plans/F-X295-design.md`. Captured F295 was32,569bytes/dfcc80beb4418657b143cda62033bf765c065ab3dd98df8e0b9bbf9d8082d2d6. Current F295 is32,648bytes/b705b060bcc707fd9475af0f35ba8910210d7789da689cd85dd94629b2adf855. Root identified its exact sole opening-paragraph replacement from draft-adoption wording to actual approved-design/delivery-pending wording. Reversing ONLY that known substring IN MEMORY produces exactly the old32,569-byte hash. That is an authenticated inverse reconstruction, not a retained original file or a new product execution. All other9pins remain exact, including all6product sources. The approved provider's actual implementation/scoped/integrated gate remains unperformed. No lookup mechanism, cap, dependency or prior protocol changed in this metadata edit.

The companion's earlier current/capture identities remain historical facts. They were not rewritten after this later drift. Only this private review report is written.

## 2. Findings

Defects:0.

Smells:0.

Nits:0.

## 3. Package normalization and exact original-key winner

Candidate REPORT.md:13-37 supplies one concrete immutable PackageLookup in existing package.rs, with the real package borrow and two vectors of owned normalized identity plus borrowed ORIGINAL String key. The public maps remain mutable between view scopes. Existing lib.rs re-exports the substantive view from its private package module. This is additive public Rust API even when doc-hidden, with ordinary compatibility/docs/package review, not a new Python option.

Actual `crates/oxml-opc/src/package.rs:898-912` computes part_identity(query), filters all qualifying current stored keys and selects min over ORIGINAL String keys. has_part_identity at:957-963 uses ASCII equality or normalized candidate identity. Its recognized canonical shortcut only bypasses a transformation which leaves that candidate unchanged. Therefore full normalized grouping has the same candidate set, and sorting `(identity, original stored key)` then lower-bounding identity selects the same old winner. An exact requested key does not override a smaller alias. Original distinct rows/values stay in both maps. Index membership does not permit later duplicate ZIP/graph acceptance.

Actual get_part/get_part_shared/contains_part at package.rs:544-558 and get_part_rels at:623-626 all select through that same deterministic key. The view returns the SAME selected payload, Arc reference or Relationships. An empty payload still exists. No key normalization, value clone or replacement relationship object is introduced.

Candidate REPORT.md:41-59 mirrors actual normalize_part_name at package.rs:1405-1423 exactly: literal slash split, ignore empty/dot, pop on double-dot including over-root, retain other UTF8 segments, prepend slash and use root slash if empty. ASCII-only lowercase matches part_identity, without Unicode folding, URI validation, percent decode or backslash conversion. Checked component reserve bounds the temporary borrowed segment vector. Checked path.len()+1 output reserve covers the extra leading slash of a relative path. Specified pushes remain within reserved capacity. These are source-equivalence requirements, not an executed normalizer/property test.

Construction decline discards the whole partial view. A query normalization decline calls the matching OLD package getter on the original owner, not None/false. A successfully normalized absent group returns actual old absence. This mandatory distinction in candidate REPORT.md:61-63 prevents optional allocation failure from becoming a missing part or a new document error. No path cap or source allowance is added. Old allocator/error behavior remains the fallback, not waived.

## 4. Immutable lifetime and real consumer phases

The return types at candidate REPORT.md:19-28 borrow the actual `'a` package, not identity String/vector storage. A returned &Arc is not an Arc clone. Dropping view metadata alone cannot allow mutation/move while a returned reference is still used. Existing public mutation becomes legal after relevant borrows end. No owner/epoch/history or self-referential index is retained. Source-bound compile controls still need to prove these intended signatures on actual code.

Word's selected interval at candidate REPORT.md:65-77 starts after validated_word_package_class at `crates/rdocx/src/document.rs:27365`. Actual main bytes, namespace facts, kept/hinted conditions, Source/current model parser and resolve_part's by-type/internal selection at:27367-27437 stay in order. Styles proof, notes/comments callbacks, parser propagated/default/swallowed differences, identifiers and LocalCellSource remain actual work. The lexical preparation block releases view and its resolve closure before the package move, returning owned parsed fields or original actual Arc clones. Glossary/identifier/Parsed full algorithms remain unchanged unless separately mapped. A remaining nested old getter is not claimed indexed.

PPT's selected interval retains signature invalidation/media/main relationship/type/external gates at `crates/rpptx/src/lib.rs:4105-4138`, then original property/layout/master/notes/comments/slide reader order. The concrete optional view is threaded through existing named private helpers, including required_part with its original MissingPart cause. Outside-phase callers pass None. Candidate REPORT.md:85 requires the view to be built from the SAME supplied package. A common lifetime alone does not authenticate package A versus B, so this caller invariant is substantive. Full implementation caller coverage and all-target compile remain due.

Parsed::same_bytes and typed record/Field reuse at PPT:1330-1397 remain exact stored-key/allocation/context checks. Normalized lookup is not their certificate. Original raw iteration, by-type first/ambiguity, graph/source/signature checks are not replaced. No complete loader work bound follows from the selected repeated phase alone.

## 5. Relationship view preserves exact first occurrence

Candidate REPORT.md:89-109 gives the concrete RelationshipLookup in already public relationship.rs. Its rows are borrowed exact ID String plus original vector index. Sort by exact ID then ordinal and lower-bound returns the lowest original ordinal among exact equal IDs. That is precisely get_by_id's items.iter().find at `crates/oxml-opc/src/relationship.rs:622-624`. Empty IDs, case, Unicode, rId01/rId1 and public duplicate IDs keep actual first-record identity, Type/Target/Mode and pointer. No numeric normalization or duplicate refusal is introduced.

Row keys are thin &String, not an undisclosed copied/fat-str key. View construction reserve is fallible and absence uses old lookup at the same actual site. Queries allocate no metadata. Same-owner mutation cannot coexist with the immutable borrow, and no index persists to become stale afterward.

The PPT main relationship phase at candidate REPORT.md:111-115 builds ONE optional exact-ID view for that actual owner near the old layout frontier. resolve_layouts at PPT:21611 keeps master order and each master_relationships.items SLIDE_LAYOUT filter in ORIGINAL vector order. resolve_master_records at:21575 keeps stored malformed Result and original order. Main slides at:4188 keep MissingRelationship, required type, reject_external, Parsed selection, parse, notes/comments sequence. Index construction cannot prevalidate later wrong/external relationships and change first error. Other owners retain old scans unless separately scoped.

## 6. Call-local allocation mechanism has exact old sequence

Actual allocate_id at relationship.rs:683-706 starts from self.next_id, uses min(items.len().saturating_add(1),numeric_space) attempts, formats each candidate and computes next_relationship_number before exact vector membership. Only numeric success updates next_id. Generated fallback keeps its original ordinal spelling and non-update behavior. new() sets1 at:153, while derived Default permits0. next_relationship_number at:981 preserves wrap/clamp. These distinctions are not simplified away.

Candidate REPORT.md:117-127 keeps the first actual old vector scan. A free first candidate gets no set. After collision, a fallibly reserved borrowed HashSet contains iff some current item has the EXACT ID string. Duplicate items may collapse for membership only, not first-record lookup. Because the vector is immutable during this interval, every substituted membership result and subsequent candidate are the same. Reservation decline continues the old loop with one attempt consumed, without repeating or skipping it.

The selected owned ID and next scalar leave the local set scope before updating next_id at its old success point. add/add_external still append at relationship.rs:640-664, and add_with_id's retain/push/counter behavior at:668-680 remains exact. Rebind/merge/raw source policy is unchanged. No manual reduced numeric-space test stands for u32 exhaustion. Call-local direct item changes are seen on the next invocation without any invalidation hook.

This mechanism can cost more for a single collision and optimizes no free-first repeated-addition loop. Actual set hashing/build/capacity, candidate formatting, first/remaining scans and full old output/continuation must be counted. Source membership correspondence is not a throughput, allocation or memory result.

## 7. Work and preserved original gates

Candidate REPORT.md:129-135 correctly includes owned identity Strings, both vector capacities, String capacities, normalization scratch and copied/lowercased bytes. Actual sort/query String comparisons remain. Relationship rows use reference+ordinal. HashSet logical capacity is not exact allocator buckets/control/slack or physical RSS. All metadata is operation-local and drops at its scope. No package/payload owner or hidden persistent memory-bridge endpoint is created.

Whole named reader phases must include optional construction/query fallback, unconverted nested scans and all real source work before improvement claims. Future Native cfg(test) hooks do not automatically instrument binding dependencies. Semantic success must precede actual old-work RED. The finite proposed cases in candidate REPORT.md:137-149 require real alias identity, reserve decline, borrow refusal, first duplicate IDs, default/wrap/continuation and Word/PPT first-error controls. Their names are not current test-list membership or runtime observations. Reservation seams and exact source/binary/controller custody remain implementation work.

The companion preserves the selected scalar L/suffix amendment and actual F295 approval without claiming provider execution. K/R adds no full-call F295 prefix campaign, cap or new elapsed criterion. Original L limits, complete catalogue protocols, Source/Field/private state, F286 known failures and final equivalence/history/calibration/RSS, ordinary final consumer/hash/typing/schema/SDK/native/WASM/package and consolidated numerical protocols remain unchanged. All scoped/final implementation gates are still due.

## 8. Handback

No product/parser/source operation, compiler, prototype, import, allocator query, build, test, serializer, native tool, runtime count/timing/RSS or external write occurred. Only static reads/hashes and the documented inverse metadata check were used. Candidate and canonical bytes are unchanged by this reviewer. This bounded source-contract pass ends with the private report and returns control to Root.
