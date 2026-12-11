# F-X397, Q945 actual paired comparands, pass 1

**Reviewed**: Actual paired diagnostic packet F-X397-q945-paired-diagnostic-runtime1-20261125 in the active F397 worker, manifest SHA256 `49bc45a6f7a565ba2739edc452454a40e93ef79b1ee62d26a8a3fc2f7062c9c5`, all20 ordinary members. Read HANDOVER first, actual writer arrays/records and frozen9fd84 source. This is a source/evidence disposition, not runtime repair or full implementation review.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The paired proof omits the earned prospective owner context before classifying raw writer events. This is a concrete implementation failure of the continuing Q945 context requirement. No general namespace-matching relaxation is justified.

## D1, raw paired scan runs before the actual retained-owner context is supplied

`crates/rdocx/src/document.rs:27677`, `:27717-27718`, and caller ordering at `:29989-30005`.

The paired scan starts with an empty external scope and overlays only literal declarations. It then requires hyperlink_expanded_name to resolve EVERY Start/Empty element before even deciding whether it is a relationship-bearing class. The helper at `document.rs:4087-4105` returns None for a nonempty prefix without a binding. The current caller does not establish the unmasked retained-source/current owner association until relationship_query_namespace_owners, AFTER paired_relationship_query_changes has already had to succeed.

The actual borrowed538-byte writer images are logged at packet `BODY.stderr:3` and independently join the retained observed-before.xml/observed-after.xml. Their only changed interval is427..430, old to new in the qualified Word hyperlink r:id. Applied event `BODY.stderr:4` records the real body0/empty-path/hyperlink0 assignment and old/new pair. The opaque sibling at actual interval488..510 remains exactly `<x:opaque z:id='old'/>`. Neither writer image declares x or z anywhere. Thus the complete stream cannot resolve that opaque sibling from literal writer declarations alone, despite its real source owner having retained those declarations.

### First deterministically supported refusal

On these exact bytes, document/body/p/r/t and hyperlink element names resolve under the literal Word root. The only changed attribute is r:id under the literal relationship root, with the actual applied pair and current_ids=[old]. Equal x:lex is skipped by the changed-attribute branch. The ID replacement restores that header to the old literal header. The completed hyperlink is only queued for finite validation after the entire stream scan.

The next Start/Empty element is x:opaque at488. With no literal x declaration and an initially empty external frame, hyperlink_expanded_name necessarily returns None at `document.rs:27717`, and its ok_or_else produces the existing correspondence error before the later finite queue is processed. This is deterministic source interpretation of the captured real buffers. It is NOT an observed direct internal callsite: the actual refusal location at `BODY.stderr:5` is a core function shim, and neither failed-header/scope nor failed-normalized-byte diagnostic fires. Keep that distinction explicit.

Even bypassing this earlier refusal would not close the proof. The later finite_hyperlink_shell calls at `document.rs:27861-27869` receive the same incomplete parent frame. The captured root contains x:lex, whose finite attribute check requires its genuine expanded meaning. Ignoring unresolved prefixes, injecting conventional aliases or accepting a raw same-spelling opaque QName would waive the approved namespace contract.

### Small contract-consistent correction

Earn the ordinary unmasked source/current finite-owner association BEFORE the paired proof. Reuse the existing complete source-peer/current-peer relation and its ambiguity checks with each actual owner's prospective declarations. typed_hyperlink_owner at `document.rs:4383-4396` already receives prospective declarations at the actual owner boundary before explicit local shadows. The source/current association code presently later at `:27927-27978` supplies concrete operands and selection rules, not a license to match by text, old ID, count or ordinal.

Carry a private call-local association record with the actual validated current-owner range, selected retained-owner identity and its earned declaration/frame data into the paired scan. Apply that frame only at its proved owner boundary on both actual streams, then let each real local declaration shadow it normally. Unrelated owners must not receive a global union of declarations. Require complete unique source/current association, no duplicate/overlapping targets, raw non-ID/event equality, unchanged opaque bytes/meaning and the original finite grammar. Missing or ambiguous context still refuses. Do not change the general Source/Publication matcher, reinterpret an unresolved name as Word, or turn an unresolved element into an unclassified permitted opaque event.

After the pair proves actual applied changes, reuse that SAME earned association to build coherent value-only query opening/key/projection facts. Retain actual new IDs after replay, real sentinel collision checks and same-old-ID opaque inventory. This closes an operand ordering/handoff failure rather than needing another serializer, a new public API or relaxed namespace permission. Its exact implementation and all affected controls still need normal source review and actual qualification.

## Authentication and actual coverage

Authenticated all20 ordinary members and identical source8 pre/post maps. Independently decoded the two logged integer byte arrays and proved exact equality with the two retained observed XML files. Verified their sole three-byte old/new interval and unchanged remaining535bytes. Fresh LIB and one exact catalogue exit0, the original primitive body exits101 at its paired-proof unwrap. Query-image construction, replay/new-ID and later negative assertions remain unvisited. No saved executable was queried.

Read the earlier47-member batch HANDOVER and actual NOOP/EDIT stdout/stderr. Those six actual save failures have no raw before/after writer comparand records. Their concrete correspondence errors remain real, but this diagnostic does not identify their exact internal clauses or justify a separate normalization hypothesis. Existing closed-mask consumer PASS remains finite to its recorded fixture. No successful alias save, input/output ZIP, original alias18 union, mutation, scoped gate or final result is inferred.

## Smells

None found.

## Nitpicks

None found.

Only this canonical review file was written. No source, plan, progress or status changed. No Cargo, runtime execution, target, executable, controller or held/retired path was accessed. F398 proposal remains unchanged. Return to INT for the continuing Q945 normal disposition. Review ended.
