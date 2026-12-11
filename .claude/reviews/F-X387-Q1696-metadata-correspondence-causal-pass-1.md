# F-X387 Q1696 metadata correspondence causal pass 1

Independent read-only causal assessment. No F387 product authorship. This is not approval of a repair mechanism or a full working-tree gate. Findings: 1 defect, 0 smells, 0 nitpicks.

## Source and evidence boundary

The governing sole approved plan is SHA-256 `6d0c58a3121eb886c1646f1148d80232671d23f288c0467ce98cd33375fd6e27`. Source28 is the frozen worker comparison `98f82b62aebe4fbebb19369070e1d71316368faf54c89e607a25329e64d9a7af`, with progress `8c71686bc0dd837d6727d65446c6e4aba38a2deb8c66d8229babaabbc25d4f36`, against worker Base `bef4ff6611bfc0061a78ea66673a30f44b55496e`. Source citations below refer to that worker's `crates/rdocx/src/comparison.rs`, not the live Root comparison. Current worker bytes match the frozen packet. All 20 source packet members authenticate against MF `7046aff7cb6372b1be550244211044a2f161e3421aa47f9fd92e160ad26a2e28`.

All 80 sealed execution members authenticate against execution MF `525cfb432df5fce64eee3d5a8ad0858b000ee09886b43432494e7d964edb254f`, with execution handover `b91c84b6d015aff59055a080abe1a407226770d20df3651cf1e5eab86d47d503`. RUN18970/tool28372 ended with outer exit 1. Versions, CHECK, fresh LIB and exact positive catalogue passed. The Mixed body failed. No commands were rerun in this assessment. Source28 preparation's earlier uncompiled state is superseded only by that actual execution, not by a new acceptance claim.

The separate normal source-fact packet's three members authenticate against MF `2e12d42944f08b19f4e58a935d6d29e45eb5ed66cebe25ea5510bf8c6e3975be`, handover `633166cd4ec8489ba0c283343792990cb7537b4d8986c9c48d53e4e7655d2234`. Its source facts were checked against actual source. No later design proposal was reviewed or approved. Q1696 registration agrees in `docs/sprints/CURRENT_SPRINT.md:10112` and `docs/sprints/BACKLOG.md:9209`.

## Defect

### D1. Cached control qualification has no complete correspondence to the canonical content-metadata destination

The metadata writer inserts `field_records` only for the direct Field currently visited by `SourceMetadata::run`, at `comparison.rs:13700` and `comparison.rs:13710`. Its sole `field_control_records` insertion at `comparison.rs:13721` uses that same direct Field address. The surrounding modeled paragraph/table/control walkers do not traverse a Field's cached-result tree as an additional metadata tree. In particular, control-child recursion at `comparison.rs:13939` reaches modeled children, not cached Fields inside a Run's Field value.

The guard representation does recurse. `GuardProjection::run` recursively creates cached Field keys and result paths at `comparison.rs:16320`, and display qualification independently recurses at `comparison.rs:14872`. The collector uses these keys but requires an actual occurrence at `comparison.rs:16621`. Its default metadata tuple at `comparison.rs:16630` does not establish authority. If a cached guard has qualified controls without an actual metadata record, the collector explicitly marks it pending at `comparison.rs:16636` through `comparison.rs:16654`. Its control-cell mapping comes only from that same key's actual `field_control_records` at `comparison.rs:16663`. Reconciliation rejects pending targets at `comparison.rs:9181`.

Consequently, merely making a cached qualifier produce sites cannot complete this pipeline. For a cached-only key, it exposes the missing-record refusal instead of providing a genuine destination. This is a necessary correspondence gap in the approved cached-result/control support, not a request to weaken that refusal. The approved metadata carrier must protect the independent content-metadata facts as well as display facts, as recorded in `.claude/plans/F-X387-design.md:786`, and the actual source-owned creators and descendant carry remain required at `.claude/plans/F-X387-design.md:3265`.

Actual Source28 also demonstrates the unresolved public outcome. The nonnested case succeeds. Nested case1 reaches checkpoint8823 with direct0, representations1, cells1 and no pending flag. Its sole reached target is root Field0/result depth0. Its owner path is a strict prefix of the claim's longer path, whose retained result route has one step. Owner equality is false. Slot/span comparisons are unreached. See `.claude/scratch/F-X387-Source28-native-preparation1-20261130/EXECUTION-HANDOVER.md:11` through line17 and the actual unchanged `result.unwrap()` at `comparison.rs:42874`. The root cell exists. This failure does not establish why the missing direct cached representation failed to join the index.

## Canonical cell and authority requirements

The existing destination is substantive. `qualified_channels` at `comparison.rs:12909` requires complete selected-control coverage, preserves the nonpayload legacy remainder and emits each payload with its existing `control-domain` and four pieces. `SourceMetadata::run` at `comparison.rs:13712` records those payloads into the owning GuardItem's `field-control` vector and retains the actual site-record-to-cell relation. This aggregate representation must not be duplicated or discarded to create a nested match.

Control qualification already encounters both the actual physical control and its actual modeled Field owner. At `comparison.rs:14646` it matches parser path/start/end to the retained original control. At `comparison.rs:14660` it uses `node.field` to select real model coverage. Typed and physical nesting must agree at `comparison.rs:14713`. The resulting site nevertheless belongs to its current projection origin and aggregate display domain at `comparison.rs:14755`. That owner/domain is not interchangeable with a nested owner's local domain.

The publication claim separately retains the real selected owner. `record_field_control_policy` checks role, story, paired domain and current origin membership at `comparison.rs:34675`, then derives the claim address from that owner and retains the actual control record at `comparison.rs:34694`. Prepared descendant binding transfers a real captured occurrence at `comparison.rs:19409` and source facts at `comparison.rs:19558`. These facts provide no normalized metadata cell by themselves. A claim's nested path must not be rewritten to the aggregate root path.

The minimum closure therefore needs all of the following, with a concrete mechanism independently reviewed before implementation:

- Actual same-operation nested occurrence, constructor/parser and model-owner proof for the selected physical control, preserving role, story, owner path, slot, part coordinates and local domain. Pointer lookup, equal bytes and path-prefix ancestry cannot supply this proof.
- A checked correspondence from that exact nested control to the existing aggregate site, canonical GuardItem/cell and aggregate domain. Preserve actual cursor/width, complete four-piece payload and every nonpayload fact. A second fact vector or default tuple is not an equivalent destination.
- Strict direct-owner proof for the claim, complete display representation handling and exactly one canonical metadata cell. Current exact owner comparison at `comparison.rs:9710`, old-cell verification at `comparison.rs:9769` and `direct/representations/cells` guard at `comparison.rs:9788` protect distinct obligations. Do not remove one to satisfy another.
- Owned or properly bounded borrowed lifetime through collection and staged reconciliation, complete rollback and old Result order. Reconciliation currently stages replacements before committing at `comparison.rs:9818` onward. Account actual retained paths, indices, Arc copies, metadata visits and failure prefixes at their real sites, without new Source permission or allowances.

A concrete proposal must show whether those existing proofs are actually available and disclose any changed carrier, call boundary or traversal. This review does not select an unexamined bridge or recursive metadata implementation.

## Unknowns and discriminating qualification

The earliest cached candidate decline remains unobserved. Qualification has multiple conservative exits, beginning with absent occurrence/association at `comparison.rs:14881`, followed by producer/parser/model and coverage checks in `comparison.rs:14585`. The collector may also drop a missing occurrence. Actual pending0 does not identify any one of these paths. It does show that the explicit missing-record pending branch was not the reached cause in this execution. No additional dynamic cause is inferred.

Retain the original nested Mixed fixture, ordered three-run/two-control diagnostic assertions, supported and opaque partners, both policy destinations and save/reopen requirements. A genuine closure must distinguish exact cached ownership from an equal-byte impostor, ancestor-only path, wrong role/story/slot/part/parser/constructor, incomplete coverage and absent correspondence. It must preserve root facts and one cell across aggregate and nested representations, ordinary direct cases, missing-proof fallback/refusal and atomic failed prefixes. These are requirements for later qualification, not claims that unseen tests already prove them.

No additional correctness, panic, OOXML or structural defect is established by this bounded assessment. Smells: 0. Nitpicks: 0. The source-proved D1 remains open. Prior ten functional passes are applicable historical evidence only. Later nested assertions were unvisited in Source28, and full GREEN, resource, scoped, LOCAL and final acceptance remain unqualified. Return control for a distinct mechanism contract review.
