# F-X381, applied product source review pass 2

Result: 1 defect, 0 smells, 0 nitpicks. Pass1 D1, D2, D4 and D5 are closed at source assessment. Pass1 D3 remains open for the namespace-context case below. No compiler or runtime approval is implied.

## Defects

### D3, opaque envelope equivalence drops QName namespace context

`crates/rdocx/src/field.rs:10387`

The new envelope interpreter discards every xmlns declaration at10387-10390. Element and attribute names are expanded, but non-relationship attribute values are retained only as decoded strings at10413. The comparison therefore cannot distinguish equal QName-valued opaque attributes whose prefixes resolve differently under the two actual envelopes.

For example, two modern roots can both retain `mc:PreserveElements="x:opaque"` with the same actual MC namespace and root name, while source x resolves to urn:source and destination x resolves to urn:destination. The row-stripped envelopes have equal expanded events under this implementation. There need not be an actual x element or a relationship occurrence to expose the difference. An unknown producer attribute with value x:Type has the same issue. These are namespace-context differences, not a request to reinterpret arbitrary producer metadata.

fragment_modern_envelopes_equivalent accepts those events, and import_fragment_modern_comments at10730-10744 then appends into the existing destination while preserving its different envelope. That silently drops the source root payload's meaning rather than proving the approved exact equivalent preserved envelope after namespace closure. The approved conservative root boundary is at `.claude/plans/F-X381-design.md:183`. The original pass1 D3 invariant requires real retained-root authority, which includes effective XML context as well as relationship owners.

Retain or conservatively compare the effective namespace bindings needed by retained opaque payload. Refuse an unproved merge rather than assuming opaque attribute values contain no QNames. Keep the actual relationship-graph proof and supported fresh-root path. Add same-binding positive and changed-binding negative partners with identical literal QName values and actual unchanged destination/held/source state on refusal. The current six root-relationship partners cover targets and missing/ambiguous edges but do not cover this namespace-context distinction. This is source-established and has not been executed.

All production citations above refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x381-codex`.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Closure of prior findings

Pass1 D1: the selected graph now compares each selected paragraph identity with the case-normalized unselected physical definition inventory before constructing selected parent/terminal maps at `crates/rdocx/src/comments.rs:4613`. This covers both terminal and nonterminal parent keys and leaves strict None callers unchanged. The three distinct/terminal-alias/parent-alias controls retain a healthy positive, require the actual ambiguity refusal and assert source/receiver preservation. They are authored controls, not executed results.

Pass1 D2: modern source acquisition at `crates/rdocx/src/field.rs:10773` first borrows the actual current related_source associated with the retained storage Arc. It clones the operation-owned Source without consuming the entry needed by a same-part destination. Only the existing writer fallback is used afterward. That fallback and final publication keep their original operation owner. Actual new storage/Source registration remains in the existing publication path. No byte equality, fabricated original Arc, new permission or quota is used.

The new cfg(test)-only template helper constructs the real evaluation and uses production preparation, import, composition and publication seams for two copies. Before copy2 its Source branch checks that actual current modern storage has a related Source and no frozen-original fallback. It retains original owners and appends the real imported blocks. Both Source and Bytes use the same fixed final graph expectation. The helper's final explicit ownership check is test qualification, not a new production finalizer or F407 policy. Its modern graph checks prevent an empty relationship iteration from supplying the sole success premise.

Pass1 D3 relationship portion: fresh-root references now go through the actual modern owner's existing copier and General/rich policy. Missing or duplicate directly used root relationship IDs refuse. Root relationship edits compose with selected-row edits in simultaneous nonoverlapping original ranges, and unselected rows are removed without donating their relationship references. Existing-root equivalence resolves each relationship occurrence under both real owners, compares type/mode and actual referenced payload/content type, follows retained relationship graphs with cycle termination and checks unsafe embedded target renaming. The root-resource controls retain unrelated destination users and distinguish General external support from rich refusal. The remaining defect is the independent namespace context above.

Pass1 D4: every new container root/row/end coordinate includes story_xml_source_displacement. Fresh-root relationship edits parse a BOM-free view and rebase to that same original frame. Qualified row spans, retained root bounds and operation Source slices now share actual byte coordinates. The ten fixed controls cover BOM/no-BOM source, nonempty destination, self-closing destination and destination BOM, with fresh-container partners. Source-derived composition and the existing self-closing expansion preserve the retained byte prefix. These controls remain uncompiled and unrun.

Pass1 D5: fragment_modern_comment_parts now establishes the actual selected source graph and nonempty selected modern demand before destination ownership/durable checks. Zero selected ordinary comments, absent source modern parts and selected legacy comments beside complete unselected modern rows retain their early return. Source acquisition and modern publication remain after that returned part list and the complete older import prefix. Three inactive partners include an unrelated malformed destination and assert that its modern bytes remain exact. No synthesized modern part fills an absence.

## Preserved full contract and evidence limits

The source2 manifest has30 members and independently hashes to `82d3a8a756b63ba5f06df8007eb0795eea4de873039026b9b630bb65c9ea674c`. Every payload size/hash matches. All355 current source and30 current configuration guards match. The four actual afterimages are comments8a793f33, field4d23d9fa, document2cb1c07c and template4d32dfb9. Their beforeimages exactly match the reviewed Source1 identities. Other351 source members and configuration remain unchanged. The governing sole plan remains1673edf5.

The complete current diff remains the same selected modern transport story. F378 supplies actual selected definition order and one completed paragraph allocation map. Qualified original rows, simultaneous paraId/durable/relationship maps, source-order allocation, existing versus fresh containers and actual source/destination owners retain their assessed policies. Existing strict graph callers retain None and their old error domain. Selected modern work remains after older importer Results and inside the candidate transaction. No public signature, new module, trait, parser framework, Source role or allowance is introduced.

The new envelope interpretation and relationship closure add actual ordinary scans, buffers and graph work. Source-producing composition still uses the owning operation and existing checked publication. Those static paths do not establish actual resource counts, capacities, thresholds or failed-attempt behavior. New allocation, current-source lifetime and success/refusal work remain subjects of the original required runtime/resource qualification. No equal OPC payload is used as Source authority.

Each of the six new selectors is in the existing document test carrier and uses actual callable production or private evaluation seams. Their25 fixed partners cover the stated fixes and preserve genuine positives beside refusals. The document control fragment and cfg(test) template helper each occur exactly once, and independently removing them restores the entire respective Source1 file byte-for-byte. Original Native28/51, Python8, old helpers and the accepted Q1615 premise correction are retained. The new controls do not modify the failing original T/S input or hide its earlier frontier.

Q1615 remains a valid source-derived correction of the late-only observer premise. Actual original Source construction was not absent. The new physical Header assertions and this source's modern work remain unrun. Q1603 and the F407 draft supply neither an approved provider nor permission for GC, reanchoring, extra anchors, original-row removal or acceptance of invalid ownership. Original T/S contract reconciliation and actual runtime classification remain separately owned.

No new compiler/artifact/catalogue/body capture, fixed Native51, focused25 partners, installed Python8, restored sensitivity, Source/resource result, HLD update or scoped/LOCAL completion is claimed. All prior applicable evidence keeps its original source epoch. The original full working review, HLD, Word/schema, hash49, F286, CI, three-host SemVer and sprint/release gates remain due. Review ended without remediation or non-review file changes.
