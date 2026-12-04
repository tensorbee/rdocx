# F-X387 Source113C applied microscope pass 50

**Reviewed:** frozen Source113B-to-Source113C properties.rs delta, two diff hunks, and its frozen packet.
**Verdict:** 0 defects, 0 smells, 0 nitpicks.

## Basis and scope

This is an independent applied source review. I did not author Source113C. The reviewed packet is .claude/scratch/F-X387-Source113C-copy-order-20261203/:

- HANDOVER.md, 4949 bytes, SHA256 dc3e472e5a4a41b946a5b3f63bf126206171d4aded2b2ba33e183dd334b8fa2e.
- MANIFEST.json, actual top-level dictionary of 25 member records, 3233 bytes, SHA256 a1141275271534e80d33eddda10a5cd38b556b01160e6d98d04174f495e8f02b.
- properties.FINAL.rs, 489422 bytes, SHA256 d81c5d2f64a24e29d5dbc00c5e576c4abb959b22de64dfaca603122afb78c21a.
- progress.md, 406923 bytes, SHA256 e5a3079925faae75afb60e6fe720e4fba110e4e0050424f4591455717b41e7a5.

All 25 manifest member sizes and hashes match. The packet's canonical.md is the exact acknowledged 1518209-byte 98f68aeff7bfe5ab62920de3998de412050f330b94da17449ff5b29186acd70c epoch. Root reports a later Native-only helper/test projection clarification after the lower lease ended. This audit uses the frozen lower contract and does not inspect or qualify that later Native work.

The approved bounded copy contract is unchanged. Native comparison.FINAL.rs remains the frozen a1abbb52 Source112B image. Only frozen packet/source data were inspected. No source, scratch, plan, progress, status or controller file was changed. No compiler, formatter, executable, target query, runtime/controller import or process probe was used. No held or inflight worktree was inspected.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Ordering and identity assessment

The implementation collects each genuine original node index and actual mapped current range into a concrete temporary occurrence vector before assigning any current node index. It does not reorder an already populated node array or invent associations from payload equality. The existing sentinel and optional generated frame are created first. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2953.

The sort is current start ascending, current end descending, then original index. Each actually reached comparator component is counted. This places a real containing ancestor before a descendant sharing a start, and keeps disjoint siblings and repeated whole copies in output order. The adjacent pass rejects equal full mapped ranges, so the original-index tie-break does not choose among ambiguous occurrences. sort_unstable_by introduces no dependence on equal-entry order because equal full ranges are refused before construction. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2971 and .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2981.

The ordered consuming pass assigns each current index once, then grows nodes, qualified fields, qualified items and associations together. Source partition selection and current paths are built against the actual already established current parent. Node capacity remains charged before either sidecar can shadow its baseline, preserving Q2215. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2985 and .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:3163.

This supplies the current-tree preorder required by both existing consumers identified in the contract: the source-route parent stack and contiguous constructor subtree swapping. It repairs the demonstrated original-major two-copy interleaving without weakening either consumer's validation.

## Preserved checks and source boundaries

The existing open reader p/r scaffolding remains skipped rather than enrolled as a complete emitted node. Other unclosed mapped nodes still refuse. Whole closed coverage remains required before original-parent and current-parent proofs. Existing run closure, namespace-child and selected whole-root exceptions are retained at their actual source-bound frontiers. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2988 and .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2998.

I compared the old consuming body from the closed-node decision through its original payload-copy loop against the new body. Disregarding indentation and the removed outer range-loop brace, its nonwhitespace content is exact. Thus the repair preserves the original closed/covered checks, source-parent search, run proof, actual parent containment, namespace-child condition, actual opening coordinate, original clone, path/partition creation, aligned capacity charges and opaque payload checks.

The later parent reconstruction, child ordering, namespace rebind, qualified association/item transport and chosen-source machinery are unchanged. No new parser, source acquisition, raw payload inference, fallback, duplicate selection, public API or allowance was introduced.

No additional correctness, tie-ordering, source-binding, namespace, partial-copy, panic, structural or old-error finding was established in this bounded source delta.

## Work and test preservation

The real temporary Vec header is charged once using its exact concrete type in checked metadata.fixed_storage_bytes. Collection observes actual original entries and actual mapped occurrences. Each actual exposed vector growth, comparator component, adjacency inspection and consuming occurrence visit is charged at its executing seat. Failed-prefix returns retain these costs. The preexisting residual and node-versus-sidecar units remain separate. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:2955 through the collection, sorting and ambiguity checks at line 2983.

The sole test-module change is the approved additional size_of::<Vec<(usize, Range<usize>)>>() term in the existing fixed-header ownership assertion. It describes the real new temporary object, not a measured passing total. The fixture and every other assertion remain unchanged. See .claude/scratch/F-X387-Source113C-copy-order-20261203/properties.FINAL.rs:9445.

In particular, all nine whole LIB9 bodies retain their exact source apart from that authorized header assertion. Healthy one/two copies, source offsets, selected Start ordinal 2, complete expected cores, namespace variants, mutation checks and partial-copy refusal tails have not been shortened or replaced.

## Packet preservation

I applied both SOURCE.inverse.diff hunks in memory with exact context/deletion checks. They recover the 488599-byte Source113B 50d3ff75 beforeimage byte-exact.

The actual tracked before/final dictionaries both contain 7109 records and differ only at crates/rdocx-oxml/src/properties.rs. The progress beforeimage remains an exact prefix of progress.md. The packet preserves the 355-source, configuration/HLD and index/mode evidence and the unchanged Native image. These are frozen checkpoint observations, not certification of a later moving tree.

## Remaining qualification

Source113C remains UNCOMPILED and UNRUN. Root60501/cdaffe belongs to Source113B and retains build 0, CAT9, eight passing and one failing whole bodies with zero ignored. It does not qualify this repaired source.

The first failing copy iteration and fixture variant remain unprinted. No extra runtime is required solely to establish that historical operand before this source assessment, since the two-copy ordering invariant is independently demonstrated. Current success still requires actual compilation and all nine complete whole bodies, including every previously unvisited tail.

This clean applied review clears only the bounded source review. It does not claim a healthy-copy runtime result, automatic Native cure, provider/LOCAL completion or any final gate. This pass ends with this review file.

