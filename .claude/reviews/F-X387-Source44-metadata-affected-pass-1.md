# F-X387 Source44 metadata affected pass1

**Reviewed**: the complete Source43-to-Source44 properties.rs and comparison.rs changes,150682-byte and133279-byte unified diffs, against canonical Q1749/Q1760.
**Verdict**: 2 defects, 0 smells, 0 nitpicks. D1 is already registered Q1766. D2 is an additional accounting finding for Root assignment.

## Binding and independence

Read HANDOVER, IDENTITY and implementation notes first. Authenticated all26 members of `.claude/scratch/F-X387-Q1749-source44-20261201/MANIFEST.json`, SHA-256 `9ab476ef10c5bc8d6414747a7c06b8752f3a4fcda91ef05b493d6ca6deef2304`. Canonical Root plan1014789 bytes is `0d70de8ff127513617a650d39a85f7058c2195daf371faed52af42a01988f2b5`, including adopted dual ancestry. The historical worker plan is distinct and supplies no replacement authority.

All7109 current worker file hashes and modes match the after inventory. Exactly the two declared source files change from Source43. Configuration and worker HLD5 match. Both complete diffs and inverse diffs regenerate exactly from the frozen images. All24 lower and288 Native function hashes in both epochs were independently rehashed at their recorded source positions. The291 lower and802 Native caller/work census entries match their exact frozen source lines. The105 old work-field names/types remain, with precisely the three declared numeric additions,108 fields total.

Source citations use the frozen AFTER-properties.rs and AFTER-comparison.rs under their original source paths. Properties after hash is `53b738efcca35ccd42be58ea435808dc8265a45ec330f37886417df95b87c1d8`. Comparison after hash is `7cb1e0f96f2b75a4740652fbbc5fa76c14e01331a6612b7605b7b685733e1bac`. Progress is `00dcc407c8bccdf51ae77c6e8adbc5de08db1bbfc9617d26dc31eadc30b4a0e1`.

I authored none of this implementation or its directed Rust controls. My earlier Q1749 contract review does not substitute for this applied review. Source43's earlier affected review remains inherited context, not a runtime qualification of Source44. Only this report was written. No Cargo, Native execution, controller or target inspection was performed.

## D1. Q1766: emitter output transport has inconsistent tuple arity

At `crates/rdocx-oxml/src/properties.rs:4809`, field_residual_emit_node still declares output as the original two-element control/metadata tuple. Its body destructures three elements at4817, and the migrated partition caller passes three at4780. The intended optional capture operand is therefore absent from the actual declared callable shape.

Root separately ran the authorized exact-source CHECK and reports Cargo101 with outer1. I read its CHECK.stderr, which records the corresponding two E0308 diagnostics for lib and repeated lib-test compilation. No upper Native qualification was reached. This is the existing Q1766 compiler finding, not a new issue family or semantic RED.

Repair the declaration and complete its actual recursive/caller closure in a normal remediation phase, preserving the separate old emission result and new optional work observer. Formatting success did not resolve this type mismatch.

## D2. New metadata work is both omitted and double counted

The approved plan requires actual view/index/route/binding operations and storage growth at incurrence, including a prefix before later failure. The new implementation does not yet satisfy that invariant.

At `crates/rdocx-oxml/src/properties.rs:2407`, emission_nodes pushes its initial sentinel into a fresh nodes Vec without observing that allocation there. The optional frame push has the same delayed treatment. Each later projected-node push does observe its growth at2616. After all subsequent fallible work, line2821 then charges the entire final nodes capacity from zero again. Any growth already observed at2616 is billed twice. Conversely, an earlier None return loses the unobserved initial allocation. This is not allocator-overhead uncertainty: it is the same concrete Vec capacity in the explicitly promised logical capacity unit. The existing four-element lower control literal produces sentinel plus four source nodes, so it is a concrete shape requiring more than the initial node capacity rather than a hypothetical future consumer.

The visit omissions are also source-visible. next_view's actual covered-range search at `crates/rdocx-oxml/src/properties.rs:1953` performs no per-visited range observation, while the analogous close_run coverage search is explicitly observed. emission_nodes repeats an unobserved coverage search at2488 and its reverse original-parent search at2504 performs actual path/index comparisons without the promised route/emission visit updates. Item-to-association searches at2728 similarly execute inside actual child loops without corresponding per-association accounting. Charging an enclosing node visit does not measure these variable-length searches or a failed prefix of them.

At `crates/rdocx/src/comparison.rs:24189`, bind_field_clone performs new readonly-view lookup and insert/remove operations without readonly binding observations or capacity-delta observation for a growing insert. The new domain and control operations at24193 and24200 follow the same pattern. Cloned values observe some actual Arc/storage copies, but that does not account for the map operations themselves. The lookups/removes execute even when no alias value exists. The introduced insertion helpers elsewhere explicitly observe map visits and growth, making the gap local and concrete rather than a request to invent a second accounting policy.

Complete these actual producer observations using the existing work schema. Observe initial capacity and each later growth once, before any later failure, and observe reached coverage/association/map steps where they occur. Do not add a success invoice, reset live work, change product Results or introduce a quota. Extend the existing directed work carrier to discriminate initial allocation, subsequent growth, failure prefixes and absent/present alias operations. A positive aggregate or invalid=false alone cannot prove the primary units.

## Other affected requirements assessed

No additional semantic, panic, OOXML or structural defect was established beyond D1/D2 in this bounded source assessment:

- The two selected scanners receive optional observers only after their mandatory old event work. Complex marker attribute errors precede delivery of the offending event, and the unchanged outer end-marker stop does not read a suffix to finish metadata. The simple fldData reader continues its old EOF traversal. Ordinary consumers pass None. The capture owns no Reader, FieldSource, Field or allowance.
- Captured names, decoded metadata attributes, declaration layers, node scopes, closed flags and selective lexical metadata payloads remain structured. Ordinary residual parsing and capture share classification, attribute and emitter bodies. Unknown payload lookup is restricted to a retained authentic interval and missing payload marks observation unavailable.
- Copy views use real ordered pieces, generated insertion gaps and checked earlier-view references. Repeated copies retain distinct edges. Actual Run split boundaries have their separate close_run proof. A generated paragraph frame is attached only after the existing wrapper output. Required missing/open/cross-boundary correspondence cannot become a complete empty metadata receipt.
- Current-view node/range observations remain separate from chosen-input forest/closed/routes/copy edges. The chosen Native route uses the shared normalization core and does not substitute typed routes or a fictional original paragraph frame. Real simple Field root exclusion remains conditional on its actual selected node. The containing Run meaning remains separate.
- SOURCE selection uses actual scanner/copy/domain associations. Held TYPED metadata is captured independently from the actual original/edited CT_Sdt values. Physical source permission, old Field projections and PendingControls remain separate. No INPUT enrollment or F405 bypass is applied.
- The actual root-restoration handback is recorded after its old successful restore, separately from retained original child metadata. Missing or contradictory observations remain unavailable. Recording follows the existing property, child, restore and leaf-shift Results, before the old physical-policy recorder's permission early returns.
- Both roles survive the prepared-owner frame. The new expectation family participates in marks, rollback, inner successful handoff and scoped alias save/restore. Reconciliation constructs immutable stages for both policy families before installation. Complete target facts and chosen route/domain correspondence remain required, with no value-only neighbor selection or typed fallback for missing SOURCE.

These observations are static assessments, not claims that the controls reach supported positives or that any runtime path passes. The new direct lower and Native blocks preserve their original carrier assertions and add current/chosen, repeated-copy, missing physical projection, old duplicate-marker error and public metadata-only save/reopen checks. All remain unqualified on this source. In particular, a setup refusal or compiler101 is not a successful metadata-only publication or a semantic RED.

## Limits and disposition

The source packet accurately leaves INPUT, Q1709 receipts, HLD5 application, complete working microscope, current lower/Native and installed work/lifecycle qualification, full LOCAL and final sprint gates pending. Those declared separate obligations are not manufactured incremental findings here. The fresh CHECK confirms D1 only and does not decide D2 or the unrun semantic matrix.

Remediate Q1766 and D2 separately from this ended review, then perform an independent affected pass on the actual corrected source before claiming a clean implementation. Defects: **2**. Smells: **0**. Nitpicks: **0**. End of review pass.
