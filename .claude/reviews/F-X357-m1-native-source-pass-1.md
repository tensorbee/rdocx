# F-X357, M1 and Native source, pass 1

## Verdict

Defects: 2. Smells: 0. Nitpicks: 0.

This is an independent source-only assessment of the sealed refinement7 proposal. I authored none of its lower styles, Native, M1 contract or implementation ancestors. The two defects prevent a clean source disposition. No source was changed and no implementation acceptance, application/build/body authority or whole-plan approval is supplied.

## Scope and authentication

P is `/private/tmp/s961-f357-m1-native-source-proposal1`. A is `/private/tmp/s961-f357-m1-native-source-author1`. Source citations below refer to P's exact AFTER subjects. The canonical plan remains draft, with its selected operational refinement7, genuine Root source-only direction and different clean contract assessment preserved in CONTEXT. The prospective assigned review path was absent before this report.

Read repository guidance, canonical workflow and microscope discipline, the sole F357 plan/progress, selected direction, independent contract report, both author/proposal handovers, CHARACTERIZATION, AUTHOR-NOTES, complete changed production/test hunks, relevant unchanged producer/caller/error contexts and all preservation/direction metadata. The human diffs contain1209lower and489Native lines. This is a two-file proposal with158owned hunk pairs, not a whole old Native transplant.

| Subject | SHA-256 |
|---|---|
| P/HANDOVER.md | `8a9517f4a7f04fa183872638780a1f11e2094b7966820083aa40f7bf36777193` |
| P/MANIFEST.json | `3172d928614a448c03bc78ee53dd9f4fd0036a58b1b981e2d71822092c439e4a` |
| A/HANDOVER.md | `4197d32c4bfe3045f4e37f132e6ccbcfcd7721569cbba211103358b2bcda4ada` |
| A/MANIFEST.json | `d962aeb84e211404af0c198cf6029abdbe8ec03f00fe5861c3370e805b793de6` |
| Sole current and preserved plan | `2b5ab8599502cafae3df1e7aaa56e208f1812cf2b94069b6d6b9098e32cc31e3` |
| Different contract review | `79b5adfd11b20571a293deabe4ebaefddfc990ce70bface01190def604b2b1ab` |
| Root source-only direction | `0a44d00e2202c4acf3e93a5e23d3b77109f298aa0dd8d9c45ebba38ab8c133fe` |
| Lower BEFORE,668375bytes | `7d21bc93bca259d3c044007783bb06be5fb2973511dacbf7f4afad2e8a5c65f1` |
| Lower AFTER,694051bytes | `d6fb87926d1a3cba937ec9fae42c66b999ec2a3b0be74cebf81376cde2b10c78` |
| Native BEFORE,4621396bytes | `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87` |
| Native AFTER,4639999bytes | `2f3364acdaf57012ad8ebf19f76d4c048c72b0908b9930fd9dc97c52ed447923` |

Independently authenticated all342proposal payloads/23directories and5554author payloads/190directories against current complete hashes, integer-nanosecond physical rows, single-link regular-file identity and exact membership. Both named root envelopes, HANDOVER.md and MANIFEST.json, are excluded from their payload tables exactly as declared and are separately hash-pinned above. No additional member, link, mode, size, timestamp or identity discrepancy was found.

All158pairs and316directions were exercised as metadata byte substitutions against the complete BEFORE/AFTER images and exact hunk payloads. Both entire inverse images matched. The lower has138pairs and Native20pairs. On the old test side the lower adds only its final four-function insertion. Native has only its new three-function insertion and the one reversible helper-call borrow. No old fixture, assertion or vector edit was found.

FINAL-SOURCE-GUARD2 records5476original files/146directories and a complete distinct preserved copy. Each original/copy file agrees on hash, size, mode and integer-nanosecond mtime, with distinct physical identity and single link. The current complete documentary copy is independently covered by the authenticated author manifest. SCOPE records exactly5474unchanged peers. I did not inspect the live Source or Target, so the guard's original-source observation retains its recorded author provenance rather than being presented as a new live census by this reviewer.

## Defects

### D1, compacting Native branches retain obsolete owners through new model construction

`/private/tmp/s961-f357-m1-native-source-proposal1/AFTER/crates/rdocx/src/document.rs:32608`

`/private/tmp/s961-f357-m1-native-source-proposal1/AFTER/crates/rdocx/src/document.rs:32627`

After append classification, a nonempty full or suffix omission plan makes the already parsed conservative model obsolete. Both branches nevertheless evaluate `work.read(...)` before assigning its returned Arc into `parsed`. The previous Arc remains owned until that right-hand-side model construction completes. The old conservative model and the distinct final/reference model therefore overlap even though the earlier model has no remaining use. The deletion Vec also remains in the enclosing changed-styles scope after its last compaction use at:32607/:32625, across later read/proof work and, for append, assembly/reread/equality.

This violates the retained lifetime contract at `.claude/plans/F-X357-design.md:248` and:437. It requires releasing the deletion list after compaction and dropping obsolete conservative parsed state before building a distinct normalized reference when it is no longer needed. The legitimate reference-plus-append coexistence needed for equality is a different lifetime and should remain. Full/append byte oracles and invocation counts can all pass while this extra retention persists, so the proposed eight schedules do not discriminate it.

Release these completed owners at their actual last-use boundaries before the new model growth, preserving no-deletion reuse, mandatory error order, real read/proof counts and the final reference/append equality. Add an observation that distinguishes that release order. This is a source-level lifetime/contract defect. It is not a measured RSS result, an observed OOM or a claim that an executed test failed.

### D2, inserting private owners removes the existing public plan's doc-hidden attribute

`/private/tmp/s961-f357-m1-native-source-proposal1/AFTER/crates/rdocx-oxml/src/styles.rs:299`

`/private/tmp/s961-f357-m1-native-source-proposal1/AFTER/crates/rdocx-oxml/src/styles.rs:451`

In BEFORE, `#[doc(hidden)]` applies to `pub struct StylesPublicationPlan`. The new private declarations are inserted between that attribute and the public struct. The attribute now applies to the private StylesPlanPhase enum at:302, while the public plan at:451 has no doc-hidden attribute. Its public methods at:2226/:2230 also have no individual hiding attribute, so the change unintentionally exposes the existing implementation-facing plan in ordinary generated public documentation.

The selected contract preserves the existing public boundary and does not select this documentation-surface change. Keep the attribute attached to its original public plan while introducing the private owners. This adds no new callable Rust method, but it does change the existing public documentation surface now. No rustdoc execution is needed to establish the changed attribute attachment.

## Smells

0.

## Nitpicks

0.

## Other assessed paths

No additional bounded finding was established in the lower fixed-owner and phase graph, model-borrow freeze, raw site/ordinal claims derived from existing source/extras vectors, closed-frame unit attempt, semantic-false retirement, checked geometry/rebase/view binding, or private consuming path through actual low-level compaction. The unit attempt is spent before the actual semantic helper at lower:1848, including false, rather than being renewed by equal output. Original success-only root-context code and its drop path remain in the real reselect call. The public selected-buffer/separate-Result boundary drops private work while the internal consumer keeps it through compaction.

The pending emission path returns the actual selected allocation and error before new root discovery at lower:2246. Subsequent recording calls are gated after pending failure while old writer bodies continue. The existing Allocation/Coordinates mappings remain distinct from the new private Phase to kind-only InvalidInput mapping. The proposed reserve test uses the existing real capacity-overflow hook, not environmental OOM. The kind-only representation assertions remain proposed tests and do not by themselves prove allocator behavior.

Native retains actual authored/source/model Arcs and borrows the conservative root-replay input. All four semantic proof producers and both unsavable retries use the conservative outer writer result. They do not consume an unused namespace plan or persist a new planning failure as Unserializable. The main publishing path still checks its separate lower planning result only after the actual conservative read/proof and unchanged append classifier. Native pending binding transport loses to that lower error at the stated checkpoint.

The four completion recipes have substantive actual read/proof/compact/assembly/equality operations. No-deletion branches reuse the conservative model/proof. Suffix-only compaction preserves the old source prefix/tail, checks crossing omissions and fit, advances revision without renewing the phase, then compares actual append reread against the actual reference. Styles package/model/cache installation follows the final checks. This is the styles branch boundary, not a claim that earlier relationship/numbering work makes no mutation anywhere in flush.

The four new lower functions and three Native functions are genuine source-proposed discriminators. Lower duplicate-unit injection re-enters the actual production close loop. Native normal/template schedules use actual staging/lineage consumers and eight declared literal whole-part cases. The Native pending flag establishes only typed transport and error precedence, not a coupled dependency allocator cause. Its compactor test seeds private read/proof state only for the isolated guard/copy check and cannot replace actual XML reader/proof evidence. Historical Base RED credit is not inferred. D1 names the missing lifetime discriminator specifically.

No new trait, generic, module, feature, quota, public Source API or generated-as-original authority was introduced. The new private methods implement actual phase work rather than forwarding-only abstractions. Namespace/attribute/escaping/opaque/source-order rules and old C0-C7 inputs remain unchanged within the byte proofs. This assessment does not establish a compiler/type/borrow outcome.

## Remaining qualification and disposition

Source application, syntax/type/borrow checks, strict diagnostics, all seven new functions and affected old campaigns remain unexecuted on these afterimages. Pinned IO representation/allocation and actual conversion proof, coupled lower-to-Native allocator cause, current Native/API/Field consumers, complete M2 and165families, full work/buffer/resource/Source proof, B4 sample effects,15meaningful compiling mutants/restoration, current provider/Base/ancestry, HLD03/04/10/14, formal lifecycle, immutable49baselines and Word/schema/bindings/CLI/WASM/quiet final-source resources/hosted CI/three-host SemVer/F-X321/full verify/sprint review/close all remain due. These disclosed missing results are not additional defects.

Only this assigned review file was written. Read-only metadata/text/hash/stat operations were used. No candidate XML/Rust parsing, AST, compilation, import, helper/function/test/control/probe/runtime, session/process wait, live Source/Target operation, actor/grant, shared/status/Git/custody/cleanup change or held-tree access occurred. No Cargo invocation interfered with Root's concurrent build. End this pass with2defects,0smells,0nitpicks and return to Root without remediation or any next-case/application/build/body authority. END writer lease.
