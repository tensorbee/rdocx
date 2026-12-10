# F-X366, Bound staged output preparation through nested revisions

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X367
**Test gate**: regression

Normal design under Q-S961-INT-100. INT approves the private completed-result mechanism and exact genuine LOCAL contract below after actual original/candidate proof, representative public completion and independent contract readiness0defects0smells0nitpicks. Normal current-Base claim and worker-local implementation are now qualified by the actual formal checkpoint below. Current integrated reconciliation and the INT genuine LOCAL qualification now pass as recorded below. No provider or final product completion is inferred.

## Problem

Native `opened_main_still_serializes` compares its retained model with the current document before drawing canonicalization. The exact 1815-byte fixture bd589f2d, containing 31 accepted revision wrappers and one surviving heading, constructs successfully but its first public TOC rebuild does not return within the diagnostic 45-second bound. Paired current and pre-index F359 prototypes show the same symptom. Literal diagnostics isolate the actual model comparison, after all three namespace comparisons and the retained-model accessor return. TOC scanning, layout and fragment indexing are later and unreached.

`crates/rdocx-oxml/src/revision.rs:373-395` compares both `content_paragraph` and legacy `nested_revisions`. Construction at revision.rs:590-614 retains the typed paragraph, while source-fact cloning at :202-204 and typed retention at text.rs:21896/21915 create shared descendant paths. Diagnostic4 preserves the original comparisons and observes over 268 million revision-equality calls with 31 recorded paragraph-pair keys, no map overflow and repeated entries whose original comparisons had already completed true. These are intermediate lower bounds, not a final total or complexity theorem. The timed-out child was verified and reaped. No semantic failure result, output or final performance acceptance is inferred from termination.

## Historical representative evidence

The actual original artifact passes all five shallow aggregates and all 45 comparison rows. The candidate passes the identical corpus and four additional lifetime, false-result, reserve-fallback and work tests. Its distinct lower 1330-byte depth-31 fixture records 31 full paragraph comparisons and 465 hits, with no retained root entries. These are lower-unit observations, not public output qualification.

Native1 restores complete same-tree Native278014d5 and Fieldd3a3f9f9 files without observers, preserving candidate3edc07ff, driver107d2861 and the exact 1815-byte fixture. The normal lower dependency compiles successfully. The public probe still times out inside first rebuild after 45 seconds and its own verified child is reaped with SIGTERM. All report, save and XML target assertions remain unreached. With inner diagnostics removed, this run identifies no current inner helper. Candidate unit success does not establish A1, public output or the genuine LOCAL gate. A separately authorized literal tracing pass must identify the remaining active boundary before another repair.

## Spec reference

- `docs/hld/03-architecture.md`, Owned publication and causal paths and Shared Word document operations, immutable COW roots and separate model/source/writer qualifications.
- `docs/hld/04-opc-and-packaging.md`, Checked Word operation source ownership, complete payload equality and mandatory source/writer/resource guards.
- `docs/hld/10-bindings-spec.md`, Native Word facade stability, its TOC rebuild and retained-field paragraphs, existing Native/Python output and deterministic target rules.
- `docs/hld/12-testing-strategy.md`, Styles and cell edit performance contract and Test taxonomy, actual build/artifact/outcome identity and bounded-work controls.
- `docs/hld/14-development-backlog.md`, F-X366 Bound staged output preparation through nested revisions, F-X367 Bound shared-owner reuse checks and F-X359 Reuse exact surviving heading-fragment bookmarks on repeated TOC rebuild, exact scope and dependency edges.

## Approach

Change only the private paragraph-comparison operand of existing `CT_Revision::eq`. Keep every other field expression, order, short circuit and prefix-sort policy unchanged. Add no public API, Eq marker, grammar, depth cap, input role or Source allowance.

Proposed concrete private interface in existing revision.rs:

```rust
struct RevisionComparisonScope {
    active: bool,
}

impl RevisionComparisonScope {
    fn enter() -> Self;
    fn paragraphs_equal(
        &self,
        left: &Option<Arc<CT_P>>,
        right: &Option<Arc<CT_P>>,
    ) -> bool;
}
```

One private TLS context contains nesting depth and a map from ordered CT_P address pairs to completed booleans. The first revision-equality scope starts an empty context. Nested revision equality joins that context. Its last successfully joined guard drops all metadata on normal return or unwind. An inactive guard never consults another context. Unavailable TLS access reported by try_with, depth overflow or metadata borrow failure uses the original operand. The prototype does not catch an arbitrary panic in the TLS initializer. Ordinary panic propagation and guard cleanup remain unchanged. No metadata borrow crosses recursive comparison. No allocation, source model or registry is retained through a key.

None/Some shape cases keep the original comparison. Some/Some checks the directional pair for a previously completed result. A miss executes the original paragraph comparison exactly once, with no pending entry. Only after it returns does the helper reborrow metadata, call try_reserve immediately before insertion, and store its actual boolean, including false. A reserve failure returns that already computed result without inserting. Later misses retain ordinary comparison, so allocation failure can retain the old expensive work. No universal runtime guarantee or new refusal is claimed under that fallback.

Pointer identity indexes an evaluated result and never supplies one. Do not fold reverse pairs, add Eq, treat pending work as true, reuse an opening token or retain results across revision roots. The map has no product quota or fixed entry cap. The diagnostic observer's 2048-key bound is not product policy.

### Exact semantic and lifetime boundary

Preserve comparison of kind, ID, author, timestamp, raw XML, content, content paragraph, nested revisions, require_author and complete parse_word_prefixes values with multiplicity. Prefix enumeration order alone remains irrelevant. Preserve existing exclusions of accepted_fields_pending, accepted_payload_pending, semantic_fields_pending and read_context. Do not broaden global equality into full source-state equality or remove existing private comparisons in child types.

The reachable compared graph is concrete owned data and immutable paragraph Arcs. Mutation descends through mutable access and Arc::make_mut. Existing Field comparison reads owned cached values without user callbacks. The operation's borrowed roots keep paragraph allocations alive. No temporary paragraph or compared interior-mutating field was found in the pinned audit. Pin and finish this audit before approval, including future F358 composition. A changed owner graph or equality implementation invalidates that premise. Current searches found no stored floating leaf reachable by this concrete helper. Confirm that fact rather than fabricating a generic floating comparator. Preserve actual false results regardless, and never infer general reflexivity.

## Consumer map

| Rule | Existing entries and outputs | Shared policy | Lifecycle |
| --- | --- | --- | --- |
| Revision payload equality | CT_Revision::eq through CT_P, CT_Body and CT_Document PartialEq | Original field/private/prefix policy | Parsed, cloned, edited and independently read models |
| Opening/current check | Native opened_main_still_serializes and unchanged_main_part | Namespace checks, actual retained source and mandatory serialized comparison remain | Staged preparation and output |
| Drawing canonicalization | canonicalize_drawing_ids, beside and full paths | Existing ordinary/debug reference work remains | Save, to_bytes and TOC preparation |
| TOC caller | Existing rebuild_toc/reporting method, Python delegation and CLI command | First correct report/output and valid page target, no F359 repeat/index waiver | Live, save and reopen |
| Other equality callers | Existing revision/style/Field/source comparisons reached through the same concrete graph | No Source, writer or owner authority from equality | Current/frozen/foreign source and mutation controls |

## Behavior contracts and evidence

| Boundary | Required behavior | Source or evidence | Local evidence and remaining proof |
| --- | --- | --- | --- |
| Original equality | Same bool, fields, short circuits and private policy | Pristine revision781a40f7, lines373-395 | Actual formal original/fixed45 rows match, final union pending |
| Repeated pair | Reuse only its completed bool within the active root | Diagnostic4 manifest0d557d7e, actual repeated completed entries | Actual formal255/8 RED and8/8 GREEN plus restored13 PASS |
| Lifetime | No stale result, retained model or cross-thread sharing | Concrete owned graph and COW accessors | Actual root/thread/unwind/same-address and roots-held borrow controls PASS, final RSS pending |
| Allocation failure | Original bool and ordinary fallback, no admission/refusal change | Proposed checked metadata growth | Actual true/false capacity-overflow fallback PASS, no universal fallback bound |
| XML and public APIs | Existing output, namespace, schema, Field and handle contracts | Existing source/writer checks | Actual public15 and strict restoration PASS, integrated/final qualification pending |

There is no new numeric conversion, unit, default, omitted/None argument, public collection or XML placement rule. None/Some here are the existing private payload representation. Original accepted revision kinds, raw fallback, child order and depth admission remain exact. No new validator is introduced. Rendering and Word application behavior are final riders.

## Dependency readiness

F367 is the independent owner-facts provider required before F366 can complete its full staged public gate. Its approved genuine LOCAL gate is now complete on source e4402085, checkpoint ad8f1809, with actual scoped evidence, independent clean microscope and completed-status policy256tests2skipped. Its plan remains approved with final riders pending. Formal F366 implementation must inherit that source in its claimed Base. Canonical revision781a40f7 matches the diagnosed lower equality. The private diagnostic tree is an older Source union and contains Native/Field observers. It is not a shipping worker. Restore observers under an explicit phase before representative output qualification, then later claim the actual current canonical Base normally. Never port private Native/Field files wholesale. F359 requires this story's actual reviewed integrated genuine LOCAL completion, not a draft, prototype or reviewed-only status. Its repeat identity, collision and known67 expectations remain separately owned.

## Acceptance criteria

| ID | Setup | Expected observation | Local evidence | Final debt |
| --- | --- | --- | --- | --- |
| A1 | Exact bd589f2d live depth31 first rebuild | Preparation and supported first rebuild complete, one Nested heading entry and valid generated target, actual save/reopen | Same supervised public driver plus semantic output assertions | Integrated Native/Python/CLI and Word |
| A2 | Original shallow depth0/1/2/4/8/12 corpus | Exact old/fixed equality booleans for clones and independent parses | Identical tests executed on actual original and fixed artifacts | Relevant union regressions |
| A3 | Deep text/property/raw/ID/author/timestamp/content and legacy-only differences | Original inequality retained, including unchanged raw with changed typed projection | Discriminating private/public candidate controls | Current-model/source union |
| A4 | Prefix order, values, default and multiplicity, require_author and excluded pending state | Exact original policy, no broad metadata omission/addition | Original/fixed controls | Source/namespace union |
| A5 | False, true, directional, COW and independent paragraph pairs | Completed actual bool only, no pending or pointer-based success | Concrete private helper and call counters | No public/source authority claim |
| A6 | Separate roots/threads, same-address mutation and unwind | Fresh context, no retained result or model after completion | Actual reset/lifetime tests | Final RSS/retained history |
| A7 | Actual try_reserve error branch | Original bool and ordinary fallback, no new error/quota | cfg(test) reserve-size overflow override with named consumer | Existing backend behavior remains |
| A8 | Deep active root with successful storage | At most one original full comparison per distinct directional paragraph pair, repeats are hits | Actual entered work and independently qualified pair inventory | Quiet final timing/RSS, no XML-linear claim |
| A9 | Neighboring30/31/32/33 and ordinary save/output plus ins/moveTo/deletion/control neighbors | Existing admission/raw fallback/refusal and bytes, typed/current/source behavior preserved | Bounded risk-based semantic matrix | Final schema/Word/Source union |
| A10 | Independent review and integrated provider | Strict scoped checks, clean actual reviews and genuine LOCAL gate before F359 claim | Actual worker-local floor and independent000, integrated provider qualification pending | Full verification/review/delivery |

## Test matrix

| Case | Combination | Discriminator |
| --- | --- | --- |
| M1 | Zero/one/deep revisions, cloned and independent equal allocations | Same original bool without assuming shared storage |
| M2 | Deep typed edit with raw unchanged, legacy-only edit | Reject skipped canonical or legacy projection |
| M3 | Prefix reorder versus value/default/multiplicity edits | Keep exact existing prefix policy |
| M4 | True/false repeated pair, swapped direction | Store evaluated bool, preserve directional work accounting |
| M5 | Mutate a uniquely held paragraph allocation between root calls | Reject cross-root stale true reuse at the same address |
| M6 | Nested recursion, separate threads, catch_unwind | No retained borrow, shared context or leaked metadata |
| M7 | Forced actual reserve capacity error | No false result or new refusal due to metadata pressure |
| M8 | Exact31 and neighboring source depths, accepted/excluded wrappers | Fix shared preparation without a new admission cap |
| M9 | Source/Field/owner negative and byte-save controls | Equality result never becomes permission |

## Rejected alternatives

- Arc pointer success or adding Eq would assume reflexivity without the required contract.
- Skipping legacy or private fields changes equality rather than avoiding repeated evaluation.
- A retained document/opening cache outlives the compared facts and can return stale success.
- Pending-pair success is not a completed comparison.
- A depth cap, skipped fixture or quota change hides supported work.
- A new whole-model API, generic comparator or graph clone expands the change unnecessarily.

## Test plan

**Test gate**: regression.

First restore the original revision781a in the same private tree under a separate grant and add existing-module shallow tests using only existing members/APIs. Execute them on that actual original artifact. A copied old top-level helper whose descendants use the repair is not an old oracle. The identical corpus must pass on the candidate. Historical diagnostic timeouts remain noncompletion evidence, not semantic assertion RED.

Then prototype the exact private scope, add concrete lifetime/false-result/work/fallback tests and run the original corpus unchanged. Restore all observers before output proof. Compile and run the exact live31 driver under the same bounded supervisor, with real report/title/target/page/marker/output/save-reopen assertions. Select neighboring depths independently. Preserve an existing justified refusal without inventing a new one. Any later F359-only failure remains explicit and cannot be relabeled a completed rebuild.

The INT-approved genuine LOCAL provider gate requires old/fixed shallow semantics, actual successful scoped comparison work, false/reset/thread/unwind/reserve controls, exact nested31 ordinary save/preparation and first-rebuild output qualification, Source/Field/byte negatives, current canonical reconciliation, affected strict scoped checks, HLD impact and actual independent clean microscope. INT explicitly approves this exact gate. Its actual current-worker results are qualified below. Integrated provider qualification is recorded below, final acceptance remains pending. No oracle-only gate is represented as done. Do not run full suites per prototype.

Meaningful proposed mutants include no reuse, false stored as true, cross-root retention, omitted legacy comparison, weakened prefix/private policy and a held metadata borrow during recursion. Each needs a compiled actual semantic/work kill and exact restoration. Pointer-self or reverse-folding variants may be equivalent on representable data. Report such equivalence honestly and select another meaningful discriminator. No fixed kill total is promised.

Final integrated checks retain /verify --full, relevant whole-source regressions, Native/Python/CLI delegation, schema and Word session, immutable49 hash harness, three-host SemVer union, hosted CI and F286 NativeAll/PythonAll plus quiet RSS/timing on final Source. No performance threshold is invented. The diagnostic45-second bound controls supervision only, not final timing acceptance.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md

## Risk routing

Matched performance/bounded-edit optimization: successful identified builds, entered comparison work beside final timing/RSS and explicit allocation-fallback limits. Matched cached facts/projections: current borrowed inputs, exact invalidation at root end, direct mutation and lifetime/thread/unwind negatives. Matched shared semantic behavior: same old/fixed models and Native prepare/output/rebuild consumers with exact private/source policy. Serializer adjacency adds existing OPC/Word preservation, namespace/schema and literal byte controls, with no parser/writer algorithm change. Read-only equality grants no Source or writer authority. No public API, crate graph, feature, font or unit rule changes. Final riders run once in the union.

## Hash harness

Expected49 entries unchanged, with no intentional XML or render delta. Existing sprint deltas retain their own owners. Never re-record a baseline. Literal final harness and independent delta reconciliation remain due.

## Implementation checklist

- [x] Finish current reachable-model stability/type audit and independent contract closure.
- [x] Execute actual original shallow corpus and preserve source/artifact/outcomes.
- [x] Prove candidate bool/work/lifetime/fallback controls without diagnostics becoming policy.
- [x] Restore all observers and qualify actual public nested output.
- [x] Approve, claim and implement only through the normal lifecycle on current canonical Base.
- [x] Run meaningful mutants, scoped gates and actual independent microscope to0D0S0N.
- [x] Integrate and earn explicit genuine LOCAL provider before F359 claim.
- [ ] Retain every final rider and write delivery records only after final acceptance.

## Open questions

| ID | Affected rows | Recommendation | State |
| --- | --- | --- | --- |
| Q-F366-1 | A2-A8 | Reuse completed original bool only within one revision root, preserve fallback and exclusions | INT-approved mechanism, actual formal45 rows and lifetime/fallback/work controls PASS, final union pending |
| Q-F366-2 | A1/A9/A10 and F359 | Keep exact supported depth/output rules and actual LOCAL provider boundary | Exact genuine LOCAL gate INT-approved, actual current worker execution and integrated genuine LOCAL PASS, final union pending |

No user permission question is pending. Mechanism and exact provider gate are approved. Formal implementation followed the normal claim on Base4f1cdc1d with completed F367 ancestry. Actual integrated LOCAL is recorded below. Final acceptance remains pending.

## Separate owner-facts provider, Q-S961-INT-101

Diagnostic6 observes both comparison calls returning and all aligned block comparisons returning true. The remaining selected unreturned boundary is owner_facts_reusable_by_value on block2 in the second serialization. Both entries retain actual cached blocks, and the first serialization completes its predicate calls. The45-second bound is cumulative, with no per-stage timing or internal visit count. Manifest43db2fb2 and unchanged canonical lower document27d5427f preserve actual source applicability. No full public output or provider gate passed.

F367 now owns the separate borrowed-owner visit/work investigation and repair with no reverse dependency. F366 follows its actual integrated genuine LOCAL predicate gate before claiming complete staged public acceptance. Keep F366's narrow comparator mechanism and every A1-A10 requirement. No opaque Source permission, supported-input reduction or waived rebuild/save/target assertion follows this dependency. At this intake both plans remained unapproved. F367 later earned actual integrated genuine LOCAL at e4402085/ad8f1809. F366 still requires its own approval and full provider acceptance.

## Combined representative qualification checkpoint

After actual F367 genuine LOCAL, INT authorizes one private combined representative probe. Same private F359 tree restores only observer-free Native278014d5 and revision candidate3edc07ff, retaining prototype owner-facts document151bfe73, Fieldd3a3f9f9, exact driver107d2861 and all other356 compile inputs. Freeze before one selected compile and one unchanged exact1815-byte public probe under its existing45-second own-child supervisor. No observer, current F359 index, new fixture, output repin, quota change or retry. Actual outcome is recorded below.

The private predicate candidate is not byte-identical to actual shipping lower3863ab1f. This probe cannot replace formal current-source reconciliation, claim, implementation, original/fixed controls, mutants, strict gates or independent review. Existing ZIP read-back assertions do not establish Native Document reopen. All A1-A10 and final debt remain unreduced.

## Actual combined representative public result

INT read the complete combined-public1 handover0ad7a243 and authenticated all386 manifest members c3bf914fc607043a8f04954f39cc740517bceed2d65152b77e9edfb87315a7d4. Exact2restores and other356inputs remained frozen. One selected compiler returned0 and actual preserved regression artifacta159ce7e ran the unchanged1815-byte driver once. Actual membership1PASS0FAIL, child79180/parent79178 verified and waited0, no timeout or signal. First rebuild returned entry_count1/bookmark_count1. Save returned5879bytes. Existing OPC read-back/XML assertions reached Nested heading plus tab plus page1 and both anchor/PAGEREF_Toc1, finalPASS. Elapsed times are provenance only, without final timing qualification.

The driver emits no separate ZIP/XML file and its package read-back is not Native Document reopen. Historical timeouts remain their attributed observations. This proves one representative combined output path in an older private union, with document151b rather than actual shipping3863. Current-source reconciliation, exact model/type/private comparison audit, every unperformed A1-A10 slice, Native reopen, true-result reserve failure, lifetime/unwind/thread controls, neighbors/SourceField/atomicity, meaningful mutants, strict scoped checks, HLD, independent reviews and normal approved claim/current implementation/integrated genuine LOCAL remain due before F359 dependency completion. No allowance, output expectation, baseline or public contract was changed.

## INT approval and normal current-source scope

INT approval consumes actual independent readiness pass3 report045af9c8 and seal9b7234b8,0defects0smells0nitpicks, plus unchanged contract passes1/2. Current concrete borrowed graph, original private equality policy, stable stored keys and exact private callable contract are closed by source audit. Original45Boolean observations, candidate9 and one unchanged representative publicPASS justify selecting the mechanism. They are not current public acceptance. The report explicitly permits the remaining named execution in a normal current-Base worker instead of another old-private Native build.

Claim only after actual F367 source e4402085 and completed LOCALad8f1809 are ancestors of the worker Base. Production change is limited to the existing lower revision.rs paragraph-comparison operand and its concrete private context, preserving every other field/order/short circuit and allocation fallback. Existing-module lower tests and the existing Native regression entrypoint carry formal old-source work discrimination, unchanged Boolean corpus, true/false reserve fallback, lifetime/reset/thread/unwind controls, actual current1815first rebuild/save/Native reopen/title/page/target, separately observed neighboring depths, relevant Source/Field/byte/atomicity controls and meaningful compiled mutants. No private Native/Field export is ported. No Source credit, writer permission, guessed equality, new public API, depth/quota/validator, fixture skip or output repin.

Current Native F363 physical displacement and current Fielda90e materially differ from the older private representative union. The actual claimed/current Native path must execute. A successful old-private save is not Native reopen. Existing guards and expected opaque boundaries remain authoritative, with no assumption that depth33 emits the same heading. Formal original-source assertions must be real, and runtime failures remain failures rather than desired refusals. Batch affected cases by existing artifacts, consume unchanged applicable evidence and run only earned checks. Scoped gates, four HLD files, independent implementation microscope until0D0S0N and current integrated genuine LOCAL must pass before F359 formal dependency completion. Every final rider remains pending.

## Formal local implementation checkpoint

Actual claimed Base4f1cdc1de6554614eac608d66d3f85cae9e20c8a inherits completed F367. The formal original comparator compiled and passed allfive original tests and45Boolean observations. Its separate current work discriminator failed by assertion with255 actual operand entries against8 independently inventoried directional pairs. Fixed and final-restored lower13 tests pass with the identical45 observations and8 full comparisons for8 pairs. The distinct1330-byte lower depth31 control observes31 full comparisons and465 hits.

Actual current Native15 selected test functions pass: five owned public N1-N5, seven existing private Source/Field/current guards and three existing public controls. Exact1815-byte bd589f2d first rebuild reports1entry/1bookmark, saves, freshly reopens as NativeDocument, resolves exactly one _Toc1 bookmark to Nested heading and preserves title/page/full entry vectors and complete ordinary mainXML resave bytes. Separate30/32 admissions,33 unchanged refusal/no-op boundaries, six accepted/excluded/control wrappers, current edit with independently held original, cached-display preservation and complete failure-byte atomicity pass. No second TOC rebuild is used as F359 repeat acceptance.

Eight fresh mutants each compile0 and fail their intended semantic assertion101, with exact358 restoration after each. They cover omitted reuse, false stored as true, retained root history, omitted legacy projection, weakened prefix multiplicity, omitted require_author, recursive metadata borrowing and false invented on reserve error. Final restoration rebuild and positives pass. Strict scoped evidence is0 for whole-workspace format, both changed crates all-target/all-feature check and warnings-denied Clippy, prose,26 generated adapters and diff. No passing gate is rerun for preparation paperwork.

Actual independent nonauthor implementation microscope pass1 is0defects0smells0nitpicks, reportde8942a22f3956951544ff001bd7f964a8e35fd6ad2bb76a88b3e0802d3c81e5. Final lower0b149688, regression6843dfe4, all358 inputs, four HLD files and full patch69b83f4d remain exact reviewed snapshot1. Later execution is separately attributed, not claimed as reviewer execution. Sealed actual evidence is /private/tmp/s961-f366-formal-evidence/HANDOVER.md SHA76c9867c,528members manifest3ac8caf2. Retained output-parser/preflight errors are supplemental harness attempts, not failed or rerun product tests.

This closes only actual local implementation/readiness items. Status stays approved. Actual integrated genuine LOCAL qualification and the F359 dependency unblock are recorded below. Final /verify --full, relevant whole-source regressions, Native/Python/CLI delegation, Word16.115/schema/Source union, immutable49 hash harness expected unchanged, three-host SemVer union, hosted CI, F286 NativeAll/PythonAll and quiet final RSS/timing, /sprint-review and delivery remain pending. Never re-record a baseline or infer timing acceptance from the45-second supervisor.

## Actual integrated genuine LOCAL staged-output provider

Actual source integration9c4bc6187b46775583ba2ee1198657600f0fde15 consumes behavior7004f17d and prepared66e3b8fe. Handoff6b21b71b is durably preserved in s961-f366-formal-integration and absent from the integration commit. All358 integrated compile inputs, four HLD changes, independent reportde8942a2 and acknowledged contract match the final reviewed worker. Canonical neighbors were F344/F357/F368 documentation and tracker metadata only. The squash had no conflicts or semantic reconciliation, so actual worker evidence remains applicable without a redundant product run.

Actual original5 and45Boolean rows pass, with genuine original work255/8 RED. Fixed and final-restored13 pass with45identical tuples and8comparisons/8pairs. Current public5, privateSource7 and existingpublic3 tests pass, including exact1815first report1/1, save/fresh Native reopen/unique_Toc1 target text/full title-page-target vectors/mainXML equality,30/32supported and33existing atomic refusal/no-op boundaries, wrapper and current-edit controls. Eight fresh compiled mutants assert101 and restore exact358. Fmt, both affected crates all-target/all-feature check and warnings-denied Clippy, prose,26adapters and diff pass. Actual independent microscope0defects0smells0nitpicks applies to exact final code/HLD/patch69b83f4d. Root authenticated all528final evidence members manifest3ac8caf2. Reviewed-state policy passes256tests2skipped.

INT confirms the explicitly approved genuine LOCAL staged-output provider gate is satisfied on this integrated prefix. Dependency status may be completed/done and its active owner cleared. Plan remains approved. Formal F359 must inherit actual9c4bc618source and this completed provider checkpoint plus F343, then close its own approved contract and repeat/index/known67 acceptance. No old private Field/Native file, output repin or borrowed Source authority is authorized by this completion.

All final /verifyfull/relevant whole regressions/NativePythonCLI/Word16.115/schema/Source/hash49/three-hostSemVer/hostedCI/F286NativeAllPythonAll/quietRSS-timing/sprintreview/delivery remain pending. Baseline49SHAa15fbb00 is unchanged. No AS_BUILT/SPRINT_TRACKER entry, final plan completion, application/oracle acceptance, push, main merge or tag. Completed-status policy must pass against these exact metadata changes.
