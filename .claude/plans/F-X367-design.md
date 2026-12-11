# F-X367, Bound shared-owner reuse checks

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Normal design under Q-S961-INT-101. The INT approves the existing typed-owner key, checked local visited mechanism and exact genuine LOCAL gate after actual original/fixed proof and independent contract review. Formal claimed implementation, scoped local evidence and independent implementation microscope now pass. Current integrated provider qualification now passes as recorded below. Every final rider remains pending. No public API changes.

## Problem

Diagnostic6 completes normal candidate model equality and all aligned block equality calls, then enters BodyContent::owner_facts_reusable_by_value on block2 in the second kept-block serialization without returning before the whole45-second deadline. The first serialization completes its predicate calls. There are no per-call timestamps or internal visit counts. Manifest43db2fb2 and HND1bb45ce0 authenticate the actual compiler0, exact1815-byte fixture, verified own child and termination/reap. Never attribute the entire deadline to the final call.

The complete lower document27d5427f is identical to current canonical source. Its predicate at document.rs:10176 traverses typed revision paragraphs plus legacy content and nested revisions, revisiting shared owners. Actual work and its cause must be measured before claiming a bound or repair.

## Spec reference

- [HLD03, Owned publication and causal paths](../../docs/hld/03-architecture.md#owned-publication-and-causal-paths) and [Shared Word document operations](../../docs/hld/03-architecture.md#shared-word-document-operations): immutable shared models, COW mutation and independent block qualification.
- [HLD04, Checked Word operation source ownership](../../docs/hld/04-opc-and-packaging.md#checked-word-operation-source-ownership): current owner, Field, namespace, admission and Source guards remain separate from the predicate.
- [HLD10, Native Word facade stability](../../docs/hld/10-bindings-spec.md#native-word-facade-stability): staged publication and existing public rebuild/save behavior, with no callable or grammar change.
- [HLD12, Styles and cell edit performance contract](../../docs/hld/12-testing-strategy.md#styles-and-cell-edit-performance-contract) and [Test taxonomy](../../docs/hld/12-testing-strategy.md#test-taxonomy): actual work beside semantic and build/artifact evidence. [The hash harness](../../docs/hld/12-testing-strategy.md#the-hash-harness) keeps the49-entry baseline immutable.
- [HLD14, F-X367, Bound shared-owner reuse checks](../../docs/hld/14-development-backlog.md#f-x367-bound-shared-owner-reuse-checks): independent predicate provider before F366's complete staged public gate.

Existing predicate semantics and all caller guards remain authoritative.

## Approach and callable boundary

Keep the existing doc-hidden public signature exactly:

```rust
impl BodyContent {
    pub fn owner_facts_reusable_by_value(&self) -> bool;
}
```

No new public type, method, module, trait, generic parameter, feature or setter. Inside this method only, use one operation-local concrete HashSet of the EXISTING WordOwner::key result, a typed role tag plus actual borrowed address. Reuse that exact key method, not the resource walker or a new identity abstraction. Inspect the actual key type before coding.

On owner pop, a key already successfully recorded may skip re-expansion. Otherwise checked try_reserve(1) precedes insertion. Reservation failure leaves the key unrecorded and executes the original checks and successors. All previously recorded keys remain usable. There is no new error, false result, product cap or input quota. Allocation pressure may retain original repeated work. The existing pending Vec allocation behavior is unchanged, and no universal runtime guarantee is claimed under fallback.

A first visit still executes every original local false check and schedules every original edge in its original order. The set records scheduling, not a completed recursive Boolean. Because this is a pure universal forbidden-owner predicate over a concrete borrowed safe DAG, a later alias cannot hide a distinct forbidden owner. Any false terminates the entire call. The independent contract audit pins this premise to the actual canonical types, stored-original controls and shared paragraphs. Future graph changes require reconciliation. Do not transplant F366's completed-comparison mechanism or assume equality/reflexivity.

Keys retain no Arc, model, Source or registry. All roots and owned descendants remain borrowed and alive during the call. Role tags prevent equal-address different-type collisions. The set drops on return/unwind and is never retained across mutation, COW, threads or later calls. No Source, writer, provenance, delivery history, resource credit or callback authority follows from an address or true result.

## Exact existing policy

RawXml roots return true. Paragraph bookmarks and nonempty paragraph-property tabs return false. Typed RunContent::Field returns false, regardless of global Field equality. Prior-paragraph revision properties with tabs return false. Preserve all existing body/table/row/cell/control children, control original_resource_runs plus current content and revisions, revision content_paragraph plus legacy content runs and nested revisions, ruby annotation runs, and existing anchor shape body/text paths.

Do not newly parse opaque raw, reject field-looking bytes, reject comments or ordinary RunContent::Tab, add drawing cases, inspect new Ruby branches or omit old legacy/stored-original owners. F358 owns its separate Ruby changes and later composition must be audited. Preserve the separate caller holds_field_words, namespace, frame, byte partition, equality, Source-operation and Field checks. A true predicate alone never authorizes reuse.

## Consumer map

| Consumer | Existing behavior retained | Required evidence |
| --- | --- | --- |
| Direct lower predicate | Exact bool for current borrowed graph | Original/fixed corpus and actual work |
| Native block serialization/cache alignment | Predicate beside equality, field-byte and context checks | Focused actual block controls and F366 composition |
| Native query/read/normalization/carried-block producers | Existing owner, Source and namespace guards | Current caller inventory and affected controls |
| Python qualified_block | Both original/current blocks retain predicate and separate guards | Current source pin, final installed binding union |
| Source/Field consumers | No authority from identity or equality | Existing negative/error/byte controls |

Prototype caller lines in Native625b include picture_free_block_ranges11337, cached_document_read_context11378, writer_bytes_match11596, serialize_in11640, masked_query_frames12604, scoped_normalization_reuse_allowed12809, scoped_children_correspond12847, read_source_child13079, reads_anew13139, producer_source_blocks31959 and install_carried_blocks32300. Python document qualified_block5801 is another consumer. These are inspection anchors, not current canonical line proof. Re-pin complete applicable bodies before claim.

## Acceptance criteria and discriminating matrix

| ID | Setup and expected observation | Local evidence | Final debt |
| --- | --- | --- | --- |
| A1 | Actual original and fixed depth0/1/2/4/8/12 graphs produce identical bools | Same tests executed on actual old and new artifacts | Relevant union regressions |
| A2 | Shared paragraph DAG and independent distinct owners retain every old edge and false | Actual processed owners/successor counts and distinct typed keys | Current-source integration |
| A3 | Direct/deep Field, bookmark, tabs, prior tabs, stored-original and legacy-only false owners | False and late-false fixtures reject skipped owners | Source/Field union |
| A4 | Plain/raw, field-looking raw, comments and ordinary tabs keep original true | Admitted positive controls, no extra raw parser | Saved bytes and bindings |
| A5 | Mutation, same-address later query, COW, independent graphs and threads | Fresh local metadata and key lifetime tests | Quiet RSS/history |
| A6 | Actual checked reserve failure on true and false graphs | usizeMAX reserve-error discriminator, original bool and ordinary fallback | Existing backend behavior |
| A7 | Successful metadata growth visits each distinct typed owner once for its original checks | Actual owner-pop, processed/successor, recorded-key and duplicate-skip observations | Quiet final timing/RSS |
| A8 | Exact1815-byte Native constructor then direct third-block predicate, plus neighboring30/31/32/33 | Current canonical prefix, original comparator retained, actual admission/raw distinctions | F366 complete rebuild/save/target output |
| A9 | All callers retain independent bytes/frame/namespace/Field/Source guards | Current pinned inventory and focused negative controls | Native/Python/full Source union |
| A10 | Strict scoped gates, HLD, independent review and integrated current source | Genuine LOCAL provider gate below | Final verification/review/delivery |

Use risk-based combinations of zero/one/many owners, direct/nested controls/tables/drawings, shared and duplicate-looking distinct owners, old and changed current models. Do not combine every axis. A local-name or role-only key must fail a distinct good/bad owner case. Opaque accepted raw must remain accepted. No invented field setter or private mutation API is selected to construct a fixture.

## Test plan

First add existing-module tests and inert work observation to actual original document27d. Execute that original artifact before the visited-set candidate. Do not use a copied old helper whose descendants call a repaired helper. Avoid deep CT_Document or CT_Revision equality as setup validation because F366 is still pending. Use actual admitted models and directly assert observable owners/values.

Record actual pending pops, expanded successors and processed typed owners, not just query-entry counts. A successful-growth work discriminator requires each distinct typed key to execute its original checks once. Pending pops can exceed unique owners because original graph edges remain real. Do not invent a numeric work quota or XML-linear theorem. Preserve bounded old noncompletion honestly if an original deep public predicate campaign is selected. Use shallow semantic originals and a practical finite deep work sensitivity control rather than retrying an unchanged artifact for favorable timing.

Then prototype local checked metadata in this one predicate, replay the exact original corpus, and add reserve true/false, lifetime, late-false and actual current Native direct-predicate cases. Add only test modules to existing entrypoints. Legacy-private fixtures may require an explicitly reviewed existing revision.rs test scope, never public setters or a new file.

Proposed meaningful mutants are no visited reuse, role-only keys, persistent history across calls, missing legacy/stored-original/bookmark/tab edges, reserve-error false on a true graph and opaque parsing/rejection. Require actual asserting semantic/work kills, successful mutant builds and exact restoration, or disclose equivalence/unrepresentability. Do not promise a fixed kill count from inspection.

### Genuine LOCAL provider gate

The approved genuine LOCAL provider gate is the actual existing predicate's complete original/fixed Boolean and work/lifetime/fallback contract on current integrated source, focused Native direct-block/caller negatives, applicable strict scoped checks, HLD impact and actual independent contract/microscope with0defects0smells0nitpicks. The INT explicitly approves this exact gate, with actual claimed/current-source execution and integrated qualification still pending. It does not depend on F366's comparator. F366 still must qualify complete public rebuild/save/reopen/target output after this provider. There is no reverse dependency or reduction of F366 A1.

Final integrated /verify --full, affected source/native/binding/CLI/WASM/schema/Word/hash49/hosted CI/three-host SemVer, F286 NativeAll/PythonAll and quiet final timing/RSS, sprint review and delivery remain pending. No per-prototype full suite or favorable timing retry.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md

## Risk routing

Performance/bounded edit: identified actual builds and entered work, semantic outcomes and final quiet timing/RSS. Cached facts: current borrowed immutable owners only, local lifetime, mutation/COW/alias/thread and allocation fallback controls. Shared semantic helper: every Native/Python caller retains separate context, byte and Source/Field checks. Serializer adjacency: existing raw, schema, namespace, publication and failure atomicity contracts remain. No API, feature, font, unit, grammar or allowance change.

## Hash harness

Expected49 baseline entries unchanged and no intentional XML/render delta. Existing sprint deltas retain their owners. Literal final harness and independent reconciliation remain required. Never re-record baselines.

## Implementation checklist

- [x] Close actual graph/key/policy/caller audit and independent contract review.
- [x] Execute actual original semantic and work corpus.
- [x] Prove checked local candidate, reserve true/false and mutation/lifetime controls.
- [x] Approve the provider gate, claim current Base and implement normally.
- [x] Execute meaningful mutants, strict scoped gates and independent clean microscope.
- [x] Integrate and qualify genuine LOCAL before F366 acceptance.
- [ ] Retain every final rider and write delivery records only after final acceptance.

## Open questions

| ID | Affected rows | INT recommendation | State |
| --- | --- | --- | --- |
| Q-F367-1 | A1-A7/A9 | Existing typed key with local checked visited metadata, exact original checks/edges and fallback | INT-approved, actual formal worker scoped gates, independent clean microscope and integrated genuine LOCAL pass, final riders pending |
| Q-F367-2 | A8/A10 and F366 | Direct predicate genuine LOCAL before dependent full rebuild composition | Exact genuine LOCAL gate INT-approved and actually passed on the integrated prefix, final riders pending |

No user question is pending. Normal claim, local implementation, scoped verification and independent implementation microscope are recorded below. Current integration and the INT genuine LOCAL decision are recorded below. No final acceptance is inferred.

## Approval evidence and retained debt

INT approval follows actual independent Codex334 contractpass1 b68d101f and affectedpass2 5c7b399c with0defects0smells0nitpicks. The only spec-reference nit is corrected. Current canonical lower document27d5427f, Native3adf3458 and Python e6ba9c7a supply the pinned graph/caller audit. This is actual independent review, not an author impersonating a reviewer or a clean implementation microscope.

Original1 manifestc89faa80 authenticates391 files and an actual original comparator/predicate artifact. Six new tests plus the existing control pass, with38 expected Boolean rows. Depth12 executes12287 original checks over104 inventoried keys. Candidate1 manifest0d93897a authenticates29 files and actual compiler0, original6/new4/existing1PASS with all38 original booleans and original assertions unchanged. Separate candidate counters show170pending pops,104expanded checks,66skips and169successor pushes on that true graph. Actual all-failure reserves preserve old true47 and late-false768 counts. Partial fallback retains earlier successful keys. No original sequence equality is claimed because it was not saved.

Those prototype observations remain attributed to their older private export. The formal evidence below qualifies the normal additional1 branch, current Native exact1815-byte constructor/direct predicate, caller/context/Source/Field negatives, meaningful mutants, strict scoped checks, HLD impact and actual independent implementation microscope. Revision remains original781a with no F366 dependency. Current integrated provider qualification is recorded below. F366 still owns complete public rebuild/report/save/reopen/target acceptance after this provider. All final riders and immutable49baseline obligations remain unchanged.

## Formal implementation evidence closure

Claimed Base eb9c5b5401d301961609b6d164d90440bca767ea, branch work/f-x367-codex. Actual behavior commit aec32414c67388d562f209aa89600c6898b6d478 contains the reviewed shipping implementation, tests, HLD03/04/10/12 and exact independent report. Lower3863ab1f, Native73951343, original revision781a and Fielda90 retain their reviewed hashes. Native shipping changes are tests only. The actual six-file implementation/HLD patch matches immutable micro-input2 patch072a259b. No prototype Native or Field file was ported.

Actual formal original artifactbf775cea passed original6 with38Boolean rows and failed the corrected actual-check discriminator47against20. Fixed and final restored lower11 plus existing1 pass with all38 old Boolean values equal. Actual expanded-owner/skip/successor observations, reserve true/false/partial fallback, same-address mutation, COW, fresh roots and threads pass. Original POPS observation stays distinct from actual expanded checks.

Actual normal-dependency Native2 artifact66d638ba passed owned2 and five existing current, namespace/frame and foreign/generated sticky Source groups. Exact1815-byte constructor and direct third-block predicate, with30/31/32/33 neighbors, pass with typed roots1/1/1/0. The byte assertion covers exact main-part bytes in the package, not ZIP-wide save equivalence. F366 full rebuild/report/save/reopen/target is unperformed here and remains required.

Ten fresh actual compiled mutants each assert101 and restore all358inputs exactly. The preserved role-only producer additionally fails the distinct good/bad-cell Boolean discriminator. Final rebuilt lower11 and existing1 pass, with owned2 replay on the unchanged actual Native2 producer. Fmt, Native all-target/all-feature check, both changed crates strict all-target/all-feature Clippy, prose, explicit review prose, adapters26 and diff all pass. Independent implementation microscope pass1 is0defects0smells0nitpicks, report5f53e4895898f6ed7875394f7f86f0d0a780f33121c6df63e096a3460d66671d. It audited exact micro-input2, with later actual gates adopted separately. No Source/test/HLD change followed that reviewed preimage.

Evidence: /private/tmp/s961-f367-formal-evidence/HANDOVER.md SHA f1c17cba566d25cc9fe0f5e02c88774bd2c97f37ffab1de22a4bfdb1e5879640,186-member FINAL-MANIFEST.json SHA cb5980db6cc65942d1e1b70ac1fb6f49f33e36911096695ae491fe7c2d9827b5. Initial POPS measurement and Native instrText-comment positive-premise failures remain preserved. Corrected actual evidence supersedes only the affected local acceptance. Baseline49 and SHAa15fbb00 remain unchanged.

At worker preparation this plan stayed approved and the feature stayed in-progress. The later INT integrated qualification and genuine LOCAL decision are recorded below. All final Source, Native, Python/binding, CLI, WASM, schema, Word, hash49, hosted CI, three-host SemVer, F286 NativeAll/PythonAll, quiet RSS/timing, full verification, sprint review and delivery riders remain pending. No final oracle success or delivery completion is claimed.

## Actual integrated genuine LOCAL provider

Actual source integration e4402085 consumes worker behavior aec32414 and prepared handoff5160c755. The handoff is durably retained under s961-f367-formal-integration, consumed by ordinary metadata commit31358a8d. All358 integrated compile inputs, four HLD changes, exact independent report5f53e489 and acknowledged plan match the final reviewed worker. The only canonical neighbor since Base was F357 plan documentation. The squash had no conflicts or semantic reconciliation, so actual scoped product evidence remains applicable without redundant execution.

Formal original6 and38Boolean rows pass, with genuine original CHECKS47against20 RED and fixed20 GREEN. Final restored lower11 plus existing1 pass. Actual normal-dependency Native2 and five current Source/caller groups pass, including exact1815-byte constructor/direct third-block predicate and30/31/32/33neighbors. Ten fresh compiled mutants have actual semantic assertion kills and exact restoration. Fmt, affected all-target/all-feature check and strict Clippy, prose, adapters and diff pass. Actual independent microscope reports0defects0smells0nitpicks. Authenticated formal186-member manifestcb5980db and custody checkpoint17 manifestf7f5106d preserve all results and initial invalid setup attempts with their true attribution. Reviewed-status policy passes256tests with2skipped.

INT confirms the explicitly approved genuine LOCAL owner-fact provider gate is satisfied on the integrated prefix. Provider dependency status may be completed/done and its active owner cleared. Plan remains approved. F366 must inherit actual e4402085 source in its formal Base and still prove complete public rebuild/report/save/reopen/target output. Its comparator candidate is not implemented by F367. No equality, Source authority, allowance or permanent history follows from visited keys.

All final Source/Native/Python/binding/CLI/WASM/schema/Word16.115/hash49/hosted CI/three-host SemVer/F286NativeAll/PythonAll/quietRSS/timing/full verification/sprint review and delivery riders remain pending. Baseline49 SHAa15fbb00 is unchanged. No AS_BUILT or SPRINT_TRACKER entry, final plan completion, application qualification, push, main merge or tag. Completed-status policy must pass against these exact metadata changes.
