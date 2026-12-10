# F-X361, Reuse template Source buffers for byte-identical edit plans

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Normal design by Codex `/root/contract_334`, after the ended F339 draft checkpoint. The INT adopts this canonical draft after reading the full private plan and HANDOVER. The private phase wrote no product, prototype, target, Cargo, canonical plan, status or commit. This candidate is independent of F353's larger refusal and has no formal F353 dependency. Another actual author must perform its independent contract review.

## Problem

`crates/rdocx/src/document.rs:7343` and `:7356` return their input Arc/owned Source only when the original edit vector is empty. A nonempty plan of exact identity replacements reaches the producer at `:7367`, composes a fresh buffer and consumes actual copying work although no byte changes. The current canonical document is `075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5`. The complete canonical helper bodies exactly match the Base functions in the retained paired discriminator:

| Function | Canonical and retained Base SHA256 |
|---|---|
| apply_shared_template_source_edits | f9b0ff69350bf0fd32d447bb5b2e83e3ebaad942f8d9c2ae8bb0a79c4d7d294f |
| apply_template_source_edits | 7c7c146b36e8c51a32686fc37e8fec9c82cb54eb98cd1f248491e43b274dac51 |
| apply_borrowed_template_source_edits | 5a0d8610ceb08a472ebe3ace9c3be7a9604bcc3a3f923cca66d040f18de24b0e |

Q-S961-INT-83 registered this bounded Native adapter defect as F361 in HLD14 lines9899-9909. Fix validation and identity filtering together, rather than silently shipping the experimental helper edit inside F353 or increasing a quota.

## Retained evidence and limits

The retained directory is `/private/tmp/s961-f353-design-1/r2/noop-helper-controls-2/`. `results.json` SHA256 is `f8bd838fd9864197677f35e9cd3f0a58dd6b52cadbd16f48bfa1c2bf5b6ece52`. Both standalone source and executable hashes were rechecked by this designer without executing them. Base55ee0d3869f7f316e234e4cc5a42d209de0b43175b0edf9ce39ead727a67d320 reports actual exit101 at the same-Arc assertion. Candidate5246cb190c197bc84abf1262d6512f8a110188691ae403367627b7220915fc75 reports exit0. The actual printed controls are:

| Producer | same Arc | Baseline successful charged-copy iterations | No-op | Real | Mixed |
|---|---|---|---|---|---|
| Extracted Base | false | 245 | 122 | 122 | 122 |
| Extracted candidate | true | 245 | 245 | 122 | 122 |

Three invalid plans refused, lexical entity/literal change remained real, and the conditional foreign-source check did not permit producing use in another operation. That conditional check is weaker than the explicit passthrough tests required below. The owned check established bytes only, not full owned-carrier identity. These are real retained helper-local observations, not current canonical Native tests.

Both commands used identical F353-composed prototype libraries: rdocx53d5cc9c1325ed88553f6092737ef557e26cc460ba86f500d812c4a64ea8675a and rdocx_oxml484034a96acae9ebce0d7b49cffa667e0f953653716e1f9108e6b4be73839d17, with Rust1.97.1, opt-level1 and codegen-units1. Their full commands/source hashes are retained. Live paths in that active target may subsequently change, so do not relabel a live library as that old producer. Base/fixed run logs hash to `23990ba5d3e1087e487a6712776e48a26fc1f4c1931e672e3748eef6dacfec37` and `97c9db92149de26266e207689f2878468df549a808cdd21362ea02360ab7ae8f`.

The larger Native producer893e4f90877fada42d1c18b124ca9991f2d84693b5ee937136bb34981e4b49cf in `r2/intrinsic-noop-native/receipt.json` retains twelve composed outcomes: nine large refusals unchanged and the three D3 successes unchanged, with only three identity plans discarded. This optimization is not the cause or fix of those large refusals. F362 owns the separately registered duplicate inventory materialization, and F353 retains its own unresolved invariants. No new canonical benchmark, timing, RSS or broad Native acceptance is claimed.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, bounded scoped Source publication around lines2940-2978: actual operation anchor, generated/original correspondence, finite work, and the lower imported-payload writer's distinct fresh-occurrence rule.
- `docs/hld/10-bindings-spec.md`, grammar/staged template transaction paragraph around lines2908-2948: checked owners, no mutation on refusal and existing formatter/publication behavior.
- `docs/hld/14-development-backlog.md:9899-9909`, complete F361 intake and Q83 disposition.
- Canonical `ScopedWordSource` at `crates/rdocx-oxml/src/document.rs:5749`, deliberately without Clone or a public constructor, `compose_sources` at7348, `check_source` at7628 and `repeat_source` at8410. These are constraints, not edit targets.

## Approach

Edit the existing Native document.rs only for production behavior and tests. Add one private concrete function, no type/API/module/trait/generic/dependency/file:

```rust
fn checked_template_source_edits(
    source: &[u8],
    edits: Vec<(usize, usize, Vec<u8>)>,
) -> Result<Vec<(usize, usize, Vec<u8>)>>;
```

It owns and stably sorts the existing vector by start only, as the current producer does. Validate every original entry in that sorted order before filtering any entry. With previous end initially0, reject `start < previous_end`, `start > end` or `end > source.len()`, using the existing `Error::Other("invalid template source edit ranges")`. Advance previous end for every original entry, including identities and zero-length edits. Only after the complete validation pass remove entries whose replacement bytes exactly equal `source[start..end]`.

No decoding, XML/entity comparison, Unicode normalization, prefix normalization, global resulting-buffer equality or reordering by end is permitted. Stable equal-start ordering is part of the existing geometry contract. This is a byte-plan check, not a new XML validator. Use the owned vector in place, without cloning source bytes or replacement buffers. Cost is bounded by existing stable sort plus one geometry pass and exact comparisons over supplied replacement bytes. No full output buffer is assembled for an all-noop plan.

Both existing ownership-preserving adapters call this function. When the filtered vector is empty, shared returns the exact input Arc and owned returns the actual input Source by move. `Arc::ptr_eq` proves the shared carrier. For nonempty owned fixtures, unchanged backing-byte pointer plus finite-work/role checks prove no materialization, without pretending a moved stack address is stable. Empty Vec pointer equality is not identity evidence. No Source Clone, re-admission, source_part reconstruction or fresh operation is allowed.

For a nonempty filtered vector, call the existing producer. It continues its geometry checks and charged composition, returning a fresh Source. Identity pieces omitted from a mixed plan retain their actual original Source intervals rather than being replaced by equal generated bytes. They gain no authority that the input did not already hold. Real changes still pay for production, even if several real edits cancel to the same final bytes.

### Borrowed versus producing boundary

`apply_borrowed_template_source_edits` remains unchanged in this story. Its borrowed input and owned return require production. It cannot return the borrowed object without a forbidden Source clone or API change. Its direct callers at document28970/29020 retain charged composition even for empty or identity plans. It still checks operation ownership and sticky resource state through compose_sources. Source inventory borrowing is not solved here.

In contrast, the shared and owned adapters already accept an empty plan as transport of the existing carrier without an operation check. Extend that exact transport rule to a fully validated all-noop plan. It may therefore return a foreign carrier or a carrier while the supplied operation is already refused. This grants no right to produce from it and does not report the whole operation successful. The original operation anchor and resource state are untouched. A later foreign `repeat_source`/`compose_sources` must still reject with the existing ownership error, and an already resource-refused operation must still reject producing work, including fieldless composition.

Invalid geometry is still an error before transport, even when every replacement is byte-identical, the Source is foreign, or the operation is already sticky. A valid real/mixed plan reaches the existing producing boundary and retains foreign/sticky rejection. Do not add a Source ownership check to the transport branch, clear a refusal, or silently convert foreign/generated bytes to current Original input. Owned error paths keep ordinary Rust ownership consumption, with no new return-the-Source-on-error API.

### Callers and compatibility

Signatures of the three helpers remain unchanged. Shared users include related-part drawing/relationship/namespace canonicalization at document29465-29476. Owned users include retained main publication and omitted-fragment/section/note rewriting at29039/29153/41526/41558/41672, and field companion edits at field8107/8606. These callers need no new flags, wrapper or policy copy. Geometry and replacement meaning remain centralized. Direct borrowed users remain producing callers.

This is a patch-level internal resource/no-op repair, with no public Rust/Python/WASM/CLI signature or serialized-byte delta intended. A previously wasteful identity plan can avoid a resource refusal, but that is not a promise to fix any particular larger F353 case. Actual changes and lower writer failure policy remain unchanged. No input role, constructor fact, Field allowance, initial-delivery right or operation budget is renewed.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Shared identity plan | apply_shared_template_source_edits, related Source Arc callers | Validated empty-result returns same Arc, no producer | Input Arc, returned Arc, bytes, subsequent work/authority |
| Owned identity plan | apply_template_source_edits, main/fragment/note companion callers | Validated empty-result moves same opaque Source | Backing allocation, operation anchor, role/refusal state, later producing use |
| Real/mixed edits | Both adapters call borrowed producer | Existing charged Source composition, real replacements unknown until real observation | Exact output, fresh carrier, Field-copy exhaustion and sticky errors |
| Direct borrowed path | apply_borrowed_template_source_edits at canonicalization callers | Producing return, no new transport fast path | Empty/identity/real output, ownership/resource refusal |
| Template users | Existing Native renderer, Python through existing Rust path | No surface or formatter change, source work remains bounded | Scoped existing template controls and final transaction/save/reopen union |
| Other lower consumers | ScopedWordOperation and imported scalar-payload writer | Untouched. A submitted lower replacement still follows its existing fresh-occurrence rules | Role/authority and producer controls, not a Native adapter exception |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity/location | Local discriminator or pending evidence |
|---|---|---|---|
| Geometry | Stable sort by start, validate all entries and overlaps before filter, existing error text | Canonical borrowed5a0d8610 | A2/A3 current-source tests pending |
| All identities | Exact span bytes only, same Arc or actual owned allocation | IntakeQ83, retained paired functions/logs | A1/A4 actual Native RED/GREEN pending |
| Producing real edits | Fresh occurrence and charged work, mixed equals corresponding real-only plan | Canonical compose_sources and source ownership | A5/A7/A8 pending |
| Foreign transport | Empty/all-noop may transport, later producing use remains foreign | Existing adapter empty branch, lower check_source7628 | A9, explicit Ok required, pending |
| Sticky state | All-noop does not clear or renew failure, real producer remains refused | Existing empty branch and lower resource_refused checks | A10 pending |
| Opaque roles | Original stays Original, generated equal bytes stay generated, actual Field observations are not renewed | Source type5749 and lower Source mapping contracts | A8/A11 pending |
| Lexical equality | `&#49;` versus `1`, entity spelling, quote/prefix differences remain real | Raw byte-plan contract, no XML normalizer invoked | A6 pending |

No numeric conversion, new None/default behavior, collection lifetime or XML placement rule is added. Coordinates are original source byte offsets, not character or post-edit offsets. No new XML admission class is created by comparing raw bytes.

## Dependency readiness

Only F331 is a formal dependency. Its actual source integration71b2cb7d and LOCAL checkpoint891151da are available. At claim verify current branch/status, approved plan, actual dependency completion, current helper bodies and lower operation source. Re-pin if F362 or another provider lands, preserving exact behavior and caller checks. No F353 approval is needed to test canonical wrappers with the current canonical operation. Composed-library evidence is not that canonical gate.

The private drafting phase held no source lease. At that design checkpoint F343 was frozen while F362 and the separately claimed F334 held the two source slots. The actual claim and source lease are recorded below, with this worker's own physical tree and target. Do not silently carry a prospective F361 edit into F353/F362 publication.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Empty vector and valid unsorted all-identity vector on nonempty abc | Shared exact same Arc and bytes, owned actual backing allocation preserved, no new materialization | Both adapters | scoped_template_source_identity_edits_reuse_actual_carriers | Final source union |
| A2 | Overlapping identity ranges0..2 ab and1..3 bc, duplicate nonempty identity ranges, identity replacement followed by same-start empty insertion | Existing invalid-range error before filtering, no false no-op success | Both adapters and pure checker | scoped_template_source_edit_geometry_precedes_identity_filter | None beyond integrated tests |
| A3 | Reversed/out-of-bounds ranges, valid identity followed by invalid later entry, unsorted valid starts | Every bad entry rejected, valid unsorted plan accepted after stable start sort, old error class/text preserved | Both adapters | Same geometry test | Integrated tests |
| A4 | Empty source and zero-length empty edits at start/end, repeated empty insertions | Valid empty identities are filtered, shared Arc unchanged, no invalid pointer-identity claim for empty owned bytes | Both adapters | Carrier/geometry tests | Integrated tests |
| A5 | Adjacent edits, same-position X/empty/Y insertions and insertion-before-replacement versus replacement-before-insertion | Preserve XY order, valid insertion-first output, original replacement-first overlap refuses. Nonempty insertion/deletion produces actual changed bytes | Both adapters | Geometry/output test | Integrated source controls |
| A6 | Entity/literal or alternate lexical spellings with same interpreted value | Still real, fresh producing Source and existing charged path, no decoding equality | Both adapters | Carrier/lexical test | Applicable final source/XML union |
| A7 | Real-only versus mixed identity-plus-the-same-real plan | Exact same intended output and charged production, mixed not returned as original Arc. Insert-a/delete-original-a cancellation remains producing even when total output equals input | Both adapters | Carrier and work tests | Integrated tests |
| A8 | Actual known Field Source, one initial factory observation, finite repeat exhaustion | Current baseline N positive/finite, no-op plus same producer succeeds exactly N, not less or greater. Real and mixed preserve their actual producing cost R, R positive and less than N for declared fixture | Both adapters | scoped_template_source_identity_edits_do_not_renew_authority_or_work | Final bounded-work union |
| A9 | Actual Source of operationA passed toB | Empty/all-noop explicitly Ok transport, same Arc/owned backing allocation. B producing use rejects foreign, A still accepts its actual carrier. B real/mixed and direct-borrowed empty plan reject at producing boundary | Both adapters/direct borrowed | Authority/foreign test | Integrated source tests |
| A10 | Same operation exhausted by real known Field copying, then empty/all-noop | Transport does not clear sticky failure. Subsequent known-Field repeat and fieldless compose still fail. Invalid geometry stays native invalid-range error | Both adapters | Authority/sticky test | Final resource union |
| A11 | Generated carrier equal to a frozen part, observed through actual existing factory | No-op does not create Original identity or renew allowance. Subsequent known-Field production keeps the existing refusal, no bytes-based re-admission | Both adapters | Authority/role test, using existing Native generated-source pattern | Integrated source tests |
| A12 | Existing document source/template regressions, including related and main canonicalization | All intended bytes and transaction behavior unchanged, no assertion relaxation, no new public API | Actual helper callers | Existing source/template local controls selected by changed call sites | Full integrated workspace/Python/hash/native/risk union |

All current-source acceptance observations above remain unperformed in this design phase. Retained helper-local evidence motivates the fix but does not replace genuine Native helper RED/GREEN on the actual claimed Base.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Shared and owned, empty/all-noop | Actual original/generated sources, sorted/unsorted valid entries | Carrier retained with zero production overhead | Optimize only one wrapper, fresh equal copy |
| Identity overlap and invalid later entry | Nonempty/zero-width, foreign/sticky operation | Geometry error before filter/transport | Filter first or early return after first unchanged entry |
| Equal-start insertion order | X, empty, Y, adjacent replacements and endpoint insertions | Stable caller tie order, exact output/overlap behavior | Sort by end or reverse same-start entries |
| Lexical and cancelling real plan | Entity/literal and insert/delete with equal total output | Real producing path despite semantic or net byte equality | Normalize values or compare only assembled final buffer |
| Current finite Field-copy work | Same initial Source/factory, baseline/noop/real/mixed | Noop=N exactly, mixed=real, no charge waiver or renewal | Drop validation/copy charging or replenish quota |
| Foreign transport versus producer | Empty/all-noop/real, direct borrowed path | Exact empty-path compatibility and later ownership refusal | Blanket foreign success or new no-op rejection |
| Sticky/generated role | Known generated Field and exhausted work | No renewed Source authority, failure remains sticky | Re-admit by bytes, clear operation, manufacture Original Source |

Concrete geometry examples use source abc. Nonempty identity0..1 a followed by empty0..0 is invalid, even though both entries would disappear after filtering. Empty0..0 before replacement0..1 A is valid. Inserts X, empty, Y at1..1 produce aXYbc. Adjacent0..1 A and1..2 B produce ABc. Deleting1..2 produces ac. Inserting a at0..0 then deleting original0..1 produces abc but remains real, with a fresh Source. These are deterministic proposed assertion values, not new executions.

## Rejected alternatives

- Filter first, or ignore invalid identity entries. This accepts an invalid original plan and changes the established refusal contract.
- Return after finding one no-op. Later changes or errors would be lost.
- Normalize XML values, whitespace, Unicode, namespace prefixes or final output to choose identity. This is exact byte preservation only.
- Clone or reconstruct a Source, re-admit it with source_part, or create a fresh operation. Hidden roles and sticky state would change.
- Optimize the borrowed-producing API by returning its borrowed Source. It has no ownership to return, and no new Clone/view API is authorized.
- Increase source allowances or treat no-op savings as proof of F353's large cases. The actual twelve-case Native vector did not improve.

## Test plan

Test gate: regression. Put real asserting tests beside existing scoped Source tests in `crates/rdocx/src/document.rs`, using that actual module's helpers, not local copies of extracted functions or a new integration file/binary. Existing tests such as scoped_template_namespace_target_replay_uses_actual_writer_source_and_copy_ledger provide the generated-known-Field/sticky pattern. No new public test accessor or always-successful work counter is needed.

At actual claim first capture current source/input/profile/actual artifacts, port assertions and execute actual unchanged-source RED. Shared same-Arc/work and owned backing/work controls must distinguish Base. Keep already-passing geometry, foreign-empty and real/lexical controls as controls, not fabricated RED. A missing helper/API or compile error is not semantic RED. Then implement the private validator/filter and run fixed GREEN, negative controls, exact restore and affected scoped controls. Freeze for a different independent microscope author.

Finite-work controls call the actual factory once, then actual repeat/compose APIs until their existing resource refusal. Record source bytes/hash, source kind, all successful iteration counts and final errors. Require 0<N<the test safety cap. The cap only prevents a broken test from running forever, and reaching it fails the test. Compare baseline and no-op to reject both extra consumption and renewed budget. Record actual R and mixedR, rather than re-recording or assuming245/122 under a different operation implementation. No timing/RSS threshold is introduced.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Actual claim/local | regression | New document.rs helper tests on unmodified claimed product | Genuine exact-helper RED plus passing control identities |
| Local scoped | regression | Fixed carrier/geometry/work/role tests and affected existing source tests | A1-A12, actual canonical operation, no prototype library substitution |
| Local scoped | negative controls | M1-M9 below, then exact source restore and GREEN | Distinct validation/filter/order/charge/role gates really discriminate |
| Local scoped | risk rider | cargo check, fmt, changed-crate all-target strict clippy, prose/adapters and independent microscope | Source-bound local checks, zero defects/smells/nitpicks |
| Final integrated | regression/risk | Workspace source/template callers, installed Python as applicable, hash49 and consolidated source/native/three-host union | Exact final integrated source, no broad suite rerun per worker |

| Mutant | Wrong implementation | Required killer |
|---|---|---|
| M1S/M1O | Leave shared or owned all-noop production unchanged | A1/A8 on that actual wrapper, not only the other wrapper |
| M2 | Filter equal-byte entries before validating original overlap | A2 invalid identity overlap and replacement-first empty insertion |
| M3 | Return upon first identity, skipping later real or invalid entry | A3/A7 later invalid and mixed real exact output |
| M4 | Use decoded/entity or semantic/final-buffer equality | A6 lexical difference and A7 cancellation still producing |
| M5 | Sort by end or reverse equal-start tie order | A5 ordered insertions plus A2 replacement-first overlap |
| M6 | Bypass charged real composition | A8 real/mixed positive work and output. A temporary charge-only lower compose reservation edit is permitted solely as an explicitly recorded negative variant, never a shipping lower-policy change |
| M7 | Recreate original authority through bytes/source_part for an unchanged generated Source | A11 generated-known-Field producing refusal, separate from pointer-only assertions |
| M8 | Renew/clear the operation on no-op | A8 equality and A10 subsequent fieldless producing refusal after sticky failure |
| M9 | Reject every foreign no-op or allow foreign producing use | A9 explicit Ok transport and actual later producer rejection, not a conditional/vacuous test |

All mutants are future unperformed obligations. Keep actual assertion failure, compile status, modified source hashes and restoration distinct. If a proposed variant is equivalent, provide proof and a concrete alternative discriminator for the required invariant, not invented kill credit. The canonical borrowed producer body and normal lower ledger remain unchanged in the shipping diff.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, scoped Source publication paragraph. Add: "The Native template Source edit adapters validate the complete original byte-edit geometry before removing exact identity replacements. An empty effective plan returns the actual shared or owned carrier without materialization, new authority or renewed work. A nonempty effective plan keeps charged production. This adapter rule does not alter the lower imported-payload writer's rule that replacements actually submitted to it, including equal-byte payloads, create fresh occurrences. Transport of an unchanged carrier does not permit producing use in another operation or clear a sticky refusal."

No HLD10 intent edit is needed, since the public template transaction and formatting contracts are unchanged. If an unlisted actual contradiction is discovered, revise the plan before changing that HLD. HLD14 intake/dependency remains as registered, no policy shift or additional provider dependency.

## Risk routing

| Trigger | Reading and extra obligation |
|---|---|
| Bounded optimization | Design/verify resource provenance, actual finite copy counts and zero extra no-op consumption, no timing claim |
| Scoped Source ownership/publication | HLD04/HLD06 preservation discipline, generated/original/foreign/sticky tests and exact byte comparison, no source/role fabrication |
| Shared behavior across callers | Existing Native main/related/fragment/note Source paths, unchanged helper signatures, scoped caller controls and final union |

No new parser, XML placement, public API, dependency edge across crates, module, feature, trait, generic, binding or numeric rule. Do not turn lower-only F353 prototype evidence into current Native acceptance.

## Hash harness

Expected unchanged by this exact-byte optimization. Preserve the49-entry baseline, never re-record it. No new hash run occurs here. Existing retained matching evidence has its own source/configuration boundary, and final integrated harness qualification remains due. No successful-large-template or broad resource claim follows from a49-match result.

## Implementation checklist

- [x] Independent contract review and INT approval. Actual current-source claim/start under an explicit source lease remains required.
- [x] Re-pin helper/caller/lower Source identities and actual F331 dependency checkpoint, capture full inputs and exclusive physical-tree target.
- [x] Add existing-document.rs asserting tests and actual current-source RED/control outcomes before the helper edit.
- [x] Add private complete validator/filter, preserve shared/owned carriers and leave the direct borrowed producer unchanged.
- [x] Execute local A rows, actual finite counts, meaningful negative controls and exact restored GREEN. Named final A12 consumers remain in the integrated union.
- [x] Update listed HLD04 only and run scoped checks.
- [x] Actual independent implementation microscope pass1 is0defects0smells0nitpicks, report6ef182ae.
- [ ] Prepare/integrate through workflow only when authorized. Retain final integrated workspace/source/Python/hash/native/three-host debt, no push shortcut.

## Contract closure

The affected operations and signatures already exist. Empty and all-noop transport, real production and direct borrowed production are explicitly different. Geometry is fully validated before filtering. Source role and work-state preservation have actual counter/producer discriminators, not only output equality. Retained paired evidence is valid at its exact prototype-library boundary, while all current-source canonical Native tests, expanded corner cases and mutants remain unperformed. This draft supplies no approval or independent verdict.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-83 | F361 A1-A12 | Validate every original entry first, filter exact byte identities, reuse actual shared/owned carrier, preserve producer charge and authority | Answered by registered INT recommendation under the standing user instruction. Approval/implementation remain required |
| Existing empty-plan transport boundary | F361 A9/A10 and direct callers | Keep transport compatible with existing empty fast paths. Foreign/sticky producing checks stay at their existing boundary | Factual canonical helper7343/7356 and lower check_source/compose, explicit claim tests required |
| Relation to large refusals | F353/F362, F361 scope | No formal353 dependency or causal claim. Twelve outcomes unchanged, three identity plans discarded | Actual retained Native receipt893e4f90, separate source/cause attribution |

No new user decision is requested. No source slot is held by this designer, no Cargo/prototype is executed, and another author must independently review F361.

## INT contract approval

Independent design contract pass1, reportfead83a2ad380c511276132c237cee40968dd725e85c5e5f90467921dd0ddd11, reports0defects0smells0nitpicks. The INT approves this bounded contract after reading the full review and checking its current-helper and retained-producer boundaries. No current Native implementation test, larger-case repair or F353/F362 qualification is inferred. The actual claim must re-pin current helpers/lower operation, add tests to the real existing module, obtain semantic BaseRED and fixed/negative/restored GREEN, update HLD04 and obtain a separate independent implementation microscope. Actual source lease and normal claim/start still follow. Final union gates remain pending, no baseline change.

## Actual claimed LOCAL implementation checkpoint

Actual claim Base2753bd71052c36f6762bb61cf3b1f4cd97f8b594, work/f-x361-codex, includes F331actualsource71b2cb7d and LOCAL891151da. All358compile inputs matched before tests. Claim and running policies each256tests2skipped0. Worker exclusively owns /private/tmp/rdocx-s961-f361-codex-target, no sharing. Later canonical F334integration changes neighboring publishers but not this worker's helper contract, and actual integration must reconcile the combined source before final union.

Actual original-module Base2sevenassertions compile0 and run101,2PASS5FAIL. SharedArc and separate owned allocation assertions fail. Both actual work modes observe baseline245/noop122/real122/mixed122. Geometry and real/lexical/cancelling-producing controls pass. Foreign identity transport reaches the producing error, and generated no-op loses the retained read/role state through production. Initial six-test observations remain separately attributed, not a fabricated owned-branch discriminator. Source never changed before this actual RED.

The production diff adds complete original stable-start geometry validation and exact per-entry identity filtering, with both wrappers returning the actual carrier for an empty effective plan. The direct borrowed producer body is byte-identical to the claimed Base. Fixed and post-mutant rebuilt shipping tests each7PASS0FAIL. Both ownership modes observe baseline245/noop245/real122/mixed122. Values are actual observations, not new pinned numeric budgets. Invalid geometry, lexical changes, cancelling real edits, equal-start order, generated/foreign/sticky roles and subsequent producing refusal all remain asserted.

Twelve actual negative variants cover M1S/M1O, filter-before-validation, early-first-identity, decoded entity equality, net-output equality, sort-by-end, uncharged real composition, byte-based named-part re-admission, operation renewal, foreign no-op checking and foreign producing acceptance. Each successfully compiles and dies semantically on its intended assertion. The named-part variant fails the actual generated-role assertion and reaches the finite safety cap, independently of carrier-pointer checks. M6 and M9b temporarily alter the existing lower reservation or operation guard solely as approved negative controls. Both are removed, every358input restores exactly, and the shipping producer rebuilds before actual final GREEN. No lower change ships.

Six affected existing source/canonicalization/note controls each pass on Base and fixed or restored immutable artifacts,12actual individual1-test outcomes. Strict all-target/all-feature Clippy, all-target check, fmt, prose, all26adapters and diff checks pass on the same shipping source. Source-identical pre-mutant checks remain applicable after exact restoration. Current actual restored artifact7c72c4e7, Base2a486f105, actual profile opt1/debug2/assertions/overflow checks with default html-import/render/system-fonts features are identified in receipts. No render baseline, native application, timing or RSS claim is made.

Source/test/HLD intent is FROZEN and the product-source lease is returned to INT. Only factual plan/progress/review metadata may follow before the actual independent microscope. Plan remains approved, no prepare/integration/completion is claimed, and final workspace/source/Python/CLI/schema/native/Word/hash49/risk/CI/three-host obligations remain pending. The49entry baseline is unchanged and never re-recorded. Evidence and all variant sources/executables/receipts remain in /private/tmp/s961-f361-codex-implementation.

## Actual independent review and preparation

Independent implementation microscope pass1 report6ef182ae has0defects0smells0nitpicks. The INT read the complete report. Reviewer authenticated all4992tracked/358compile inputs, the actual Native assertion and scope/control logs, all12actual mutation sources/executables and exact restoration. Its independent immutable Base2 replay has2PASS5semanticFAIL and restored replay7PASS, with the same observed counts in both ownership modes. No Source, test or HLD change follows that review.

Prepare a sprint-final-acceptance handoff, retaining this approved plan and all named final riders. F361 has no approved provider-prefix completion shortcut and must integrate as reviewed, not done. Integration must preserve the newer canonical F334 publishers and qualify the actual combined tree with focused source/caller checks. No current-canonical or final-union acceptance is supplied by this worker preparation. AS_BUILT and SPRINT_TRACKER remain untouched, no push or baseline change.

## Actual canonical reviewed integration checkpoint

Source59599c72 and validating handoffccb927dc are integrated as99d4e8f9, preserving all newer F334 publishers. The exact reconciliation checks other357compile inputs against F334 and isolates only the reviewed F361 helper/tests in Native document.rs. No semantic conflict or new policy was introduced. Handoff is consumed and retained in custody preparation.

Actual canonical build atf1f9cf4a succeeds in387.496s, same physical canonical tree's existing target only. Every358compile input remains unchanged through build and execution. Actual artifactf3506cd6, opt1/debug2/assertions/overflow checks, runs all7new assertions and7affected existing Source/canonicalization/glossary/TOC controls successfully,14tests total. Receipt INPUTSdd1b6901 and RESULTSac72fc1a identify exact inputs and outcomes. This qualifies the earned integration interaction, not native application, timing/RSS or final union.

Record reviewed status with actual consumed handoff and integration SHA, retaining in-progress delivery and this approved plan. No F361 provider-prefix completion is authorized. All named final workspace/source/binding/Python/CLI/schema/native/Word/hash49/risk/CI/three-host obligations remain pending. AS_BUILT and SPRINT_TRACKER are unchanged, baseline bytes are untouched, no push/main merge/tag/publication. Mandatory reviewed-status policy passes256tests2skipped0, actual88.973s, receiptf4e5491f.
