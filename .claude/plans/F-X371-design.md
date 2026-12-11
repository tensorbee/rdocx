# F-X371, Preserve bookmark registry membership during TOC ID permutations

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X343
**Test gate**: regression

## Problem and actual provenance

Current Native `crates/rdocx/src/document.rs:28030-28105` selects authored TOC marker IDs in physical order, allocates canonical IDs against non-TOC occupancy and patches the model through its existing writer. The following loop removes and inserts each mapping in three identifier sets. In a2cycle1->2/2->1 it can erase a result inserted by an earlier entry. It also inserts each new ID into preserved membership even when that old ID was absent from that role. The model patch and registry operation therefore do not implement the same simultaneous mapping.

Qualified PI7 private Native observations separately show model IDs1/2 both surviving while bookmark_ids and authored_toc_bookmark_ids collapse to one member before flush. The authentic committed078 control9 uses ordinary headings and independent TOCs, no F359 policy or injected provenance. Compiler0, waited101, artifactab6f962e, exact admission2/2/0, first save and expected title/style/anchor/PAGEREF/page vectors succeed. One unchanged live rebuild refuses ambiguous duplicate bookmarks. That public string has multiple inspect return sites, so this artifact does not identify its exact internal refusal site. No second-save result exists. Both producers and all failed setup evidence remain immutable. Current Base RED and repaired causal/pipeline proof are still required.

## Spec reference

- `docs/hld/10-bindings-spec.md:2059-2106`, Native Word facade stability, rebuild reports, deterministic page targets, live/binding publication and checked TOC insertion. Also lines1535-1546, qualified generated-content namespace and BOM staging.
- `docs/hld/04-opc-and-packaging.md:2486-2516`, Checked Word operation source ownership, separate current Source/frame/resource guards and no authority from shared identifier allocations.
- `docs/hld/12-testing-strategy.md:920-945`, dynamic TOC differential and focused regressions for collision-safe reuse, multiple TOCs, allocation, ownership, current no-op and atomic refusal. Existing scoped Source controls remain applicable.
- Q-S961-INT-105/F371 in HLD14. F359 fragment reuse, property selection, geometry and known67 are separate and unchanged.

## Approach

Change ONLY the registry update portion of existing private `Document::canonicalize_toc_bookmark_ids(&mut self, template: Option<&mut TemplateMainWriter<'_, '_>>) -> Result<()>`. Keep its signature, semantic selection, ordering, checked allocation, empty/identity returns and both writers exactly in place. After the existing successful writer/reparse, convert the already generated numeric-string map to one local concrete numeric map. Its entries are locally generated decimal i32 values, so the existing numeric expectation remains an invariant, not new user parsing.

For each original role set S, compute its simultaneous image `S' = { map.get(id).copied().unwrap_or(id) : id in S }` from the UNMODIFIED original S. A concrete local closure over `&HashSet<i32>` and the numeric map can implement the three real uses in this same function. Compute all three candidate sets before assigning any. Compare all candidates with their respective originals. Only if any differs, call Arc::make_mut once and assign the three candidates. No new helper API, Rust file, module, trait, generic, flag or persistent metadata is needed.

This preserves unmapped members and maps only members actually present in each role. Do not remove all keys then unconditionally insert all values into every role. Do not cascade replacements, reverse the map, sort by numeric ID instead of physical starts, union all roles or infer membership from names. Do not change authored_bookmark_ids, authored_bookmark_names, repeated_bookmark_ids or any unrelated registry. The separate general-authored canonicalizer remains untouched.

Writer/Source errors still occur before registry assignment. The outer existing staged transaction owns receiver atomicity. No change to to_bytes normalized/self-install policy is proposed, and first-save live IDs are not required to match saved normalization. No additional parse, XML clone, Source role, reader receipt, allowance, quota or publication is introduced.

## Consumer map and three role semantics

| Role or route | Existing owner and purpose | Required invariant and proving criteria |
|---|---|---|
| bookmark_ids | DocumentIdentifiers:5854+, imported scan and reserve_preferred_bookmark_id:6374 | Occupied definition IDs follow actual model remap, unrelated occupied IDs survive, A1-A4 |
| preserved_bookmark_ids | Imported scan:6113, preserve_bookmark_id:6370, related copy callers field.rs:6804/7718 | Preserve each original member's role through mapping, never add absent old-role membership, A2/A4/A6 |
| authored_toc_bookmark_ids | restore_authored_bookmark:6382, is_authored_bookmark:6387, restore_toc_bookmark_provenance field.rs:5320 | Actual authored TOC role follows selected IDs, stale/unmapped members remain unchanged, A2/A3/A5 |
| separate authored_bookmark_ids and names | reserve_bookmark_id:6362, general canonicalizer:27937, allocator names field.rs:12446+ | Remain byte/value equal across the narrow TOC update, A4/A6 |
| normal save/rebuild | prepare_staged_package_in:31153 -> canonicalize_typed_identifiers:27929 -> general then TOC. field.rs:3712 prepares a cloned candidate | Current public old/fixed discrimination, unchanged live repeat and successful saves, A1/A5/A8 |
| TemplateMainWriter | Same prepare caller passes Some(writer), document_source -> patch_bookmark_source -> sources.read_document | Same mapping/roles with actual checked reader/writer context and Source guards, A6/A8 |
| normal writer | document.to_xml -> patch_bookmark_ids -> CT_Document::from_xml | Same exact markers/names and preserved payload, A1/A6 |
| provenance reconciliation | DocumentIdentifiers::reconcile_provenance:6806 intersects each role against actual occupied IDs, names retained | No permission invented and no missing role silently restored, A4/A5 |
| public save and package views | staged_current_output:30964, to_bytes:30987, saved_package/to_bytes_as/path routes share preparation | Preserve existing first normalization/install decision and error policy, A5/A8 |
| bindings and CLI | Existing Python rebuild/save, CLI toc rebuild, WASM no rebuild API | No new binding/signature/default. Final integrated same-input smoke, A11 |

Every actual production invocation of canonicalize_toc_bookmark_ids is the general canonicalizer tail. Its two production contexts above come from the single prepare caller. Existing unit tests also call the private normal/typed methods directly. Direct unit setup is role-state discrimination, never public admission evidence.

## Behavior contracts and compatibility

No public signature/layout/Send-Sync change. Existing `Document::rebuild_toc(&mut self) -> Result<TocRebuildReport>` and `Document::to_bytes(&mut self) -> Result<Vec<u8>>` keep arguments, defaults, error types and publication/borrow lifetimes. Existing private writer signature is unchanged. No binding or stub addition. Rust handles keep the compiler's borrow rules, and held Document clones keep independent COW state. The patch changes buggy repeated output/refusal behavior only, not the public shape or supported TOC grammar.

IDs remain existing i32 values. The allocator's checked max+1, occupied filtering and exact exhaustion text remain unchanged. Empty semantic lists and generated identity remaps do not detach the identifiers Arc. Imported zero/sparse and any admitted signed IDs retain their old admission policy. There is no rounding, float, units, Python Boolean or newly accepted numeric input. Names, bookmark pair boundaries, REF/PAGEREF/anchor strings and page caches are unchanged by this ID-only registry correction.

No XML placement is added. Existing qualified Word bookmarkStart/End and their supported owners continue through the same patch functions, preserving sequence and unknown bytes under existing writer policy. This is no new raw XML API or schema validator. Aliases/BOM, related occupied IDs, legacy form marker sources and opaque neighbors require unchanged-consumer controls, not broader admission.

## Dependency readiness

F343 is recorded done with sourceb431 and genuine LOCAL checkpoint. Recheck actual integrated ancestor and current helper/hash applicability at claim. F359 remains draft and is not a dependency. F371 may become a provider for its future composition only after actual integration and an explicitly approved genuine LOCAL gate, never by borrowing F359 prototype GREEN. Current candidate read phase grants no approval/claim/Source execution.

## Acceptance criteria

| ID | Input/setup | Expected observation | Existing callable/local evidence | Final obligation |
|---|---|---|---|---|
| A1 | Exact control9 ordinary2headings/2reverse-request TOCs on current untouched Base | Compiler0 and actual post-admission RED, fixed initial2/2/0, first save, live repeat2/0/0 and second saved XML/qualified markers/entries/pages/targets/saved inventory stable, live reads follow actual committed owner graph | Existing regression_test.rs public-only test, same original2saves/1repeat, no hidden save/reopen | Integrated Native/binding/CLI union |
| A2 | Existing private helper with physical oldIDs2,1 and3,1,2 | Simultaneous2cycle/3cycle retains complete marker pairs and exact three role images | Existing Native module tests call canonicalize_toc_bookmark_ids(None) and compare independently enumerated expected sets | No substitute for A1 |
| A3 | Physical2,3 ->1,2 chain, physical0,1 ->1,2, sparse100/200, identity1/2, empty/no-semantic | No transitive mapping, ID0 handled by old allocator, empty/identity preserve Arc, stale unmapped authoredTOC IDs preserved | Same direct helper plus actual allocated marker outputs | Final current-source union |
| A4 | Each role includes unrelated0, preserved subset onlyoneoldID, empty preserved role, separate general-authored/name/repeated state | Each role image from its original membership, no absent-role additions, unrelated registry fields exact | Concrete DocumentIdentifiers tests before/after and COW clone kept alive | Installed binding snapshot/lifetime union |
| A5 | Same public fixture live/current edit, fresh package reopen after successful second save, held original clone, imported ordinary marker names | Stable target ownership, title/page links, no fresh allocation on unchanged repeat, supported edit updates through existing path, clone remains original | Public regression plus native snapshot comparisons, same current edits as existing add/insert paragraph APIs | Actual Native/Python/CLI and Word final |
| A6 | Mixed imported preserved main/related IDs and authoredTOC, ordinary and actual TemplateMainWriter, legacy form-owned general path retained | Imported IDs remain occupied, no role promotion, both writer outputs agree on mapped marker graph and unknown payload under existing policy | Extend actual scoped_template_actual_toc_reparse_forwards_reader_facts_into_next_main_writer setup and normal counterpart, retain existing legacy tests | Source/resource/schema final |
| A7 | Occupied i32::MAX with actual selectedTOC requires next ID, invalid existing XML/writer condition | Original first error and ordering, no registry publication before successful patch, receiver/package/held clone unchanged on refusal | Existing direct/private boundary with max plus real public staged refusal/control | Final resource and atomicity union |
| A8 | Actual scoped operation reader factory, foreign/current/generated/sticky Source controls, failed patch leg | Real reader receipts retained, no authority/quota gain, identifiers untouched by failed patch, operation first error retained | Reuse actual existing Source7 selectors, extend existing scoped TOC factory with real prior checked reserve_template_text_copy(usize::MAX) refusal, prove reached failure rather than constructor assumption | Full Source/Field/F286 acceptance |
| A9 | Empty/identity/equal role images and changed mapping with held identifiers Arc | Arc::ptr_eq true for no change, old held Arc/model unchanged on change, no new metadata/payload clone | Existing fx298_noop_save_keeps_body_slots_shared plus direct new assertions | Final RSS/timing unchanged riders |
| A10 | Compiled precise wrong remap variants | Each is killed semantically by named existing caller assertion with compiler0, exact restoration and rebuilt GREEN | Mutation matrix below | Independent implementation microscope |
| A11 | Existing API/no-op/raw preservation/hash samples | No API/grammar/default/page change,49baselines expected unchanged, affected output fix labelled separately | Scoped fmt/check/strictclippy/prose/adapters/diff and focused old controls | /verify --full, hash49, three-host SemVer, Word/CI union |
| A12 | Actual integrated current source/provider consumer | A1-A10 + scoped gates and independent0D0S0N on exact source, focused canonical A1/scoped caller checks | Proposed genuine LOCAL provider gate only if INT explicitly approves and all checks pass | Every deferred final rider remains pending |

## Test matrix and next bounded implementation recipe

Batch existing Native module tests and existing regression entrypoint. First add only public A1 and direct old-state assertions against current Base. Preserve compiler and setup failures distinctly. Actual current A1 RED is mandatory even though predecessor evidence exists. Test expected role images are literal independently derived sets, not the candidate mapper called as an oracle. For2cycle full role sets stay{1,2} while subset{2} becomes{1}. For3cycle{3,1,2} stays{1,2,3}, subset{3} becomes{1}. With unrelated occupied0, chain2->1/3->2 maps oldsubset{3,0} to{2,0}, not{1,0} and not allvalues. Qualify the actual allocated map before each role assertion.

Public A1 retains its exact original firstsave -> unchangedLIVErebuild -> secondsave. Independent same-input siblings cover reopened/current/held states without changing the A1sequence. Record first normalized IDs diagnostically. Save/public XML comparisons use bytes already returned by those intended calls. Test A5 current edits use actual public paragraph insertion/style or retained heading text edit and compare changed titles plus untouched target owners. No fabricated role injection establishes public admission. Unit tests can explicitly populate private roles only to prove the private mapping contract.

Template tests use the existing real TemplateWordLineage::clone_for_staging, ScopedWordOperation::with_template_word_inputs, TemplateMainSources and TemplateMainWriter setup. Pin actual output/reader source and subsequent checked replacement text as the existing test does. Qualify a real capacity/error result before asserting the failed patch guard. If that factory cannot reach the intended Source leg, preserve the premise failure and complete a valid existing factory discriminator before claiming A8. No production hook or new Source allowance is authorized.

Minimal product change follows only after earned RED. One lower-free Native lib+regression build can batch selected tests. No workspace/oracle/Word/RSS/hash campaign per worker. Preserve compiler/artifact/input/membership and verified bounded own-child/wait receipts. Rebuild restored shipping state after mutants. Existing fx298 no-op COW, scoped TOC reader, TOC namespace/owner tests and error controls are affected guards. Do not import any private F359 whole file or candidate policy.

## Test plan

| Timing | Category and proposed selector | Observation |
|---|---|---|
| Current Base then fixed, local | Existing regression entrypoint, new fx371_reverse_toc_saved_repeat | Exact ordinary control9 source and public call sequence, labelled live-ID premise correction only, current post-admission RED then complete saved-repeat GREEN |
| Current Base then fixed, local | Existing Native module, new fx371_toc_registry_role_images | Literal2/3cycle, chain/zero/sparse, empty/subset/unmapped role images and other-field equality |
| Fixed local | Existing Native module, new fx371_toc_registry_context_and_error_guards | Normal/scoped writer contexts, actual reader continuation and first error, held clone and Arc no-op |
| Fixed local | Existing fx298_noop_save_keeps_body_slots_shared and scoped_template_actual_toc_reparse_forwards_reader_facts_into_next_main_writer | Existing no-op identity storage and Source receipt contracts retained |
| Fixed local | Existing Source7 selectors from authenticated PI7 CONFIG | Identity/no-op reuse, geometry-before-filter, real/cancelling edits, no renewal, foreign, generated and actual backing behavior |
| Local mutation | M1-M10 below | Compiler0 plus named semantic assertion, exact restore and rebuilt positive corpus |
| Scoped completion | /verify --scoped F-X371 | Feature-bound fmt/check/strictclippy/prose/adapters/diff and independent microscope, no broad suites |
| Integrated provider | Explicit A12gate after actual source integration | Focused ordinary public pipeline and affected scoped/role guard results on exact integrated source |
| Final sprint | /verify --full and named final risk union | Native/Python/CLI/schema/Source/Word/hash49/CI/SemVer/F286 and delivery, not per-worker qualification |

These new selector names are proposed existing-module tests, not implemented callables or executed evidence. The product methods they invoke already exist and are listed above. No missing proposed helper can count as semantic RED. The three existing test-families can be compiled together in one selected Native lib+regression command after source freeze.

## Meaningful mutation matrix

M1 retain original sequential remove/insert -> A2cycles. M2 insert every value into absent preserved role -> A4empty/subset. M3 skip authoredTOC role mapping -> A3chain. M4 skip occupied mapping -> A3chain/actual allocation. M5 skip preserved mapping -> A4subset. M6 reverse mapping -> A2threecycle. M7 transitively apply mapped values -> A3chain. M8 replace roles with only mapped values -> A4unrelated0. M9 update registry before failed patch -> A7/A8actual first error with unchanged role snapshot. M10 always detach identifiers even on unchanged images -> A9Arc control. Every kill needs actual compiler0 and a named real-call assertion. Equivalent/unreached variants are not kills and need a discriminating replacement, not a fabricated total. Exact source restoration and positive rebuilt corpus required.

## Resource and error contracts

The local numeric map is bounded by actual generated remap entries. Computing three complete images adds three owned HashSet allocations and actual entry/capacity growth, each with at most its original role cardinality before deduplication. These allocations are additional to the existing occupied-set clone and any Arc COW of the complete DocumentIdentifiers. Account for actual len/capacity and element/backing sizes in deterministic local observations if reported, without calling them allocator/RSS totals or uncharged clones. No model/XML payload clone is added. Time is one map build plus one pass over each role, aside from existing semantic scan, allocator, writer/reparse and Arc COW. This does not claim whole-save linearity or timing/RSS bounds. No payload/XML/model retained beyond existing operation. No fixed cap, borrowed credit, role authority or fallible-refusal policy is added. Ordinary allocation behavior is unchanged, no OOM promise or try_reserve fallback is invented.

Preserve original semantic scan/checked allocation BEFORE writer, writer BEFORE role assignment, and caller stage/flush/reconcile order. Max-ID failure occurs before writer. Source/writer failure cannot install candidate roles or receiver changes. The mapper must never use hashes, pointer identities, names or equal bytes as permission. COW equality checks decide whether to detach existing identifier storage only.

## HLD impact

- `docs/hld/10-bindings-spec.md`: simultaneous registry-role preservation, staged TOC save/repeat and unchanged public install policy.
- `docs/hld/12-testing-strategy.md`: cycle/chain/subset/absence and actual public pipeline/Source guards.
- `docs/hld/04-opc-and-packaging.md`: role remapping grants no Source authority and preserves writer-before-publication ordering.


## Risk routing

Shared semantic multiple consumers and collection ordering require actual same-input ordinary/scoped/save/rebuild/reopen comparison and pinned source facts. Serializer integration requires existing qualified writer/schema-order and unmodeled preservation controls, final integrated schema/Native checks. Cached ownership/provenance requires held/fresh/current/clone and save/reopen comparisons without inferring authority. No public API, dependency, binding, feature, trait/module/file, units or layout algorithm change. Deterministic existing page results are correctness controls, not a new pagination claim. Final risk union stays with INT.

## Hash harness and final acceptance

Expected unchanged49existing deterministic baseline entries, no recording. The intentional behavior commit labels old admitted-live refusal versus corrected repeat stability and private role loss correction. Any actual harness delta requires attribution and review, never automatic repin. Final /verify --full, workspace tests excluding both binding extension crates, complete Native/Python/CLI/WASM, schema/Word16.115, F286NativeAll/PythonAll/RSS/timing in final quiet window, single authorized hostedCI push/dispatch and three-hostSemVer/version/review/close remain INT-owned and pending. No final evidence is produced in this read-only phase.

## Contract closure and open decisions

All registered promises map to A1-A12. Three roles and both physical writer branches have real callers. There is no external parity claim or public API addition. Numeric/set semantics have explicit examples and all added work is operation-local. Historical producer evidence is not current Base acceptance. Independent contract review and implementation microscope must be different authors.

Recommendation: adopt the concrete simultaneous-image change with no new product API, then enforce current A1RED/GREEN and subset role controls in the normal approved implementation lifecycle. The genuine LOCAL provider gate is proposed solely to unblock an integrated dependency for F359, never to waive its own fragment/property/geometry/known67 debt. INT must explicitly approve that gate in the authoritative plan before a completion checkpoint. No product choice remains for the absent-role rule: preserve original membership, do not invent a role. If the current public control still fails after correct roles, stop and return actual cause. Do not widen this story or declare its public gate passed.

## Implementation checklist

- [x] Independent clean contract review and INT approval of sole canonical plan.
- [x] Claim/start against actual completed F343/current prefix and pin all inputs.
- [x] Current Base public and direct RED with valid admission.
- [x] Minimal existing-function repair and all A1-A9 controls GREEN.
- [x] Ten meaningful compiled mutations or independently justified replacements, exact restoration/rebuilt GREEN.
- [x] Listed HLD intent, scoped strict gates and independent0D0S0N microscope.
- [x] Prepare/integrate and actual focused LOCAL gate only under INT workflow authority.
- [ ] All final integrated riders, unchanged49baselines and delivery after final acceptance.

## Answered INT closure item

O1 concerns only an unreached assertion, not a new product finding. Historical control9 ends before second save and before final_inventory==after_save. Existing to_bytes installs its staged candidate only when normalized is true (document.rs:30987-30999). Existing successful rebuild commits a prepared/reopened candidate (field.rs:4032-4034). Consequently first-save live unswapped IDs2/1 may legitimately become normalized1/2 after a successful rebuild even while both saved marker graphs remain exactly stable. No current execution of that leg exists. Preserve the original389packet/test verbatim. Recommendation for the new F371 contract is stable complete saved inventory/markers, unchanged names/text/owner selection and live IDs consistent with the actual committed model, without inventing a firstsave install requirement. INT has explicitly adopted this labelled design-premise correction: formal F371 compares FULL first/second saved XML, marker/name/target/page/count/saved inventory. Live after-repeat must correspond to the actual committed owner/model/markers/roles and retain names/text, while numeric IDs may reflect legitimate prepared-candidate normalization. This is a contract ruling, not downstream execution credit. Do not silently relax any reached original expected value or assert this static possibility is a measured failure. A successful current fixed run must disclose both live stages and actual commit behavior.

## INT canonical draft adoption

INT read the complete final candidate9aceef42, handover09189663 and authenticated3member manifestfaae3fe0 plus all358current compiler inputs. Adopt this sole draft, with no approval, claim, Source or acceptance inferred. Candidate author331 cannot independently review it. Another actual agent must perform full contract review before approval. Every first-save/live-ID O1 correction is explicitly attributed above and historical389evidence stays immutable.

INT corrects proposed numeric fixture premises before execution. An unrelated occupied99 would make the existing allocator start100, invalidating low-ID cycle/chain examples. Use unrelated occupied0 for those actual fixtures and independently assert the generated map before expected role images. Other unrelated nonbookmark fields may still use99. Physical0,1 maps1,2 under existing policy. No original executed value or acceptance expectation changes. Exact spec sections/lines are supplied above and worker HLD impact is exactly the three listed files, with HLD14 dependency/intake owned by INT metadata. Actual current Base semantic RED/fixed GREEN, normal and scoped error premises, ten meaningful compiled kills, independent clean implementation review and strict gates remain due.

The proposed genuine LOCAL provider checkpoint is not yet approved by draft adoption. It requires independent contract closure and explicit INT approval, then actual current A1saved-repeat pipeline and role/COW/Source/error controls, scoped gates, clean microscope and integrated source ancestor. F359 still retains every own fragment/property/geometry/known67 and final obligation. No full workspace/oracle/final rider or delivery is performed or waived here.

## INT contract and genuine LOCAL provider gate approval

Actual independent full pass1 by nonauthor334 is report0e927ef2, zero defects, zero smells and zero nitpicks. INT read it fully and authenticates exact reviewed draftffe27a8c, ten sealed contract inputs and358unchanged current compiler inputs. No confirmation pass is required. Approve the simultaneous original-member role-image contract and the explicitly attributed O1/numeric fixture premise corrections. Existing signatures, original selection/allocation/writer stages, Source authority and all final riders remain unchanged. No implementation result is supplied by this approval.

Explicitly approve A12as a genuine LOCAL provider checkpoint ONLY after current Base post-admission public/direct RED, fixed complete saved-repeat A1and all A2-A9 role/context/error/COW controls, ten meaningful compiled kills or independently justified actual replacements, exact restoration/rebuilt GREEN, listed three HLD changes, strict scoped gates and actual independent implementation microscope0defects0smells0nitpicks. Integrate through the normal validated prepared handoff. Authenticate source/evidence applicability and perform only affected focused canonical reconciliation, including actual ordinary saved-repeat and scoped/role obligations when integration changed their inputs. The completed provider source must be an ancestor of F359consumer Base. No unresolved current public or real Source/error premise may qualify as a passed gate.

Only after that genuine gate passes may INT set existing run state completed and BACKLOG/CURRENT done, clearing owner while this plan stays approved and named final debt remains pending. No AS_BUILT, SPRINT_TRACKER, final plan completion, oracle/fullworkspace/Word/CI/F286/measurement/SemVer claim follows this prefix exception. F359 retains every own fragment/property/geometry/known67 and B1-B3 obligation. Claim still requires current clean preconditions, actual doneF343, fresh exclusive worktree/target and approved-status policy. No Source continuation is implicit before the explicit normal worker grant.


## INT local implementation and independent microscope acceptance

INT fully read actual independent implementation pass1 by nonauthor334, report SHA-256 a46d41a41b174dd8a91f1a706e2eba228abed189cfaa63319f709bd690146c4b, zero defects, zero smells and zero nitpicks. INT independently reauthenticates all5089 frozen input paths from INPUTS977c45cf with zero mismatches. No confirmation pass is required. Native6ba15d67 and regression4cf93e2b are the reviewed shipping sources. Exact concrete test alias inverse preserves the earlier regressionec14e148 and all assertions, fixtures and literals.

Actual current Base2 supplies five qualified semantic RED and sixteen passes after compiler0. Fixed1 and restored shipping supply the same21 actual passing functions. Ten compiled variants have distinct named semantic assertion101 outcomes, including actual failed-writer publication and equal-image COW. Earlier setup, transport, supervisor and lint failures remain immutable and earn no semantic credit. Strict4 supplies all six scoped gates0 plus two fresh public saved-repeat/edit passes. Its nineteen consumed observations are fifteen Native functions and four unchanged regression controls, not nineteen new executions. All three listed HLD intent changes were reviewed.

Prepare and integration remain the next normal workflow steps, with original claim Base77128f0b retained. The approved A12 genuine LOCAL provider checkpoint is still conditional on validated integration and exact applicability reconciliation. No LOCAL completion, owner clearing, final acceptance, delivery ledger, full suite, oracle, hash49, Word, CI, SemVer, F286 or measurement claim is made by this acceptance of local implementation. Every named final rider remains pending and this plan stays approved.

## Actual integrated genuine LOCAL TOC registry provider

Actual local source integrationbf5da5414a9b6fb9f8dc14a83dc8c11ff48fde96 consumes behaviorc4074e19 and prepareda32c698d from original claim77128f0b. Structured handoff3550194e is durably consumed under s961-f371-formal-integration and absent from canonical source. The squash has no conflict or semantic reconciliation. All358integrated compiler inputs and all three HLD intent files exactly match the actual independently reviewed worker. Canonical neighbors after the claim changed planning and review metadata only. No product caller, Source dependency or configuration changed. Applicable local evidence is consumed as worker execution, not a new canonical run. No affected integration reconciliation remained unperformed.

Current Base2 has five genuine semantic RED after compiler0 and sixteen passing controls. Fixed1 and restored shipping have the same21passing functions, including complete ordinary saved-repeat A1, edit/reopen/held A5, literal role images, equal-image COW, actual scoped reader continuation and separate qualified Text/Word/max-ID/error guards. Ten precise compiled variants fail distinct named assertions, including failed-writer publication and no-op detachment. Strict4 has six affected scoped gates0 plus two fresh public passes and nineteen precisely consumed unchanged observations. Every earlier setup, transport, supervisor, stale or lint failure remains immutable and earns no kill or current GREEN. Full different-author implementation microscopea46d41a4 reports0defects0smells0nitpicks. Root FULLread and independently authenticated all5089review inputs, all69preparation members and all5139durable prepared-worker members70f23a9b, plus seven full prior archive outers.

Prepared-facts, integration-phase and reviewed-status policy runs each actually pass256tests with2skipped. The reviewed logdbe663fc82bc8543aba25c92bd7d6a9b420830dd8b965431cdac38fb56af1f46 binds this integrated source. No pending oracle-only requirement supplies this local gate.

INT confirms the explicitly approved A12genuine LOCAL provider gate passes on the exact integrated source. Record dependency status completed/done with owner cleared while the plan stays approved. Any future F359claim must verify actualbf5da541source ancestry and this completed provider checkpoint at its own Base. F359retains all own fragment/property/geometry/known67 and B1-B3 obligations.

Full NativeAll/PythonAll, CLI/WASM/installed bindings, Word16.115F322with F320step10and F329W1/W2, schema/Source/resources, unchanged49hash/seven samples, hostedCI, three-hostSemVer, F286oncequietfinal NativeAll/PythonAll/RSS/timing, /verify --full, /sprint-review and final delivery remain pending. Baseline49a15fbb00 remains immutable. No AS_BUILT/SPRINT_TRACKER entry, final plan completion, external oracle acceptance, push, main merge, tag or publication. Completed-status policy must pass against these exact records before any dependent claim.

Actual completed-status policy passes256tests with2skipped, logad09140c. Return-to-implementation phase policy independently passes256tests with2skipped, logbdbd12f4. Plan stays approved and every final rider remains pending. This is the approved LOCAL provider checkpoint, with no delivery-ledger or final acceptance claim.
