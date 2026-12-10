# F-X372, Align template callback aggregate expectations with original owners

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X365
**Test gate**: regression

## Problem and actual provenance

The two current canonical integration aggregates retain callback part expectations from before F365. Three126rows and seven70rows expect newly allocated copied parts. F365delivers complete original public paragraph locations instead. Current exact normal integration artifacta12bd7316f3afd6711447580bc1f8fcf10ac14066a4295a3c56ca9b0fcf1f36d from the frozen F338tests2producer actually compiles0, executes both full functions and fails101at their unchanged complete vector equality assertions. Parsing both assertion vectors shows all ten changed rows differ only in calls-vector part names. All196actual/expected row cardinalities and every non-callback byte agree.

The producer is private committed29da9a9ac0ffab13af6dd0844851fc890aa9ba54plus two appended test-only regions, never a new canonical execution. The normal Native source prefix is exact, added Native items are cfg(test) and excluded from its normal dependency, and original aggregate functions/fixtures/expected arrays are unchanged. Extra integration helpers are local to their separately appended test and cannot shadow either aggregate's helpers. PINS authenticates current358inputs equal to the producer's committed Base, exact original prefixes and complete441evidence members. This supports reuse of the applicable Base failure, not an unqualified current whole-binary pass or a newly executed worker result.

## Spec reference

- `docs/hld/10-bindings-spec.md:2985-3004`, render_template_with_formatter's original complete public location, actual allocation provenance, final physical order, original resolution and no Source authority.
- Approved `.claude/plans/F-X365-design.md:74-84`, Transport through normalization and allocation. Every copied full internal key maps to an already-qualified ORIGINAL public value, including actual copy-of-copy, no filename recovery.
- `docs/hld/12-testing-strategy.md:1428-1456`, complete structural template consumers, physical ordering, logical shared-owner evaluation, namespace/identity preservation and atomic refusal. Full original-location proof also comes from the named current F365unit controls below, not from summary strings alone.
- HLD14 Q-S961-INT-106/F372 and registered regression gate. HLD14intent already states this bounded maintenance.

## Approach and exact owned scope

Change only part-name substrings INSIDE calls vectors in ten existing literal expected rows in `crates/rdocx/tests/integration_test.rs`. Fifty callback entries change, not ten scalar entries. No fixture, helper, assertion, function, input/data/count, sort, loop, observed formatter, execution route or product source changes. No test file/module, API, generic, feature or dependency is added.

LITERAL-INVENTORY.json supplies every before literal line, proposed literal line, source line, callback index, kind/path/occurrence, old part and independently derived original part. Construct proposed values from each fixture's actual original owner contract, then compare with actual output ONLY as corroboration. Do not copy an observed complete output row as the oracle. At implementation preflight match exact old literal contents before editing, since line numbers alone are not authority.

| Aggregate row, current source line | Changed callback entries | Original public part |
|---|---:|---|
|126 L40-X8b formatter,36178 |39 | /word/header1.xml |
|126 O9-copied-header-scalar formatter,36209 |1 | /word/header1.xml |
|126 T5-control-cell-without-field formatter,36252 |1 | /word/header1.xml |
|70 A4nested ranges,37355 |2 | /word/header1.xml |
|70 A4superseded footer scalar nested,37358 |2 | /word/footer1.xml |
|70 A10X8b formatter,37372 |1 | /word/header1.xml |
|70 A21G2 formatter,37380 |1 | /word/header1.xml |
|70 A12control table cell without field formatter,37390 |1 | /word/header1.xml |
|70 A12scalar beside text box field formatter,37392 |1 | /word/header1.xml |
|70 A12text box scalar beside field formatter,37394 |1 | /word/header1.xml |

Preserve all186other literal rows and every other byte of these ten rows. Body callbacks and first-copy callbacks already naming their original part remain exact. Copied names such as header1-merge-1.xml and nested header1-merge-2-merge-1.xml MUST remain in expected output/package/relationships/section/reference fields. This is not a runtime normalization, a strip-calls comparison or a general filename suffix rule. Header, Footer, TableCell and TextBox kinds remain distinct, as do full order, path spelling and occurrence numbers.

## Independent original-owner derivation

F331's authored constructor at integration_test.rs:35092-35128 starts a new Document and installs its original default header, with no original copied header. Its specific L40/O9/T5call sites at35616-35621,35282-35293and35906-35917put the scalar in that original header or its actual cell. F329's authored constructor at36639+also creates a fresh default header and optional default footer. Its nested body fixture at36786+copies those actual originals, including a genuine copy-of-copy. The footer scalar originates in the original optional footer, not its destination part. Document::set_header/try_set_header and set_footer/try_set_footer at44902-44930select default slots. hdr_ftr_slot_metadata at45902-45924names their actual initial parts header1.xml/footer1.xml. Existing complete package expectations independently retain those original definitions and their copied destinations.

F365production mapping is source/owner-based. Template render initializes story_origins with exact(kind,original part) keys at template.rs:2906+, registers each actual source/destination allocation batch at2964-2978, then obtains the original program through that exact mapping at3098-3106. inherit_template_callback_locations at2496-2548maps copied full internal keys to the original full public values, validates hierarchy/conflicts and publishes only a complete metadata batch. It does not strip -merge or choose a part by a similar stem. Current callback delivery at1601-1619uses that complete value.

Existing fx365_actual_copied_header_footer_and_notes_keep_original_public_locations at document.rs:111405+queries expected full locations on an independent original Document, resolves them there, asserts actual allocated copies and validates each delivery. It actually PASSes on the authenticated338tests2cfgtest artifact. Current fx365_nested_actual_header_copy_chain_keeps_checked_original_identity at111592+independently queries original body/header/footer locations and checks complete copied-chain values/resolution, occurrence order and actual multiple header/footer allocations. Its source is verified, but it was NOT executed in338tests2. Require its applicable local execution below. The shared model Arcs distinct-original-slot control at111576+and first-factory coverage test at111686+protect physical owner distinctions, not name recovery.

Same-stem independent ORIGINAL owners cannot be collapsed by this maintenance: no runtime map changes, no string normalization and no wildcard replacement occur. Exact original-program keys remain separate even if an original's literal name already contains -merge. The finite inventory applies only to the ten named fixtures, which independently create the default original parts. All other original-owner cases and package labels remain byte-identical. This is a source/scope preservation proof, not a newly executed arbitrary-name fixture. A future requirement to add such a fixture would need separate scope authorization because this story explicitly changes only the fifty literal fields.

## Consumer map

| Consumer | Exact existing callable and context | What this story changes or preserves |
|---|---|---|
|126case vector | template_range_first_copy_keeps_its_bookmark_names, integration_test.rs:34744-36268 |3expected calls rows only, all126constructors/outputs/assertions retained |
|70case vector | template_range_copies_get_their_own_header_and_references, :36271-37419 |7expected calls rows only, all70constructors/outputs/assertions retained |
| Native formatter | Document::render_template_with_formatter and F365map/inheritance | No behavior/default/error/signature or publication change |
| Full original identity | Current F365actual copied/nested/shared-Arc/factory controls | Complete public values remain the independent oracle behind finite expected parts |
| Scalar/Field/Source | Existing Source7, F365same/next-operation guards and UNCrole integration | Existing authority, counts, refusal and output policy remain untouched |
| Python/CLI/WASM | Existing bindings, no Native formatter binding added | No exposed method, stub, payload or compatibility delta |
| F338consumer | Formal claim after actual integrated F372provider | Its own28success refusals/B12text/3DML/2shifted/X2/geometry/copy obligations remain separate |

## Behavior and API contracts

No public, doc-hidden or crate-private API/signature/layout changes. Existing formatter receives TemplateFormatContext and mutable MailMergeFormattedText under unchanged lifetimes and error/atomic publication. No numeric conversion, unit, rounding, default, omitted/None behavior, container ordering or supported XML grammar changes. Counter path and occurrence integers retain their old values exactly. No collection filtering or same-consumer round-trip is promoted to external parity.

No XML placement/namespace/Source allocation/validation code changes. Old refusal rows remain literal exact. Fields beside scalars, raw/unqualified text boxes and callback errors retain their existing policy. Raw output/cache strings and copies in both vector reports stay verbatim. Test expected-string storage becomes shorter at fifty entries, with no product resource or runtime budget effect and no performance claim. No new Source admission, copy work, authority or quota.

## Dependency readiness

F365is actually done with integrated original-callback source58ba4556and genuine LOCAL checkpoint. Recheck its source ancestor and current interface/function applicability at claim. Approval alone does not imply completion. F338now depends on F372but F372does NOT depend on F338. It consumes historical unchanged-production Base evidence as evidence only, so no dependency cycle or unapproved F338provider is introduced. F371remains separately approved/unclaimed for a conflict-free wave.

## Acceptance criteria

| ID | Input or setup | Required result | Local evidence and final boundary |
|---|---|---|---|
| A1 | Exact ten row inventory/fifty fields | Only those part substrings change, entire other code and186rows exact, every other byte of ten rows exact | Literal before/after masks and diff, independent review. No runtime normalizer |
| A2 | Original default header/footer fixtures, cells/textbox and nested chains | Each expected part is its independently qualified original public owner, kind/path/occurrence/count/order unchanged | Contract/constructor/full-location proof, actual current copied/nested controls |
| A3 | Both complete126/70functions on actual worker | All196rows execute and complete exact full-vector equality PASS with no exclusions | Applicable old Base101retained, actual fixed compiler0/aggregate GREEN required |
| A4 | Imported/copy graph and same-stem/nonchanged owner contexts | Copied part/relationship/reference labels remain exact outside calls. No name-stripping algorithm or owner collapsing | Source scope/diff plus unchanged full row graph and existing distinct-original/full-location guards |
| A5 | Actual F365callback and Source/Field guards | Current full original location/resolution, copy-of-copy, COW owner distinction and same/next-op Field/Source/error behavior retained | Existing named Native selectors, Source7and UNC. No inherited unrun test relabelled PASS |
| A6 | Frozen Base/proposed/final code/artifacts | Producer identities and any reuse applicability exact. No Source behavior, current prefix or expected-output wholesale substitution | Source358/function hashes, profiles/commands/membership/PID/wait receipts, exact restored inputs where applicable |
| A7 | Scoped floor and independent contract/implementation microscope | Approved design, all scoped gates and independent0D0S0N on exact literal changes | Normal lifecycle, no author selfreview or product mutant theater |
| A8 | Actual integrated genuine LOCAL provider | Both FULLaggregates and applicable full-location/Source/UNCguards PASS on integrated ancestor with actual reviews/strict evidence | Only INT may checkpoint done to unblock F338. Final union and delivery ledgers remain pending |

## Discriminating test matrix

| Case | Required distinction | Plausible wrong correction rejected |
|---|---|---|
| L40actual40body+40header callbacks | Change39copied header labels, keep all80occurrences/count/order | Treating ten rows as ten entries or dropping later callbacks |
| Nested header and nested footer | Copy-of-copy resolves to actual original header/footer separately | One-level-only rewrite, wrong Header/Footer part or name-stem stripping |
| TableCell/TextBoxformatter rows | Same original owning part but original kind/path/occurrence untouched | Converting every callback kind to Header or weakening location projection |
| Full196expected vectors | Output/graph/parts/refusals equality retained | Masking calls, wholesale actual-as-expected replacement, broad package rename |
| Existing full-location/Source guards | Complete original identity and authority distinct from summary strings | Comparing only part names or granting source from metadata |
| Unrelated original/copy labels | Literal differences only within selected fields | Global -merge stripping or broad regex replacement |

## Test plan and evidence reuse

The existing F338tests2Basefailure can be consumed only while its exact normal production boundaries, aggregate bodies/inputs/expected arrays, profile and artifact receipts remain applicable. PINS records current all358equal to its committed Base. Do not relabel its private29da producer as fresh canonical or run another Base merely to capture the same failure. If any relevant input/provider changed at actual claim, re-pin and rerun affected old expectation functions before correction. Never skip an affected required test because old evidence exists.

After approved claim, apply only anchored inventory literal edits. No new test/helper or product code. Compile the existing integration and Native lib artifacts once as required for selected functions, on a fresh exclusive worker target. Run both full integration selectors and template_unc_hyperlink_reference_roles_follow_original_operands. Run existing Native fx365_actual_copied_header_footer_and_notes_keep_original_public_locations, fx365_nested_actual_header_copy_chain_keeps_checked_original_identity, fx365_shared_model_arcs_keep_distinct_original_physical_slots and fx365_first_factory_correspondence_requires_complete_model_and_program_coverage, plus fx365_metadata_preserves_same_and_next_operation_field_budget_and_authority and fx365_metadata_does_not_renew_field_work_in_a_later_operation. The latter two preserve actual Field scope/input/work and sticky boundary. Run Source7identity/geometry/real-edit/no-renewal/foreign/generated/backing selectors already named in338CONFIG. Keep actual memberships and each result distinct, no whole Native or workspace suite per worker.

No product mutation campaign: fifty literal expected fields have no product branch to mutate. The actual old101/new complete-vector GREEN plus independent original-location oracle and exact edit boundary supply discrimination. A temporary reverting-one-expectation demonstration would only mirror the assertion, so do not manufacture a mutant kill total. No product test/refusal/output change is hidden by that justified test-only scope.

Run /verify --scoped F-X372, appropriate fmt/check/strict all-target/all-feature Clippy/prose/adapters/diff floor and independent implementation microscope. Scope no new source documentation examples or metadata API. Source freezes during Cargo, use pinned1.97.1/locked/offline/jobs2/stack8MiB/semanticopt1and verified bounded own-child/wait receipts. No unnecessary broad suite/oracle/Word/RSS/hash campaign. Final Native/Python/CLI/WASM/Word/schema/Source/resource/hash49/CI/SemVer/F286/fullverification/review/delivery union remains INT-owned.

## Proposed genuine LOCAL provider gate

The gate is not satisfied by registration, stale-array diagnosis, a masked diff or current one-row examples. Require all A1-A7, both unfiltered FULL126/70aggregate functions actually GREEN, applicable actual full original copied/nested/independent-owner/Source/Field/UNCguards, clean different-author reviews, strict scoped checks and actual focused integrated results on exact source. INT may reuse applicable worker evidence only with verified source/config boundaries and must prove the integrated source is an ancestor of F338claim. Until then F338formal claim remains blocked, though isolated draft prototypes retain their own authorization. No AS_BUILT/SPRINT_TRACKER/final plan completion or delivery ledger before final acceptance. The plan remains approved at a provider checkpoint with every final rider named pending.

## HLD impact

None. HLD10and approved F365already state correct original-public callback policy. HLD12already requires physical template ordering and existing logical-owner assertions. No product intent changes. HLD14registered intent is already correct, so implementation needs no idempotent semantic rewrite or new story scope. Workflow plan/progress/review/handoff are normal feature-local artifacts, not shared delivery ledgers.

## Risk routing

Shared semantic consumers and collection ordering: exact whole-vector comparison, correct original context and preserved kind/path/order/count. Cached original projection: use existing full-location source-qualified tests without changing that projection or claiming summary strings prove identity. Completion/evidence adoption: relevant status policy after each INT-owned transition, exact producer/source/config adoption. No parser/serializer, public API, binding, layout, units, dependency, trait/generic/module/file or performance behavior is changed, so no new such rider is earned. Existing inherited final risk union remains pending.

## Hash harness

Expected unchanged49entries because product bytes and samples are unchanged. Never re-record. A labelled F372test-only commit states the finite expected-metadata correction, no product output delta. Any actual final harness difference still blocks until separately attributed, never accepted by this test maintenance. Final three-host SemVer remains due without a proposed surface/version change here.

## Implementation checklist

- [x] INT adopts sole canonical draft, independent contract review and approval.
- [x] Claim only after actual365ancestor and safe exclusive integration-test resource wave.
- [x] Pin Base and applicable original101evidence, no unproved reuse.
- [x] Edit exact50part fields within ten expected rows, all other bytes/code unchanged.
- [x] Both full126/70and applicable independent original-location/Source/UNCguards actually PASS.
- [x] Scoped strict floor and independent0D0S0N microscope.
- [x] Prepare/integrate, actual A8provider gate, final rider debt explicit.
- [ ] Final union/review/delivery only when genuinely complete.

## Contract closure and open questions

All registered promises map to A1-A8. No API/unit/XML/ownership/publication contract is added. Fifty values are derived independently from actual original constructors and F365contract, then corroborated by the already executed output. Historical Baseproof does not claim new execution. The finite field inventory contains no generic name-recovery policy and preserves all graph/copy labels. No unresolved product choice needs a user question. Remaining prerequisites are adoption/review/approval, current claim applicability and actual fixed/integrated execution.

F338's own28desired-success refusals, B12diagnostic difference,3bodyDrawingML and2shifted callback failures, original source mapping, requested-index coverage, B15/X2and full A1-A8remain independent. F372does not repin its private tree or authorize future semantic rows such as old textbox refusals to change under this test-only maintenance. Any later deliberate F338behavior expectation update belongs to its separately reviewed labelled correction, never this ten-row scope. F371remains parked approved/unclaimed with no worker or target created.

## INT sole draft adoption

INT read the complete candidateb554862f/handover18cfb5a8 and authenticated5member manifestff47d310 plus all358current source inputs. Adopt this sole draft, with ten affected calls-vector fields containing50individual part-name entries, not ten scalar replacements. Root independently verifies every changed-row non-call prefix/suffix is exact and reads the existing365original-public contract. Original constructor/default-slot proof and full-location guards remain the independent expected-value basis, observed output only corroborates.

No Source, plan approval, aggregate GREEN, LOCAL checkpoint or final acceptance follows draft adoption. Another actual nonauthor must perform full contract review. Formal implementation must reauthenticate Base/source/fixture/config applicability and preserve the genuine29da producer label when consuming old exact-boundary101evidence. Current Source358 matches that producer, while new metadata commits are not new runtime. The proposed test-only LOCAL provider gate requires explicit later approval and actual fixed full196row/context/Source/strict/independent/integration proof. F338own coordinate failures and every final rider remain separate.

## INT contract and genuine LOCAL provider gate approval

Actual independent full pass1 by nonauthor334 reports zero defects, zero smells and zero nitpicks, corrected report4334dae1. INT read it completely and authenticates all10contract inputs/358source inputs, finite50entry inventory and actual441producer evidence. The original reportfa7e7eae is preserved, with only its accidental F338known67attribution removed by the same actual reviewer, no new pass or verdict change. Known67belongs F359and is not an F372orF338obligation. No confirmation review is required. Approve this exact tests-only contract under the standing ruling, not an implementation result.

Explicitly approve A8as a genuine LOCAL provider exception ONLY after actual A1-A7, both complete unfiltered126/70functions GREEN, applicable full original copied/nested/distinct-owner/factory/Field/Source/UNCguards, exact finite literal-only diff, strict scoped checks and independent implementation microscope0defects0smells0nitpicks. Preserve source/config/producer applicability and every new runtime result. Integrate by normal validated prepared handoff and authenticate exact integrated evidence boundaries, running affected focused reconciliation only when relevant inputs changed. The integrated source must be an ancestor of F338claim. Registration/approval/literal diagnosis alone cannot qualify.

After that real gate passes, INT may record existing run state completed and BACKLOG/CURRENT done with owner cleared while this plan stays approved and every final rider pending. No AS_BUILT, SPRINT_TRACKER or final plan completion before actual final acceptance. This test-only maintenance changes neither product semantics nor hash49baselines and cannot authorize private F338array repins or fix its own coordinate refusals. Claim still requires current clean preflight, actual completed365ancestor, safe exclusive integration resource, fresh tree/target and approved-status policy PASS. No Source grant is implicit.

## Actual formal local gate and independent implementation review

Formal worker work/f-x372-codex retains immutable claim c0f1db58. INT read complete semantic handoverb5fa108f and authenticated all416members manifest7443fa42, both actual executed artifacts and every one of16positively listed, waited one-test passes. These include both unfiltered full126/70assertions, UNC, six F365and seven Source guards. Native63b32f29 and integration26925e0f are new formal-worker artifacts, separate from historical29da Base RED. Root independently reconstructed the entire current integration file from the before image and approved ten-row inventory, exactly50part entries and no other bytes. All other357compiler inputs and frozen tracked paths remain exact.

INT read complete strict handover933c438f and authenticated all22members manifest8fd2c1b0. Six actual bounded checked children pass: scoped rustfmt, all-target/all-feature check, strict same-scope Clippy, prose, adapter sync and diff. Source remained frozen and earlier416/artifacts stayed exact. Historical first compiler has actual exit0 but no explicit compiler deadline or recorded PGID. Preserve that supervision limit, without inventing a receipt or promoting semantic opt1 durations to timing/RSS acceptance.

Actual different-author full microscope pass1 is zero defects, zero smells and zero nitpicks, reportbc1b1f23. INT read it completely and reauthenticated both sealed input sets and all5056worker paths. The reviewer disclosed earlier F331/126authorship and audits this new F372literal-only correction, independently deriving original default owners and checking F365full-location evidence. No F372candidate, patch or runtime was authored by that reviewer. All six aspects and A1-A7local obligations pass. No confirmation review or product mutant campaign is needed for this unchanged executable behavior.

The actual validated batch integration and A8provider checkpoint are recorded below. Keep the plan approved, final checklist unticked and final rider debt explicit. Formal F338claim must verify the integrated ancestor at its actual Base. Consume unaffected actual worker evidence without a second broad verification or identical paperwork run. No completed status, owner clearance, delivery ledger or final acceptance follows this worker-local checkpoint alone.

## Actual integrated genuine LOCAL callback expectation provider

Actual local source integration9b95019952002e5186a81976b1edab067ab1a0aa consumes sourceab71acb8 and preparedb1515833 from original claimc0f1db58. Handoff1fed6916 is durably consumed under s961-f372-formal-integration and absent from canonical source. The squash has no conflict or semantic reconciliation. All358integrated compiler inputs exactly match the actual reviewed worker, with unchanged provider/caller/config boundaries and only the intended fifty callback-part literals differing from the preceding canonical source. No product behavior or HLD intent changes. Applicable actual worker evidence is consumed as worker execution, not relabelled new canonical runtime.

Both complete unfiltered126/70vector assertions and UNC, six full-location/Field F365guards and Source7actually pass. Six strict local checks pass. Actual different-author full microscopebc1b1f23 reports0defects0smells0nitpicks with exact original-owner derivation. Earlier first compiler has actual0 but lacks a recorded compiler deadline/PGID, preserved explicitly. Historical Base RED remains the29da producer. Root authenticated all416semantic/22strict/20prepare members and independently all5537durable worker archive membersdf56a556, including actual26925IT/63b32Native binaries. Baseline49a15fbb00 remains unchanged and was never re-recorded.

Prepared-facts, integration-phase and reviewed-status policy runs each actually pass256tests with2skipped. The reviewed log6d720b64 binds this source integration. No pending oracle-only gate is substituted.

INT confirms the explicitly approved A8genuine LOCAL test-maintenance provider gate passes on this exact integrated source. Record dependency status completed/done with owner cleared while the plan remains approved. A later formal F338claim must authenticate this source ancestor and completed checkpoint at its own actual Base, with no consumer claim invented here. F338private coordinate/formatter/alias/index/E9criteria remain separately owned, with no private array repin or behavior waiver.

Full NativeAll/PythonAll, CLI/WASM/installed bindings, Word16.115package F322with F320step10and F329W1/W2, schema/Source/resources, immutable49hash and samples, hosted CI, three-host SemVer, F286quiet final-source NativeAll/PythonAll/RSS/timing, /verify --full, /sprint-review and final delivery remain pending. No AS_BUILT/SPRINT_TRACKER entry, final plan completion, oracle acceptance, push, main merge, tag or publication. Completed-status policy must pass against these exact records before any formal consumer claim.
