# F-X343, rebuild generated content in marked XML parts

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X334, F-X340, F-X364
**Test gate**: regression

Revision2 continues the stopped draft under /run-sprint. The draft phase claimed no approval or integrated implementation. The INT approval below follows actual independent closure. The original custody draft a11a7a8b and its results remain historical. The author is Codex INT. An independent agent must review the completed candidate.

## Problem

quick-xml consumes a leading UTF8 BOM without including its three bytes in buffer_position. A scanner that uses its positions to index the original whole part must translate them to physical byte coordinates. Existing story readers use story_xml_source_displacement for that purpose. Several generated-content, style and field-source scanners omit it, causing false refusals, malformed slices or a fallback that rewrites retained styles.

The invariant applies to the offset producer and its independently supplied consumer. Comparing two equally shifted numbers can hide an error. The discriminators below include independently located byte boundaries and public consumers, rather than relying on successful reopen alone.

## Spec reference

- HLD04, Styles-part publication pure-append paragraph beginning at line2332, including canonical root, unchanged old records and generated-length bound.
- HLD10, bibliography materialization at line1502, generated-table atomic rebuild at line1530, and existing main-story TOC contract beginning at line2034.
- HLD14, F-X343 and Q-S961-INT-79, immediately before F-X344.
- Approved F-X334 revision4 contract and approved F-X340 revision2 contract. They supply namespace publication and SourceXml physical parsing respectively.

## Dependency readiness and source identity

F334 and F340 contracts are approved, but neither provider implementation is integrated or done. No claim is permitted until their actual required LOCAL checkpoints. At implementation, start from both integrated providers and re-pin affected source by content. F331 integrated71b2cb7d and F337 integrated33502727 are current neighboring source, not present in the earlier Native export. Their affected file composition must be reconciled, not overwritten by the private prototype.

The actual successor design trees are /private/tmp/s961-f343-codex-r2-2/base and /fix, each with its own exclusive Cargo target. Their canonical export is822b88a6, composed with the approved F334 product and F340 product. Base field693eef7d, bibliography75a43100 and documentdd964f21 are authenticated approved provider identities. An earlier setup accidentally selected a differently hashed custody F334 document, failed its hash assertion before Cargo, and receives no semantic credit.

The initial fixed source applies only the F343 field/document hunks, yielding field778f257f and document259932ed. Bibliography stays75a43100. F340 owns SourceXml::parse, so F343 does not introduce a second copy of that repair. Current fixed source additionally repairs the three Q79 field consumers and carries the new tests. Exact current file hashes and complete inputs are in fix-guard7-logs/INPUTS.json. The prototype product is frozen after all precise mutants and final scoped checks. F356 has integrated reviewed source. F353 is frozen separately while its F362 provider is prototyped.

## Approach

Change only existing field.rs and document.rs product code, plus tests in existing entrypoints. No new module, crate, public item, dependency or feature flag.

Each affected whole-part scanner computes story_xml_source_displacement once and adds it to positions that index or describe the original part:

1. scan_dynamic_table_spans.
2. collect_simple_toc_diagnostics.
3. simple_heading_toc_edit.
4. toc_bookmark_marker_offsets.
5. whole_paragraph_bookmark_ids.
6. toc_paragraph_insertions.
7. word_txbx_paragraph_spans.
8. modeled_owner_piece_spans, inherited from actual F364 provider, no second F343-owned hunk.
9. legacy_story_paragraphs.
10. bound_field_source_has_typed_ancestors.
11. field_source_has_typed_ancestors.

The first seven field scanners and modeled-owner scanner are the original scope. The last three are the same physical-coordinate invariant confirmed by the Q79 related-part controls. Keep fragment-relative scanners relative. Do not add three to every buffer_position mechanically or alter numeric comparisons whose coordinates remain intentionally local.

appended_styles_source_ranges accepts a qualified leading UTF8 BOM and reports physical insertion spans. Preserve every other proof condition: unchanged defaults and opaque children, original style identities and order, exact root/declarations, UTF8 encoding admission and the result length bound. The optimized append is not universally available merely because a mark is present. A source outside the generated-length domain must still use the exact full writer. No full-writer namespace repair is included here. That independent defect is registered as F357.

## Public and compatibility contract

No public signature changes. Existing rebuild_toc, rebuild_generated_tables, bibliography update, legacy form and field-cache mutation APIs keep their admitted owner and payload rules. A leading UTF8 BOM alone no longer causes a false refusal. Unsupported foreign owners, ambiguous source identity, unproved styles append and non-UTF8 inputs keep their existing outcome. No broader TOC or bibliography owner capability is inferred.

A successful marked operation preserves the mark, declaration and unrelated source bytes. Failure stays atomic through existing staging. No live-handle or collection invalidation policy changes. The intentional serializer behavior change is refusal-to-success or full-rewrite-to-proved-append on qualified marked inputs. This is a patch-level behavioral correction without a new Rust API. Final three-host compatibility assessment remains authoritative.

## Consumer map

| Invariant | Actual consumers | Context and lifecycle checks |
|---|---|---|
| TOC byte coordinates | Native rebuild_toc and delegated Python/CLI TOC routes | Main XML, namespace aliases, diagnostics, independently located edit target, whole-paragraph bookmark reuse, save/reopen and re-update |
| Modeled owner coordinates | Generated tables, bibliography updates, TOC and main save | Nested declarations, retained prefix scopes, every saved XML part |
| Inherited SourceXml parser | Bibliography style insertion and F340 source APIs | Marked styles/collection controls, attributed provider evidence |
| Proved styles append | TOC/caption/Bibliography styles and public add_style | Valid marked append, exact prefix/tail, insertion coordinates, original negative fallback domain |
| Related field coordinates | Header/footer legacy form enumeration/setters and admitted cached REF update in text boxes | Both related part kinds, unmarked controls, marked exact mutation, save/reopen and unrelated text |

## Acceptance criteria

| ID | Concrete input | Required output or refusal | Actual evidence and remaining work |
|---|---|---|---|
| A1 | Original50 public probe cases, main TOC variants with w/ns0/foreign-w roots, plain and marked | Same admitted rebuild counts and checked targets. Preserve existing unsupported refusal | Actual initial Base/fix and final-source refresh, exact50case vectors retained |
| A2 | Original generated table cases, nested declarations and complex/simple owners | Correct supported generated caches and save, every saved XML part checked | Actual initial and final-source comparison, exact supported outcomes retained |
| A3 | Original bibliography cases and marked styles/collections | Inherit F340 parser, insert supported style, keep unrelated bytes | Fresh successor Base already fixes the old SourceXml refusal, so old A3 RED is not F343 credit |
| A4 | B5/X1/X2/X4/X4b/FW-B1 publication paths | Physical owner spans and atomic supported save | Actual public observations and current precise mutant outcomes below |
| A5 | Qualified marked styles append plus all existing decline cases | Marked append keeps source prefix/tail and inserts at actual byte offset. All original declines remain | Actual extended existing unit BaseRED/fixGREEN, original invalid short-style fixture stays a decline control |
| A6 | All50 plain-mode cases | Byte equality except BOM-T4, which is marked in both modes | Actual initial comparison identifies only BOM-T4 changed, no blanket whole-suite claim |
| A7 | Every saved fixed marked part versus corresponding fixed plain part | Only expected mark/declaration prefix differences | Actual final586parts equal initial fixed output,497equal,52BOM,37BOM+declaration,0other |
| A8 | Every saved XML part, all modes | No unresolved/foreign names introduced, preserve supported/unsupported namespace policy | Actual final50record vectors and586part bytes exactly equal frozen public7 observations |
| A9 | Independent physical TOC diagnostics/edit/bookmark/text-box boundaries | Actual offsets equal byte locations. Typed block-Sdt heading reuses existing Whole bookmark | Actual5direct guards and public Sdt TOC BaseRED/fixGREEN, precise mutants below |
| A10 | Header/footer text-box legacy fields, marked and plain | One named slot, set new text and reopen, preserve keep text and prefix | Actual public guards BaseRED/fixGREEN after Q79 repairs |
| A11 | Header/footer text-box complex REF Target, marked and plain, actual main bookmark target-new | Admitted evaluator and update replace old with target-new, reopen and unrelated bytes retained | Unmarked controls pass, marked Base fails, fixed passes, Q79c causes one actual guard failure |
| A12 | Existing feature and compatibility controls | Preserve unmarked unrelated behavior and all pending final acceptance | Applicable local focused checks and final integrated full/binding/risk gates, no new whole claim |

## Current actual observations

The initial pair compiled and executed all50 original public cases in each plain/marked mode. Plain Base/fix differs only at BOM-T4. Marked mode changes27records and25outcomes. FW-G2 remains refused, with the cause changing from the broken offset to the established shadowed-w guard. The fixed marked/plain part relationship is the exact586part decomposition in A7. Historical fixed output hashes do not all match: F340 already cleans source collection namespace closures. Old hashes must not be copied into new expected vectors. INITIAL-COMPARISON.json and HISTORICAL-FIX-STDOUT.json preserve this distinction.

The seven new fx343 tests plus the extended existing styles proof unit are actual current guard7 outcomes: Base0passed8failed, exit101, fixed8passed0failed, exit0. Both full input manifests remain unchanged over their commands. The guard includes eight public related-part combinations inside one test. No mutant or whole-binary result is inferred from this count.

Earlier attempts remain distinct. Guard1 and guard4 failed compilation and have no semantic credit. Guard2/3 used an out-of-generated-length styles fixture or stale instrumentation expectations. Guard5 passed7tests but the TIME cache fixture evaluated nothing in both plain/marked modes. Source inspection confirms text-box general_context=false and visible outcomes limited to SEQ/REF. It was not an admitted TIME/BOM failure. Guard6 changed only the test fixture to an admitted REF and proved two marked-only cache failures. Guard7 corrected field_source_has_typed_ancestors and all8tests pass. No unsupported fixture was used to waive the original requirement.

All Cargo commands use Rust1.97.1, pinned oracle/Python3.12 PATH, locked/offline/jobs2, stack8388608 and consistent TEST/DEV opt1. These are semantic observations, not RSS or timing qualification. Whole Native, external oracle, Python and hosted CI results are not claimed.

## Test matrix and meaningful mutants

Port the50case observation vector and every-part comparisons into the existing regression_test.rs entrypoint. Retain the direct tests in existing field.rs/document.rs test modules. No new test binary or product file. Run the new asserted tests against the actual claim Base before product edits, then against fixed source.

| Mutation | Actual error being introduced | Decisive assertion and current evidence status |
|---|---|---|
| Q1 | Dynamic table offsets lose displacement | Original TOC public cases, actual unit failures1/8, public changed records14/50 |
| Q2 | Diagnostics offsets lose displacement | Independent expected physical instruction location, actual unit failures2/8, public changed records3/50 |
| Q3 | Simple-heading edit uses logical offsets | Independently located target span, actual unit failures2/8, public changed records3/50 |
| Q4 | Bookmark-marker offsets lose displacement | Physical marker assertion, plus current public boundary behavior, actual unit failures2/8, public changed records0/50 |
| Q5 | Whole-paragraph bookmark scan uses logical offsets | Typed block-Sdt heading validates actual slice/reuses Whole, actual unit failures2/8, public changed records0/50 |
| Q6 | TOC insertion positions lose displacement | Original public TOC cases and exact insertion, actual unit failures1/8, public changed records14/50 |
| Q7 | Text-box paragraph positions lose displacement | Physical whole-part paragraph span, actual unit failures2/8, public changed records0/50 |
| Q8 | Inherited SourceXml offset repair removed | F340 N11 provider control, not a second F343-owned product repair |
| Q9 | Inherited F364 modeled-owner spans lose displacement | Original nested namespace/public save cases, actual unit failures0/8, public changed records16/50 |
| Q10 | Styles append declines mark or loses physical insertion | Valid positive append proof plus every original decline control, actual unit failures1/8, public changed records21/50 |
| Q79a | Related legacy paragraph scan loses displacement | Header/footer marked enumeration and mutation, actual unit failures1/8, public changed records0/50 |
| Q79b | Bound ancestor check loses displacement | Actual legacy setter, actual unit failures1/8, public changed records0/50 |
| Q79c | Typed ancestor check loses displacement | Actual REF cache mutation, actual unit failures1/8, public changed records0/50 |

Historical Q2/Q3/Q4/Q5/Q7 zero-change public observations do not prove equivalence. The direct physical assertions now supply discriminators. A mutant killed only by a direct guard must be labelled that way. Keep compile failures separate from semantic RED and retain each mutant's exact source, logs, binary and restoration proof. All13 current variants compiled successfully and have actual semantic discriminators. Q4/Q5/Q7/Q79a/Q79b/Q79c are direct-guard-only kills. Q8 is inherited F340 evidence, not an F343-owned repair. Q9 is public-only at its historical prototype and now inherits the actual F364 producer rather than a second owned repair. Every variant retains source, actual unit/public artifacts, logs and exact restoration.

## Test plan

- Local: actual claim-Base RED/fixed GREEN for the ported50case regression, new physical/public guards and styles positive/negative controls.
- Local: precise actual mutants above, current renderer observations where applicable, exact source restoration, final fixed rerun.
- Local: F-ID-bound library/regression controls earned by the diff, formatting, strict rdocx all-target/all-feature clippy, prose and generated adapter drift.
- Final only: integrated whole integration_test/regression_test, complete Native/Python/binding/WASM and risk union, /verify --full, hash harness, hosted CI and three-host SemVer. Consume applicable historical evidence with exact input boundaries. No per-story duplicate full gate.

Test gate remains regression. No external oracle is substituted for the byte or namespace assertions. If neighboring product invalidates an observation, rerun only the affected local comparison before integration.

## HLD impact

- docs/hld/04-opc-and-packaging.md: revise pure styles append to allow qualified UTF8 BOM, retaining every other condition and generated-length bound. State physical whole-part coordinates for field/generated/style source edits and prefix preservation. Do not impose physical offsets on local fragment scanners.
- docs/hld/10-bindings-spec.md: state that supported generated-content and existing related field operations retain admitted behavior with a UTF8 mark. Keep original owner/payload admission, staging and no-new-binding boundaries. Do not promise all header/footer TOCs merely because some scanner reads related parts.

- docs/hld/14-development-backlog.md: sequence after actual F364 modeled-owner provider and state that this helper is inherited without a second implementation.

## Risk routing

Serializer output changes require all-part byte/namespace comparisons, exact expected deltas and final unchanged49entry harness. XML ownership/namespace risk requires aliases, foreign bindings, nested declarations and unsupported controls, with offset mutants. Shared semantic policy requires actual public callers, not only helper equality. Source/resource accounting remains unchanged except constant three-byte prefix comparisons per scanner. No new public signature, unit conversion, trait, generic, crate edge or layout policy is proposed. F286 final source composition still accounts for adjacent source edits and final riders.

## Rejected alternatives

Strip/reinsert the mark per publisher duplicates source policy and risks losing retained prefixes across staging. Repair only currently failing broad cases leaves independently indexed consumers wrong. Remove the generated-length append bound changes a separate proof obligation and is rejected. Carry SourceXml changes again duplicates F340. Repair the entire styles writer here conflates separately registered F357.

## Hash harness

Expected unchanged because generated harness samples do not introduce a UTF8 mark on affected parts. No current F343 harness execution or result is claimed. Never re-record the49entry baseline a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. Any unexplained final output delta blocks acceptance.

## Open questions

The standing user ruling adopts INT recommendations without another question. Existing Q-F343-1 chooses actual F340-before-F343. Q-F343-2 chooses proved marked append with unchanged fallback domain. Q-F343-3 includes physical text-box spans. Q-F343-4 retains registered sizeS for now. Q-F343-5 keeps Python in the final integrated gate. Q79 adopts all confirmed same-invariant related-field consumers. These decisions do not approve unverified evidence.

## Contract closure and implementation checklist

- [x] Complete current50case/re-update vector refresh after Q79 source additions and classify F340 inherited byte changes.
- [x] Execute meaningful precise mutants and exact restoration, with distinct public/direct kill provenance.
- [x] Complete scoped prototype checks and pin final source, artifacts and inputs.
- [x] Independent contract review with0defects0smells0nitpicks and INT approval.
- [x] Claim only after actual F334/F340 provider completion, reconcile current F331/F337 source and run actual assertion RED/GREEN.
- [x] Implement the approved HLD intent and obtain actual independent code microscope with0defects0smells0nitpicks.
- [x] Prepare a validated sprint-final-acceptance handoff.
- [x] Integrate as reviewed and qualify the approved genuine LOCAL provider checkpoint through INT.
- [ ] Final whole integrated/risk/binding/oracle/compatibility acceptance and delivery ledgers.

Every original operation has its own A-ID and the newly confirmed consumer inventory is explicit. The INT approves the contract after independent pass2 closes every finding. F357 and F359 are separately registered outside findings. F359 owns the retained T5 bookmark growth confirmed by repeated updates, without weakening this story's unchanged-repeat comparison.

## Frozen-source public refresh

After guard7 source freeze, the existing public example was freshly rebuilt in its original exclusive fix target without changing any product or test source. All4960inputs remain byte-identical over the build and both50case runs. The fresh Native rlib is352acdf6 and the example artifact is bound in fix-public7-logs/build-result.json. PUBLIC7-COMPARISON.json proves both plain and marked50record vectors exactly equal the initial fixed observations and all586XMLparts in each mode are byte-equal to the respective initial output. The fresh marked/plain decomposition remains497equal,52BOM,37BOM+declaration,0other.

The same identified fresh executable then actually re-updates all50saved packages in both modes, child0 with source/executable/input guards unchanged. FW-G2 retains the known shadowed-w refusal. Re-update changes exactly the two T5end-heading main XML parts, adding67bytes each, in both modes. Every other584XMLpart is unchanged. This repeat behavior also appears in the original attributed re-update logs. It is not an unmarked equality or idempotence success. Further repeated-run investigation is recorded separately, without attributing it to BOM repair. The subsequent final-source checks below supersede the earlier pending labels. Independent review and INT approval are recorded below.

## Final prototype qualification and precise mutants

All13 sequential variants have successful unit and public builds, identified actual binaries and semantic observations in mutants7/RESULTS.json. Q1 to Q7 have unit failure counts1,2,2,2,2,1,2 respectively out of8 actual guards, and public changed-record counts14,3,3,0,0,14,0. Q8 inherited F340 and Q9 pass all8 units but change16 original public records each. Q10 has one unit failure and21 changed public records. Q79a/Q79b/Q79c each has one unit failure and no original public-vector changes. A caught public process exit0 is an observation carrier, not an asserting GREEN. No compile error is a semantic kill.

Q8 emits51 records because the existing observer prints an additional B7-bibliography-repeat-first error after the first update fails. It retains all50 original keys, changes16 of them, and reports incomplete XML root for both B7 attempts. This extra record is an inherited SourceXml discriminator, not an invented fifty-first normal case. FINAL-COMPARISON.json preserves the exact set and full B7 records.

Every variant restores the fixed three product files, field58efd88189925e17c27a3ce3a0a37cd93d849d2cbab68bdba2b7fea390a87116, document2630646b75a63e9a0e80c8eff1d2f89c577f9eefe19558dbc96557a9243be0bd and bibliography75a43100405ec404acdfd3fc896921c3d8b7809694c38f435cd1808f8aa4a05f. FINAL-SOURCE-RESTORED.json proves the final restoration. The final check controller guards all4960inputs before and after each command.

Actual final formatting, rdocx all-target/all-feature check,8focused tests and strict all-target/all-feature Clippy all pass. The adapter CLI in this exported tree exits2 because git rev-parse cannot discover a checkout. Retain that failed invocation. A follow-up imports the same unchanged script and runs its existing check(root, expected_files(root)) with the explicit export root, passing all26 adapters. No adapter or workflow source is changed and the failed CLI is not relabelled as success.

The private observer alone was formatted and its three deprecated quick-xml unescape_value calls changed to normalized_value(Implicit1_0). Pinned quick-xml0.41.0 source proves both call the same normalized_value_with(version,1,resolve_predefined_entity). HELPER-TRANSPORT-UPDATE.json pins old/new helper and dependency source. Product/test source stays unchanged. Earlier RED/mutant observations retain the old helper identity.

The final observer freshly builds and executes50 public cases and50 re-updates in each plain/marked mode, actual child0. All50record vectors and586XMLparts per mode equal the previous frozen public7 output exactly. All586re-updated parts per mode equal the previous re-update output exactly. Only the same two T5 main XML parts grow67bytes on re-update. This remains F359 debt, not an idempotence pass. The corrected pinned-Python comparison and FINAL-COMPARISON.json retain exact guards and an earlier read-only filename-prefix mistake, which produced no semantic result. No broad, oracle, installed Python, timing or final gate success is inferred.

## Independent contract pass1 remediation

Independent report .claude/reviews/F-X343-design-contract-pass-1.md records0defects0smells1nitpick. N1 duplicates the exact correct evidence counts in Q79a/Q79b/Q79c. The INT removes only the repeated phrase in each row. Q-S961-INT-85 registers the finding against existing F-X343 under the standing ruling, without a duplicate feature. Product, tests, artifacts, evidence and required acceptance are unchanged. Independent pass2 subsequently reports0defects0smells0nitpicks, with unchanged source and evidence.

## INT contract approval

The INT approves revision2 after independent contract pass2, report921f1404ed663ed24273442caecdc089e4b018e6a9d7c6f0e6d6daf64df09dde, closes N1 with0defects0smells0nitpicks. Q-S961-INT-85 is closed for documentation remediation. The reviewer independently authenticated all4960inputs, all13mutant source/artifact/restoration records, final outputs and precise existing guard replays. The approved contract supplies no actual provider completion or integrated implementation credit.

Claim remains prohibited until actual F334 and F340 implementation checkpoints. At claim reconcile the current integrated F331/F337 sources, run the committed asserting regression against the real predecessor, implement exactly HLD04/HLD10, and obtain a separate independent implementation microscope. Source/risk/binding/Word/hash/CI/three-host final gates remain pending. No provider allowance, supported owner kind or baseline changes through this approval.

## Provider ownership reconciliation before claim

F334is actualLOCALdone at6221ac5d/source8497011c and F340at7090e485/source2ca7ce3b. Historical draft/provider paragraphs above retain their actual old evidence boundary. F364contract is approved at5b97696f and formal implementation is frozen for review, not yet LOCALdone. It owns the same modeled_owner_piece_spans producer in historical F343item8/Q9, with the additional required correction before physical child-state comparisons. F343therefore formally follows F364, preserving its actual reviewed helper exactly and reclassifying Q9as inherited provider evidence. F340SourceXmlQ8remains inherited too. Neither already-fixed producer supplies fictional claim-Base RED or a new F343product hunk. Current actual baseline/fixed assertions and remaining owned scanner/append diffs must be authenticated anew after all actual provider checkpoints. No old Native/Field whole file may overwrite F331/F337/F361/F364or Q88.

This factual ownership/dependency refinement and the following explicit LOCAL gate require independent pass3closure before claim. Earlier independent pass2and INT approval remain historical approval of the stated output/API scope, which is unchanged. No new API, accepted owner, output family, quota or required native rider is introduced or removed. HLD14dependency/ownership metadata is the additional listed impact alongside HLD04/HLD10.

## Explicit genuine LOCAL provider gate

For F359and any formal consumer, require actual canonical claim-Base committed50case regression and direct owned scanner/style semantic RED, with inherited Q8/Q9already-green controls honestly labeled. Fixed committed public50/physical guards/marked append plus original decline controls, every-part namespace and byte decomposition, related marked legacy/REF mutation, applicable current Source/caller controls and exact precise mutants/restoration must pass. Retain known T5two-part67byte repeat growth under F359, rather than calling this idempotence success. HLD04/HLD10intent and HLD14provider metadata must match, strict affected all-target/all-feature checks/fmt/prose/adapters pass, and independent implementation microscope reaches0defects0smells0nitpicks.

Only actual reviewed integration and focused earned interaction qualification, with consumer Base containing this Source ancestor and passed status policies, may use provider-prefix done/completed. Keep this plan approved with all named final workspace/whole A12/Source/resource/binding/Python/CLI/schema/native/Word/oracle/hash49/risk/CI/three-host debt pending. Delivery ledgers and final plan completion wait for actual final acceptance. Independent review and INT confirmation of this named gate are still required, not supplied by this proposed section.

## INT confirmation after independent contract pass3

The INT fully read independent reportc588c181,0defects0smells0nitpicks, and confirms the provider ownership refinement and explicit genuine LOCAL gate. All12A-ID rows remain unchanged. The actual F364producer with physical child-state correction is inherited, not reimplemented, and Q8remains F340inheritance. This plan remains approved, but claim still requires actual F364LOCALdone and current provider ancestry. Its exact772A1remediation is pending, no borrowed prototype substitutes for it. F359T5growth and every named final rider remain due, no Source/API/allowance or baseline change.


## Actual claimed implementation checkpoint

The earlier provider-readiness paragraphs retain their historical prototype boundary. Actual claim Base d554b1e448eef7ffa50a51bdeba799ebb07ac532 contains F334/F340/F364 Source and genuine LOCAL completion, plus current F342/F360 providers. The worker is work/f-x343-codex. Actual tests-only commit732433909fe35bd0510847312f63459dea10570b follows genuine compiled claim-Base semantic RED. This checkpoint changes no contract, admitted owner, API, Source role, allowance or final rider. Plan status stays approved. Independent implementation microscope is now clean as recorded below. Reviewed integration remains pending.

Current shipping changes are exactly the ten owned Field scanners and qualified marked styles append proof. Reversing those eleven helper chunks restores the complete Field and Native files from the tests commit. The inherited F340 SourceXml parser, F364 physical child-state producer, F360 grammar, lower namespace providers and all18F320 pins remain exact. HLD04/HLD10 implement the listed intent. HLD14 already has the exact prerequisite and producer ownership intent and is confirmed unchanged, with shared delivery state left to INT.

The actual unchanged-product Base compiled successfully. Seven direct guards and the positive marked append failed semantically. The complete public50 vectors scanned586XMLparts in each plain/marked mode. Plain differs historical fixed only at the already-marked BOM-T4 outcome and its two parts. No expected output vector was repinned. Enhanced Base byte decomposition was497equal,32BOM-only,24BOM-plus-declaration and33other. Marked owned TOC operations still refused. Plain re-update retained only the two known T5main-part67byte changes. These are actual Base observations, separate from the earlier prototype.

The first fixed and final rebuilt shipping source both pass all seven direct guards, the qualified append plus original decline controls and the asserting public50case test. Both modes scan586parts and match every historical expected row. Exact byte comparisons yield497equal,52BOM-only and37BOM-plus-declaration, with zero other delta. Both actual repeat modes retain only the two T5main-part67byte changes under F359. This is not an idempotence pass.

All13 actual full shipping mutants compiled and were killed by semantic assertions. Q1/Q2/Q3/Q6 public marked record changes are14/3/3/14. Q4/Q5/Q7/Q79a/Q79b/Q79c are direct-only kills with public PASS, never fabricated public RED. Q8 is inherited F340 with8owned guards PASS and publicFAIL,16marked changes. Fresh Q9 is inherited F364:8owned guards PASS, all5physical/child-state guards FAIL and the marked G5save fails before complete vector emission. Its diagnostic immutable replay identifies report call421014 and marked run422856 in the transported test. Historical Q9sixteen-record comparisons remain historical. Q10fails the qualified styles guard and changes21marked records. Every variant has actual Source, executable, child exit, log and exact358restoration receipts.

After exact campaign restoration, INT adopted one stale helper-doc line correction in the public test. All357other compile inputs, production helpers, assertion logic, fixture tokens and line count remain exact. Earlier358manifests retain their earlier identities. COMMENT-APPLICABILITY.json records this comment-only boundary. The final current358source was actually rebuilt and all local assertions passed again. This does not relabel old artifacts or require thirteen repeated semantic variants for an inert comment.

Five inherited F364 tests and five actual Source/caller controls passed on both Base and fixed artifacts. Foreign noop transport still refuses production. Generated/sticky roles, actual writer Source/copy ledger, retained picture Source canonicalization and recursive selected-note provenance are preserved. Affected rdocx all-target/all-feature check and strict Clippy, formatting, prose,26adapters and diff checks passed. The comment-only applicability above is explicit. Actual commands use the same physical worker/exclusive target, pinned Rust1.97.1/Python3.12, locked/offline/jobs2, stack8388608 and TEST/DEVopt1 semantic profiles. No timing/RSS or native application qualification is claimed.

The test-local outcome generic has actual scalar entry-count and distinct generated-table/bibliography report tuple instantiations. It introduces no production abstraction. The concrete local observation stores the vector, every XML part and each package for actual repeated operations in the same existing regression entrypoint. No new file/module/API/trait/feature/dependency was introduced.

Evidence is /private/tmp/rdocx-s961-f343-codex-evidence. Final Field a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3, Native3732b55ddadeb54e6e06f1f9b91ef6bef25afc23917efc626a6ee724dfd6169b. Final immutable unit66f76f4b29063f0d1f6d770443fabaa88323191c90e295e01d59c890a1a09ba7 and public89da3d126cbc27e5f6ac9dfd1dcfa3ba225e6ae511b4290ffa20cb2b4ee270f0 passed actual local assertions. Complete Source and input identities, current and historical outcomes and required source restoration are retained there.

Final whole A12/workspace/Source/resource/bindings/Python/CLI/WASM/schema/native/Word/oracle/hash49/risk/hosted CI/three-host SemVer/RSS/full verify/review and delivery ledgers remain pending. F357 full styles writer and F359 repeat-growth work remain separately owned. Current F365 canonical Native/Template is outside this claim Base and must be reconciled by INT without replacing whole files. F343 expects no additional harness delta. All49baseline bytes stay a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. No whole or harness gate was run here.


## Actual independent review and preparation checkpoint

The nonauthor implementation microscope pass1 reports0defects0smells0nitpicks. Its unchanged report is .claude/reviews/F-X343-code-microscope-pass-1.md, SHA256 e3db6b0a53f0e4ea28f077c3efece10d1bfe2c9bc90c08596782516e20dfc31d. INT fully read it and authorized metadata-only /complete-feature --prepare. It covers actual Base d554b1e448eef7ffa50a51bdeba799ebb07ac532 through Source68573437f84d01da84db2b7020c23dec55bab7a1, including tests-only732433909fe35bd0510847312f63459dea10570b. The reviewer independently authenticated5010tracked files,358compile inputs,34executables and all required evidence pins, then replayed31immutable selections with actual expected child outcomes. This closes local implementation review, not integration or final acceptance.

Preparation consumes the existing actual Base/fixed/restored, direct8/public50/full586part and exact byte-factorization, twoT5main-part67byte repeat debt,13fresh mutation, Source/caller and scoped strict evidence. The inert comment-only357/358applicability remains explicit. No product/test/HLD intent changed, no Cargo or target rebuild ran, and all current358compile inputs and34executable bytes remain exact. HLD04/HLD10 stay frozen and HLD14 dependency/ownership intent remains idempotently correct.

The structured handoff records sprint-final-acceptance, actual claim Base and actual Source Head, with named local regression checks passed and all final riders pending. The Head is the existing Source ancestor, never a predicted metadata SHA. Current F365 Native/Template and F347 Settings composition is not reviewed or credited by this worker. INT alone qualifies the actual integrated interaction and any approved genuine LOCAL prefix after focused checks and status policies. Source presence and this prepared handoff do not mark done or write delivery ledgers. Plan stays approved, all12A-ID rows remain exact and all final checklist items stay unticked.

## Actual integrated genuine LOCAL provider checkpoint

Actual canonical source integration b431addb1e7066bfc774d008a8190a6f47297853 composes the reviewed F343 repair with current F365 and F347. Exact disjoint three-way reconciliation and reversal preserve all prior Native bytes and HLD intent. Field and regression source match the prepared worker. The actual canonical compiler exits0 and41focused positive functions pass: seven direct scanner guards, qualified styles append with original declines, the public50case test with586parts per mode, complete F365own21, F347staging, five inherited F364and five Source/caller controls. All358inputs remain exact. Public byte decomposition remains497equal,52BOM-only,37BOM-plus-declaration and zero other. Both repeated modes retain exactly the two known T5main-part67byte changes under F359. This is not idempotence acceptance.

Applicable formal Base8semantic failures, fixed/restored assertions,13fresh semantic mutants with precise direct/inherited attribution and strict affected scoped checks remain preserved. Actual independent nonauthor code microscope e3db6b0a reports0defects0smells0nitpicks. Reviewed status policy passes256tests with2skipped in73.704s. Elapsed times identify orchestration and do not qualify performance.

The INT confirms the explicitly approved genuine LOCAL regression provider gate is satisfied after reviewed integration and earned interaction checks. Dependency status may be done/completed with its active owner cleared. The plan remains approved. A future F359claim must include this actual source ancestor. F357full styles publication and F359repeat bookmark growth remain separately owned.

All final A12/workspace/Source/resource/schema/native Word16.115/installed Python/bindings/CLI/WASM/F286NativeAll/PythonAll/RSS/timing/hash49/risk/hosted CI/three-host SemVer/full verify/sprint review and delivery acceptance remain pending. No oracle, final application qualification, new Source authority, allowance or baseline change is claimed. AS_BUILT, SPRINT_TRACKER and final plan completion wait for actual final acceptance. The completed-status policy follows these exact metadata changes.
