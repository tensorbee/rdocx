# F-X343, rebuild generated content in marked XML parts

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X334, F-X340
**Test gate**: regression

Revision2 continues the stopped draft under /run-sprint. This private candidate does not approve a contract or claim an integrated implementation. The original custody draft a11a7a8b and its results remain historical. The author is Codex INT. An independent agent must review the completed candidate.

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

The initial fixed source applies only the F343 field/document hunks, yielding field778f257f and document259932ed. Bibliography stays75a43100. F340 owns SourceXml::parse, so F343 does not introduce a second copy of that repair. Current fixed source additionally repairs the three Q79 field consumers and carries the new tests. Exact current file hashes and complete inputs are in fix-guard7-logs/INPUTS.json. Product is frozen while F356 and F353 hold the two source-writer leases.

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
8. modeled_owner_piece_spans.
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
| A1 | Original50 public probe cases, main TOC variants with w/ns0/foreign-w roots, plain and marked | Same admitted rebuild counts and checked targets. Preserve existing unsupported refusal | Fresh initial public probe on successor Base/fix, later final-source refresh pending |
| A2 | Original generated table cases, nested declarations and complex/simple owners | Correct supported generated caches and save, every saved XML part checked | Fresh initial comparison, final-source refresh pending |
| A3 | Original bibliography cases and marked styles/collections | Inherit F340 parser, insert supported style, keep unrelated bytes | Fresh successor Base already fixes the old SourceXml refusal, so old A3 RED is not F343 credit |
| A4 | B5/X1/X2/X4/X4b/FW-B1 publication paths | Physical owner spans and atomic supported save | Fresh initial public observations, precise current mutant pending |
| A5 | Qualified marked styles append plus all existing decline cases | Marked append keeps source prefix/tail and inserts at actual byte offset. All original declines remain | Actual extended existing unit BaseRED/fixGREEN, original invalid short-style fixture stays a decline control |
| A6 | All50 plain-mode cases | Byte equality except BOM-T4, which is marked in both modes | Actual initial comparison identifies only BOM-T4 changed, no blanket whole-suite claim |
| A7 | Every saved fixed marked part versus corresponding fixed plain part | Only expected mark/declaration prefix differences | Actual initial586parts:497equal,52BOM,37BOM+declaration,0other, refresh after final product additions pending |
| A8 | Every saved XML part, all modes | No unresolved/foreign names introduced, preserve supported/unsupported namespace policy | Original scans rerun initially, exact outcome/hash vector refresh pending |
| A9 | Independent physical TOC diagnostics/edit/bookmark/text-box boundaries | Actual offsets equal byte locations. Typed block-Sdt heading reuses existing Whole bookmark | Actual5direct guards and public Sdt TOC BaseRED/fixGREEN, precise mutants pending |
| A10 | Header/footer text-box legacy fields, marked and plain | One named slot, set new text and reopen, preserve keep text and prefix | Actual public guards BaseRED/fixGREEN after Q79 repairs |
| A11 | Header/footer text-box complex REF Target, marked and plain, actual main bookmark target-new | Admitted evaluator and update replace old with target-new, reopen and unrelated bytes retained | Unmarked controls actually pass, marked Base fails, current fixed passes, exact source mutation control pending |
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
| Q1 | Dynamic table offsets lose displacement | Original TOC public cases, fresh mutant pending |
| Q2 | Diagnostics offsets lose displacement | Independent expected physical instruction location, fresh mutant pending |
| Q3 | Simple-heading edit uses logical offsets | Independently located target span, fresh mutant pending |
| Q4 | Bookmark-marker offsets lose displacement | Physical marker assertion, plus current public boundary behavior, fresh mutant pending |
| Q5 | Whole-paragraph bookmark scan uses logical offsets | Typed block-Sdt heading validates actual slice/reuses Whole, fresh mutant pending |
| Q6 | TOC insertion positions lose displacement | Original public TOC cases and exact insertion, fresh mutant pending |
| Q7 | Text-box paragraph positions lose displacement | Physical whole-part paragraph span, fresh mutant pending |
| Q8 | Inherited SourceXml offset repair removed | F340 N11 provider control, not a second F343-owned product repair |
| Q9 | Modeled-owner spans lose displacement | Original nested namespace/public save cases, fresh mutant pending |
| Q10 | Styles append declines mark or loses physical insertion | Valid positive append proof plus every original decline control, fresh mutant pending |
| Q79a | Related legacy paragraph scan loses displacement | Header/footer marked enumeration and mutation, fresh mutant pending |
| Q79b | Bound ancestor check loses displacement | Actual legacy setter, fresh mutant pending |
| Q79c | Typed ancestor check loses displacement | Actual REF cache mutation, fresh mutant pending |

Historical Q2/Q3/Q4/Q5/Q7 zero-change public observations do not prove equivalence. The direct physical assertions now supply discriminators. A mutant killed only by a direct guard must be labelled that way. Keep compile failures separate from semantic RED and retain each mutant's exact source, logs, binary and restoration proof. No fresh kills are claimed yet.

## Test plan

- Local: actual claim-Base RED/fixed GREEN for the ported50case regression, new physical/public guards and styles positive/negative controls.
- Local: precise actual mutants above, current renderer observations where applicable, exact source restoration, final fixed rerun.
- Local: F-ID-bound library/regression controls earned by the diff, formatting, strict rdocx all-target/all-feature clippy, prose and generated adapter drift.
- Final only: integrated whole integration_test/regression_test, complete Native/Python/binding/WASM and risk union, /verify --full, hash harness, hosted CI and three-host SemVer. Consume applicable historical evidence with exact input boundaries. No per-story duplicate full gate.

Test gate remains regression. No external oracle is substituted for the byte or namespace assertions. If neighboring product invalidates an observation, rerun only the affected local comparison before integration.

## HLD impact

- docs/hld/04-opc-and-packaging.md: revise pure styles append to allow qualified UTF8 BOM, retaining every other condition and generated-length bound. State physical whole-part coordinates for field/generated/style source edits and prefix preservation. Do not impose physical offsets on local fragment scanners.
- docs/hld/10-bindings-spec.md: state that supported generated-content and existing related field operations retain admitted behavior with a UTF8 mark. Keep original owner/payload admission, staging and no-new-binding boundaries. Do not promise all header/footer TOCs merely because some scanner reads related parts.

## Risk routing

Serializer output changes require all-part byte/namespace comparisons, exact expected deltas and final unchanged49entry harness. XML ownership/namespace risk requires aliases, foreign bindings, nested declarations and unsupported controls, with offset mutants. Shared semantic policy requires actual public callers, not only helper equality. Source/resource accounting remains unchanged except constant three-byte prefix comparisons per scanner. No new public signature, unit conversion, trait, generic, crate edge or layout policy is proposed. F286 final source composition still accounts for adjacent source edits and final riders.

## Rejected alternatives

Strip/reinsert the mark per publisher duplicates source policy and risks losing retained prefixes across staging. Repair only currently failing broad cases leaves independently indexed consumers wrong. Remove the generated-length append bound changes a separate proof obligation and is rejected. Carry SourceXml changes again duplicates F340. Repair the entire styles writer here conflates separately registered F357.

## Hash harness

Expected unchanged because generated harness samples do not introduce a UTF8 mark on affected parts. No current F343 harness execution or result is claimed. Never re-record the49entry baseline a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. Any unexplained final output delta blocks acceptance.

## Open questions

The standing user ruling adopts INT recommendations without another question. Existing Q-F343-1 chooses actual F340-before-F343. Q-F343-2 chooses proved marked append with unchanged fallback domain. Q-F343-3 includes physical text-box spans. Q-F343-4 retains registered sizeS for now. Q-F343-5 keeps Python in the final integrated gate. Q79 adopts all confirmed same-invariant related-field consumers. These decisions do not approve unverified evidence.

## Contract closure and implementation checklist

- [ ] Complete current50case/re-update vector refresh after Q79 source additions and classify F340 inherited byte changes.
- [ ] Execute meaningful precise mutants and exact restoration, with distinct public/direct kill provenance.
- [ ] Complete scoped prototype checks and pin final source, artifacts and inputs.
- [ ] Independent contract review with0defects0smells and all nitpicks resolved, then INT approval.
- [ ] Claim only after actual F334/F340 provider completion, reconcile current F331/F337 source and run actual assertion RED/GREEN.
- [ ] Implement HLD impact, independent code microscope until0defects0smells0nitpicks, prepare/integrate and genuine LOCAL gate if formally needed.
- [ ] Final whole integrated/risk/binding/oracle/compatibility acceptance and delivery ledgers.

Every original operation has its own A-ID and the newly confirmed consumer inventory is explicit. This draft remains unapproved while its current mutants and final prototype qualification are pending. F357 is the already registered outside finding. No new outside product finding is established by this revision.

## Frozen-source public refresh

After guard7 source freeze, the existing public example was freshly rebuilt in its original exclusive fix target without changing any product or test source. All4960inputs remain byte-identical over the build and both50case runs. The fresh Native rlib is352acdf6 and the example artifact is bound in fix-public7-logs/build-result.json. PUBLIC7-COMPARISON.json proves both plain and marked50record vectors exactly equal the initial fixed observations and all586XMLparts in each mode are byte-equal to the respective initial output. The fresh marked/plain decomposition remains497equal,52BOM,37BOM+declaration,0other.

The same identified fresh executable then actually re-updates all50saved packages in both modes, child0 with source/executable/input guards unchanged. FW-G2 retains the known shadowed-w refusal. Re-update changes exactly the two T5end-heading main XML parts, adding67bytes each, in both modes. Every other584XMLpart is unchanged. This repeat behavior also appears in the original attributed re-update logs. It is not an unmarked equality or idempotence success. Further repeated-run investigation is recorded separately, without attributing it to BOM repair. Precise mutants and scoped qualification remain pending, so the draft stays unapproved.
