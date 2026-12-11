# F-X406, Resolve closed ordinary note owners carried by complete paragraph moves

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X404, F-X391
**Test gate**: regression

NONAUTHORITATIVE normal design candidate under Root's adopted Q1365 readiness recommendation. Root owns registration, canonical adoption, run state and policy. At this authoring boundary registration is being prepared separately. This is not a second live plan, independent approval, implementation permission or an execution grant. Read the eventual HLD14 registration and reconcile its exact fields before canonical adoption. This candidate has not been independently reviewed.

## Problem

The genuine Word tracked paragraph-move donor has distinct current normal note owners on its source and destination arms. Its main references are carried by MoveFrom/MoveTo, while the definitions themselves have closed ordinary deletion/insertion shapes. F391's integrated ordinary-reference proof currently admits only actual same-direction ins/del ancestors. The missing composition prevents the absent-destination definition from reaching F391's existing whole-owner removal before its retained-note renderer protects the final paragraph mark.

Actual F404 Source6 Accept and Reject each passed the whole donor hash, all three authorized raw member hashes, typed reference/normal/special/relationship setup and public eight-revision admission, then reached the atomic error cannot remove the final paragraph mark. That failure is source-bound historical evidence, not a claim about a future integrated provider-ready OLD Base. F404's renderer-only successes are a separate component and do not supply whole-donor resolution.

This bounded consumer repair is separated from F392 because F392's unresolved Q144 blocks its approval/implementation, while the selected marker diagnostic first needs genuine donor-consumer qualification. F406 has no dependency on F392. Existing fixture evidence is input, not a provider algorithm owned by that story. F392 retains its entire original producer contract and every original acceptance row.

## Spec reference

- `docs/hld/03-architecture.md:2047-2075`, ordinary operation-local owner proof, same-direction reference ancestry, complete selection/census, shared removal and immediate-input atomicity.
- `docs/hld/04-opc-and-packaging.md:2107-2121`, authoritative prepared source, staged main/related rendering, namespace retention and single commit.
- `docs/hld/10-bindings-spec.md`, Normal-footnote topology subsection beginning3597, exact current ownership, per-element selectors, pending lifetime, shared Native/Python/CLI behavior and retained-note protection.
- `docs/hld/12-testing-strategy.md:12-20` and the F287 native/SDK paragraph beginning near30, pending getter versus XML, literal destinations, real counts and original native obligations.
- `docs/hld/14-development-backlog.md`, Root's Q1365/F406 registration to be authenticated before adoption, alongside F391:10665, F392:10680 and F404:17042. Current numeric positions are preparation references, not future pinned line promises.
- `.claude/plans/F-X391-design.md`, closed M/N grammar, all-story reference census, complete actual selection, source/removal/publication and integrated checkpoint at328-332.
- `.claude/plans/F-X404-design.md:226-228`, approved complete paired paragraph grammar and genuine renderer-only LOCAL provider boundary, with A8's actual next-owner frontier retained.
- `.claude/plans/F-X392-design.md:179,211-213`, Q144 approval boundary and original Q1352 consumer finding. The exact new story ownership disposition is Root metadata, not edited by this packet.

## Approach

### Bounded source proof and exact exclusion boundaries

Extend existing comparison.rs/revision.rs only, using F404's actual complete selected pair classifier and F391's actual closed ordinary-owner consumer. No new public API, module, product file, trait, generic, parser, marker family, source-origin rule or global repeated-reference limit. Existing normal identity includes omitted/explicit normal types and signed IDs according to current classification. Special, unknown, opaque and unsupported shapes retain the old route.

The new proof requires one actual admitted external footnoteReference for the candidate owner, exact agreement with the complete qualified all-story census, an already admitted closed same-direction note definition and complete selection of all its actual note revisions. Positively marked owners remain excluded independently of selection. Zero-reference ordinary owners retain F391's existing route and acquire no movement authority. Two or more actual references to the SAME normal owner decline this new removal proof. Distinct closed owners carried by one pair do not acquire a pair-level cardinality restriction. Existing healthy repeated-reference comparison/resolution remains supported under its old policy.

Resolve the exact reference's qualified Word element, actual qualified modeled run and real paragraph. Require its run to be inside the actual direct directional content wrapper admitted by F404's finite side grammar. A source deletion-shaped note joins a source MoveFrom paragraph. An insertion-shaped note joins the destination MoveTo paragraph. A plain run elsewhere in the paragraph, property mark, opposite direction, foreign lookalike, unsupported intervening ancestry or coincident range in another tree cannot bind.

The containing paragraph must be exactly one source or destination of the same actual complete selected pair qualified in that tree. The provider's same-story/container, unique endpoints/name, legal shell/content, noncrossing/nonoverlap and current-scope tests remain complete. Every actual modeled revision in BOTH pair paragraphs participates, including the paragraph marks and all content wrappers. Do not assume one content wrapper, four revision elements, distinct IDs or matching author/date. Range endpoints are not revision elements.

This proof is a bounded policy over the actual immediate input. It creates no historical creation/part-presence authority. Do not infer a counterpart note from equal text, equal author/time, adjacent references, an orphan, moved metadata alone or a fabricated B/N/P/D/O marker. Do not clone/remap definitions, normalize Native IDs to Word IDs, remove a retained owner or disable its final paragraph guard.

### Concrete types, callables and caller migration

All proposed additions remain in the two existing files. Existing Root source coordinates and provider read-time facts are pinned in SOURCE-PINS.json, with the provider source explicitly historical until integrated.

| Actual item | Selected change or unchanged consumer |
|---|---|
| revision.rs OrdinaryNoteRevisions, currently `Vec<(Range<usize>, RevisionMetadata)>` | Reuse the actual existing return representation. No new public result or duplicate metadata type |
| F404 ParagraphMove, actual fields removed/retained/ranges/revision_count | Change only its type visibility to pub(crate), retaining private fields and semantics. comparison.rs holds values without inspecting fields |
| F404 XmlTree::qualified_paragraph_moves(resolution: Resolution, scope: &RevisionScope) -> Vec<ParagraphMove> | Change only method visibility to pub(crate). All existing renderer callers stay unchanged. The new comparison acquisition uses Resolution::Accept once per eligible part and current scope |
| XmlTree::ordinary_note_reference_revisions(element: Range<usize>, addition: bool) -> Result<Option<OrdinaryNoteRevisions>> | Preserve signature, body, old successful proof and exact errors. Its current one production caller is ordinary_footnote_owners in comparison.rs |
| XmlTree::paired_ordinary_note_reference_revisions below | One actual new proof extraction method, consuming its own tree and same-tree inventory. No parser or mutation |
| comparison.rs ordinary_footnote_owners(document, marked, scope) -> Result<Vec<OrdinaryFootnoteOwner>> | Preserve callable and proof fields. Extend its existing per-part borrowed-tree map with a lazy inventory, and use the old helper before any new attempt |
| remove_selected_note_definitions/validate_removed_ordinary_note_references | Preserve existing signatures and implementation, consume the extended actual reference proof through current selected conjunction/removal/revalidation |
| Document::resolve_revisions_with_note_publication | Preserve its callable, deferred discovery Result, ordering, actual counts, related-story/published-root handling and final commit |

Proposed exact new method:

```rust
pub(crate) fn paired_ordinary_note_reference_revisions(
    &self,
    element: Range<usize>,
    addition: bool,
    pairs: &[ParagraphMove],
) -> Option<OrdinaryNoteRevisions>
```

The method finds the actual tree reference/run/wrapper/paragraph chain, then exactly one Accept-oriented pair whose source removed paragraph matches deletion or destination retained paragraph matches insertion. Accept orientation identifies stable physical roles even for an outer Reject action. The actual outer choice still controls definition removal through existing shape.addition != accept. Extract every real revision occurrence from BOTH actual paragraphs with exact source range and metadata. Require the extracted occurrence count to equal the qualified pair revision_count and preserve actual occurrence identity, not an ID-deduplicated list. Unknown/incomplete/ambiguous proof returns None. No new early public error or catch around an existing Result is introduced.

In ordinary_footnote_owners, keep the existing part-keyed XmlTree borrows from actual package bytes and add an Option<Vec<ParagraphMove>> alongside each tree, initially None. A zero-reference, marked-only, no-owner or no-note route requests no inventory. For a one-reference otherwise admitted owner, first call the unchanged ordinary helper. Propagate its Err unchanged. Use its Some directly. Only its Ok(None), after closed-note complete selection and unchanged census/owner checks pass, may fill that part's lazy inventory by the real current-scope qualifier. Call the new extractor with that exact tree/inventory and reference span. Later eligible owners reuse the same inventory. An empty inventory is retained as Some(empty) rather than recomputed per owner.

Append returned ranges/metadata with the actual part into the existing OrdinaryFootnoteOwner.reference_revisions. Its existing selected conjunction still covers every closed-definition occurrence and every returned pair occurrence. Body/related renderers resolve shared wrappers once, never once per note proof. The proof's note source Arc/range remains F391's original immutable current package input. Reference-tree/inventory borrows end when discovery returns. No tree pointer, source cache or proof escapes across a public action or mutates the candidate during discovery.

Before source edits on the actual claim Base, freeze every real qualifier caller, current ordinary helper caller/test use and type initializer, plus exact integrated provider source. The expected migration is one new production acquisition and one extractor call in comparison.rs, existing renderer calls unchanged, no public binding migration. Source preflight must verify rather than assume this census or lower cfg(test) hook availability. Do not edit the active F404 provider worker under this plan.

### Error order, selection, lifetime and removal

Preserve the resolver's current sequence: clone_for_staging and prepare, custody validation, actual pending-work observation, ordinary discovery as a deferred Result, current publication-trace checks, authoritative main parse/render, then discovery Result consumption. New optional pair qualification occurs within that deferred discovery and introduces no earlier error. A main failure still wins over ordinary discovery failure. Existing date parsing/selector argument checks remain before mutation.

Then use the existing common removal batch before related-story render. It verifies actual note part/Arc pointer/source bytes/id/range, gathers disjoint original-coordinate ranges, counts actual physically removed revision elements with checked addition, transports NotePublication roots once, removes ranges in reverse, retains still-used relationships and updates source through the existing publisher. Do not replace or clear an actual optional publication trace, synthesize new roots or split marked/ordinary removals into stale coordinate batches.

Retained definitions still run through the ordinary note renderer. After all related stories, require the existing complete qualified census to show no remaining reference for a removed owner, then existing settlement and sole staged commit. No ordinary proof creates provenance bits or part-creation authority. Incoming bundle retention after actual ordinary removal, pending votes, opaque/settings/shared targets and unrelated stories remain unchanged.

A partially selected main pair or incomplete closed note cannot acquire the new route. Positively bound V1 units retain their explicit atomic refusal. Ordinary partial cases keep their real baseline Result, including safe partial operations that the existing renderer admits. Do not introduce a blanket new refusal or treat any unexpected Err as success. Freeze exact old admitted/refused outcomes and independently expected output for each controlled partial case before repair. A newly found dangling or changed-first-error case is a finding requiring revision, not a silent expansion.

Every public call rebuilds proof from its immediate source. A later failure preserves the immediate receiver, package/relationships/settings/model/cache and actual held-object policy, while an earlier successful operation remains committed. A previous proof, saved package's prior IDs or same-byte source from another tree supplies no current authority. Main/note/relationship/parse/serialization/late unrelated-story failures remain genuine, not mocked failure hooks.

### Public consumers and compatibility

| Consumer | Existing entry/context | Required evidence |
|---|---|---|
| Native complete | accept_all/reject_all -> resolve_revisions(Resolution, RevisionScope::All) | Actual exact donor and controlled literal complete lifecycles, public count and physical graph, save/reopen/repeat |
| Native selector | author methods taking &str, inclusive date methods taking start/end &str, current-id methods taking i32, actual crate-private Ids path | Actual current element metadata, complete/partial real occurrence membership, both choices/orders and immediate state |
| Python | Existing Document revision listing/accept/reject binding routes to Native | Same controlled package bytes and selector context, return/count/error vocabulary, held/fresh and save/reopen under actual installed artifact at final union |
| CLI | Existing revision listing/accept/reject commands | Same controlled frozen input/actions, actual output/count/error and output absence/preservation on refusal at final union |
| Comparison callers | Existing exact-destination verification and public later comparison | Healthy producer/default/options and resolved graph remain unchanged. No F392 producer policy is selected |

All public signatures, defaults, None behavior, per-element selector meanings and binding error translation stay. The intended observable change is narrowly Err-to-Ok exact resolution for proved complete paired-reference/closed-note inputs. Record that behavior in final Native/Python/WASM SemVer assessment despite unchanged signatures. No author/date-only grouping, new public refusal, runtime API or source privilege is selected.

## Dependency readiness

Formal proposed dependencies are F404 and F391, with no F392 edge. Root's registration must match before approval. Approved provider contracts permit design review, not implementation readiness.

F404's canonical226-228 already approves a genuine renderer-only LOCAL: actual A1-A7/A9/A10, main-component count4, complete literal no-note public A/R/save/reopen, meaningful compiled sensitivities with exact restored GREEN, applicable scoped checks, independent clean microscope and integrated ancestry. Its in-progress Source8/local and current sensitivity epochs do not meet that whole gate automatically. A8 preserves the distinct donor note frontier and is not required to pass full donor before this renderer checkpoint. Requiring that would recreate the cycle.

F391 source is actually integrated at e452d879 and its handoff consumed at095db14f. Its actual closed-owner controls, ten product sensitivities across preserved epochs, clean working reviews and static2 strict/format are real local evidence in the canonical checkpoint. CURRENT/BACKLOG still show in-progress at authoring. Root must explicitly adopt and record its genuine completed closed-owner LOCAL prefix, authenticate current applicability and run required metadata policy before a formal edge can unblock. Source presence and reviewed state alone are not completion. Original contributor/native-deletion/installed/final debt remains named and is not an arbitrary prerequisite on every historical acceptance.

F406 claim requires both actual completed dependency-prefix checkpoints and integrated source ancestors on its recorded Base under WORKFLOW:38-49. Rebind the earlier provider type/source facts on that Base. The active worker/sensitivity target is not a consumer source tree or reusable artifact. Root controls the two writers and one compiler lane.

## Behavior contracts and source-bound donor facts

The exact private donor is15219 bytes, whole SHA7c2b7cae40687725d1c933b90843767cd2531bccced2530f523b062d71547642. Only the three authorized XML members may be separately inspected/observed:

| Member | SHA-256 |
|---|---|
| word/document.xml | a44054dc97012374f05b56db9c8fd0b7494ffb7894c5db4013118b8960a067f6 |
| word/footnotes.xml | e23f8ce7fd26043bd7ccdf192b37d6c7e183098c88523e699e20d7b1f8baaee2 |
| word/_rels/document.xml.rels | f1f89d1e0d4e24431e822b7d1a9626378327df2d90703623830f8cb79fc77e44 |

The public consumer reads the whole package through its real reader. Separate evidence instrumentation must not inspect additional members, print real author/date/private text or expose the private path/account. Whole-package hashing is allowed. The existing immutable private donor and raw3 evidence stay in custody, never copied into tracked fixtures. Synthetic controlled fixtures use explicit unrelated metadata, not private fields. Private value equality uses non-disclosing predicates and redacted diagnostics rather than assertion messages that print full values on failure. The immutable input role is `.claude/scratch/F-X392-word-donor-protocol1-20261128/EXECUTION1/word-donor-pending.docx`. Its independently reviewed expected role is the adjacent `NATIVE-EXPECTED.json`. Actual Word endpoint observations are under `.claude/scratch/F-X392-word-donor-endpoints-protocol1-20261129/EXECUTION1/`. These evidence locations create no F392 implementation dependency. The future frozen private protocol binds actual input and expected file hashes independently. Use F406_WORD_EXPECTED_PATH for that expected file alongside F406_WORD_DONOR_PATH, without logging their expanded private values or deriving expected Native destinations from a future output.

Physical main source ref1/destination ref2 occur at text offset36 in reference-only qualified runs under their respective move wrappers. Body revisions are0/2/5/7. Normal1 has deletion mark3/content4, normal2 insertion mark8/content9, specials-1/0 and actual internal rId4 footnotes relationship. Four ranges pair source1/destination6 by the actual common name. Pending public normal-note getters are independently empty because these bodies are tracked XML, while raw XML contains full note text. Both facts are required.

Native accepted destination keeps normal2, rejected keeps normal1. Both prospective successful calls return8: four main occurrences, two from the removed definition and two rendered in the retained definition. Require independently fixed accepted/rejected paragraph orders from the existing EXPECTED input, reference offset/qualified grammar, surviving full note text, exact specials/relationship, no extra normal owner and zero modeled/physical revisions/ranges before and after save/reopen. Both actual second comparisons to the corresponding independent destination require zero revisions, with their real diagnostics and reopen.

Word16.115.2(26112215) separately accepted and rejected pristine donor copies, saved/reopened without repair and closed them. Word wrote normal1 for both outputs. That is existing source/version/action-bound fixture evidence, not a new F406 run or permission to renumber Native2/1. Original Word output graphs remain independently inspectable within the same raw3 privacy limits. Matching text never binds source/destination ownership.

## Acceptance criteria

| ID | Setup | Required result and evidence |
|---|---|---|
| A1 | Exact donor hash/raw3, real read/list/typed setup | Both pristine branches actually reach eight public/physical revisions with the literal owners, wrapper direction, specials/relationship and pending getter/XML distinction. No raw-count-only admission |
| A2 | Complete Native Accept and Reject | Each returns8, keeps exact Native2/1 destination association/count, retires four ranges and all revisions, full surviving note text, physical placement/order and exact saved/reopened graph |
| A3 | Real All/author/date/Id/Ids selection, multiple wrappers and distinct note owners | Every actual pair and definition member participates. Complete units pass, incomplete new proofs decline with exact old Result. No id/author/time grouping or pair-level one-owner restriction |
| A4 | Unsafe/foreign/opaque/special/extra-reference/malformed and retained note controls | Only proved source route changes. Old successful and refused Results remain exact, retained final guard and complete all-story census hold, no blanket repeated-reference refusal |
| A5 | Immediate-current successful-first/later-failure, held/fresh and mixed publication | Earlier commit retained, later actual failure fully atomic relative to immediate state. Existing root transport, relationship/settings/unrelated/opaque/pending policy unchanged |
| A6 | Existing healthy F391/F404 and source/work boundaries | Normal ins/del/zero-reference/marked/N-lost/legacy and no-note old controls remain GREEN or applicable, actual counts once, lazy once-per-part inventory and real copied work accounted |
| A7 | Genuine LOCAL and later same-input consumers | All named Native donor/controlled gates, meaningful restored mutants, scoped/HLD/independent clean microscope and integrated ancestry actually pass before F392 diagnostic readiness. Installed Python/CLI/schema/native final debt remains explicit |

## Test matrix and named local carriers

Use the existing comparison.rs tests module and F404's existing revision test carrier. No new test file/integration binary. New controlled bodies are proposed exact selectors under comparison::tests:

| Selector suffix | Concrete deciding contract |
|---|---|
| f406_word_donor_complete_destinations | The exact private whole donor and raw3 hashes, public eight-admission premises, separate pristine A/R count8, exact independent Native2/1 graph, full note/getter difference, saved/reopened destinations and repeat zero |
| f406_complete_pair_note_selection | Controlled complete pair and closed note with distinct actual IDs/authors/dates, all public selectors and real Ids covering the actual unit, both choices/orders, actual incomplete-pair and incomplete-note outcomes frozen against OLD |
| f406_multiple_pair_note_owners_and_wrappers | Two distinct normal owners in one pair, multiple actual content wrappers, a separate second pair and actual physical counts. Prevent a hardcoded four-member or one-reference-per-pair rule |
| f406_pair_note_unsafe_domains_keep_old_results | Missing/duplicate/crossed/name-less/foreign endpoints, opposite direction, wrong story/container, unsupported attributes/properties/ancestry, plain run, special/opaque owner, same-owner repeated and qualified hidden/related extra reference. Each cell retains its literal baseline Result and byte graph |
| f406_pair_note_immediate_input_and_publication | Actual committed first action followed by real unrelated header final-mark failure, held/fresh/source state, mixed ordinary/marked owners and unrelated pending revision. Verify exact immediate-input preservation, existing trace mapping and original graph |
| f406_pair_note_old_green_and_work | Existing ordinary ins/del, zero-reference, marked/N-lost/legacy, no-pair/no-note and supported repeated paths, zero/one/many attempted owners across parts. Passive actual qualifier/extractor/element/copy observations under cfg(test), not new runtime API or budget |

The private donor qualification may use a single explicitly ignored external-fixture lib test, with ordinary public suites not pretending it ran. Its exact local command MUST include --ignored and the private F406_WORD_DONOR_PATH configuration, require the input, authenticate its hashes and run the body. Missing configuration is a failed scheduled qualification, never a skip/pass. No private literal/path is compiled into tracked source. Controlled synthetic bodies are ordinary nonignored tests and retain independent literal expectations. The source preflight must review this actual fixture/carrier and environment protocol before first build. At final integrated source, rerun the private case only if affected source/applicability requires it, retaining the actual command rather than counting a default-suite ignore.

Test setup must provide independent actual destinations from the preserved expectation packet and controlled original XML, not future Native output. Avoid drawing raw donor attributes into logs. Before product repair freeze full test source, exact expected Results, per-cell setup/admission/deciding/lifecycle stages and caller configuration. Record every visited/unvisited branch. A failing first branch does not claim the second ran. Separate branch capture may retain both genuine first errors, but no caught Err or panic passes A2.

Genuine OLD RED is required on the actual integrated provider-ready Base, after every A1 premise passes. Historical Source6 may explain the defect but does not qualify a newer Base without source applicability. Preserve setup/admission failures as distinct frontiers. Some unsafe and old healthy cells should already pass OLD. Fixed requires all complete positive destinations and exact old controls, not just a disappeared error string.

Meaningful compiled sensitivities separately omit the new proof, ignore opposite pair members, reverse direction, omit note selection, omit all-story census, miscount duplicate revisions, swap destination owner identity and bypass retained guard/source owner revalidation. Each fault must be actually reached, fail its named semantic assertion and restore exact source. Existing lower cfg(test) hooks are not assumed across crates. Harness pure-data sensitivities do not count as product kills. A real current-source mismatch or retained survivor is a finding before completion.

## Test plan

The one gate is regression. Commands below are prospective exact configurations, not executed work. Use Rust1.97.1 via the mandated PATH prefix, RUST_MIN_STACK=8388608, --locked --offline --jobs 2, a unique F406 target in its own tree and bounded background logs. Never reuse F404/F391 targets or run cargo clean. Root grants each dependent runtime batch after source/controller review and the one compiler lane is free.

| Stage | Named work and command/configuration | Evidence |
|---|---|---|
| Iterate | `cargo check --locked --offline --jobs 2 -p rdocx --all-targets` | Actual source/toolchain/config and first checked Result |
| OLD/FIXED artifact | `cargo test --locked --offline --jobs 2 -p rdocx --lib --no-run --message-format=json` with the approved default-feature profile | Waited build0/build-finished, exact package/manifest/lib/test target/features/executable and retained artifact hash. No stale artifact after failure |
| Controlled Native | Actual chosen lib executable, each complete selector above with `--exact --list` then `--exact --nocapture` | Positive catalogue membership, all actual reached setup/predicate/lifecycle outcomes and raw streams |
| Private donor | Same chosen executable and positive `comparison::tests::f406_word_donor_complete_destinations --exact --ignored --list`, then `--exact --ignored --nocapture`, with private fixture-path configuration | Actual ignored-only body executes and passes both branches, not default-suite skipped credit |
| Existing controls | Same source/config lib artifact, exact existing `comparison::tests::ordinary_note_selectors_preserve_immediate_input_and_partial_order`, `ordinary_note_mixed_marked_removal_uses_one_original_coordinate_batch`, `ordinary_note_later_story_error_keeps_prior_success_and_immediate_bytes`, `ordinary_note_unselected_n_lost_v1_owner_stays_outside_ordinary_domain`, plus affected F404 no-note/decline/retained selectors rebound on the integrated Base | Use actual applicable unchanged evidence or run affected named controls. Freeze exact F404 selector census at source preflight, no invented name |
| Sensitivities | Same owned tree/config with one approved fault at a time, only reached deciding bodies, then exact restoration and fresh affected restored artifact/cohort | Actual semantic kills and restored GREEN, no compile/setup kill or automatic101 credit |
| Scoped | `cargo fmt --all --check`, changed-crate strict Clippy under `/verify --scoped F-X406`, `python3 scripts/prose_check.py`, `python3 scripts/sync_agent_skills.py --check`, diff checks and complete five-file HLD impact | Earned feature floor and independent microscope until0 defects/0 smells/0 nitpicks |
| Final integrated | `/verify --full`, same-input installed Python and CLI original public resolver/list/selector/save-reopen/held/refusal paths, schema/SDK/Word, binding/WASM/package/SemVer/resource/hash union | Real final source/artifact/input observations, all original pending riders retained |

The actual existing-control selector strings include the comparison::tests prefix for each listed suffix. The exact test carrier/protocol must enumerate complete argv before execution. Existing Python/CLI test carriers remain their original files. Name the proposed bounded installed Python test `test_paired_move_closed_note_owner_resolution` in existing `crates/rdocx-py/tests/test_core.py` and CLI test `paired_move_closed_note_owner_resolution` in existing `crates/rdocx-cli/tests/integration.rs`. The final focused Python command is the identified installed interpreter followed by `-m pytest crates/rdocx-py/tests/test_core.py::test_paired_move_closed_note_owner_resolution`. The corresponding existing CLI-binary regression command is `cargo test --locked --offline --jobs 2 -p rdocx-cli --test integration paired_move_closed_note_owner_resolution -- --exact --nocapture`. Bind the same frozen controlled package bytes/options, real native/CLI artifacts and interpreter/imported extension before execution. Do not reconstruct merely similar inputs in each consumer. Existing selector and atomicity controls remain part of the final union. This design adds no public export or new file. Final full configurations remain the canonical verify union, not a substitute per-feature full suite.

## Genuine LOCAL provider gate for the F392 diagnostic

Root may record a dependency-prefix completion only after the conjunction:

1. Both formal providers have their genuine approved LOCAL checkpoints complete and integrated as F406 Base ancestors.
2. Actual A1-A6 Native donor/controlled/old-result/held/publication/source/count controls pass on fixed source, including BOTH private donor branches and saved/reopened Native2/1 destinations. A no-note component or expected Err cannot substitute.
3. Meaningful actually reached sensitivities, exact restoration, applicable scoped strict/format/prose/adapters and all five HLD intent items pass. A separate independent full working microscope reports0 defects/0 smells/0 nitpicks.
4. Normal prepare/integrate consumes the source-bound evidence and records an actual integrated source ancestor for the later diagnostic. Root performs the required prefix/status metadata policy at its actual transition. Delivery records and final plan completion remain deferred to actual final acceptance.

This gate qualifies the repaired Native consumer of the existing authentic Word donor, not a safe F392 comparison producer. The existing native Word endpoint fixture observation is not a new Word action at F406 source. Installed Python/CLI, full schema/native/application/resource/compatibility and integrated final riders remain named additional debt. If a public binding change or new affected local runtime failure is found, revise the exact gate before credit rather than silently waive it.

The marker diagnostic still requires separate independent data/protocol assessment and an explicit actual runtime grant on this qualified source. Its subsequent result closes/refines Q144 only through the normal complete F392 design/review/approval. No automatic F392 approval, claim or native marker sufficiency follows F406 LOCAL.

## Resource and numerical contract

Actual lazy qualification allocates the existing provider pair vector per attempted part in addition to the renderer's own work. The extractor may search actual elements/pairs and copy every pair metadata occurrence into each distinct owner's existing proof. For actual E elements, P pairs, R attempted sites and K pair revision occurrences, extra work may include O(R*(E+P+K)), with proof metadata storage equal to the sum of K over proved owners, plus per-part inventories. There is no linearity, zero-copy, no-allocation or no-reader claim. Count real element/pair/metadata visits and copied strings/ranges in passive tests, including zero and many, without a new performance campaign or fake constants.

All source parses, metadata copies, retained Arc/range storage, qualified census and actual Source/publication operations remain charged under the existing limits. No new allowance, TLS credit, retained history or source-origin conversion. Numbers here are signed identities, byte offsets and physical counts, with checked range/count arithmetic. No rounding or unit conversion is introduced. Immutable49 baselines and seven source-bound samples stay unchanged.

## HLD impact

Update exactly these existing files before verification and implementation microscope, following hld-discipline current-intent rules:

- `docs/hld/03-architecture.md`, closed paired-reference composition, source ownership and no change to ordinary/V1 authority separation.
- `docs/hld/04-opc-and-packaging.md`, current source/census/range lifetime, common removal/publication and atomic single commit.
- `docs/hld/10-bindings-spec.md`, shared bounded resolver Err-to-Ok behavior with unchanged selectors/signatures and retained guard.
- `docs/hld/12-testing-strategy.md`, actual donor versus producer/Word fixture boundaries, pending/raw distinction, literal Native2/1 destinations and genuine LOCAL/final split.
- `docs/hld/14-development-backlog.md`, Root registration/ownership and formal provider readiness, without claiming completed native/final acceptance.

No HLD or canonical record is changed by this scratch candidate.

## Risk routing

- Parser/serializer/XML relocation: HLD04 and HLD06 preservation, qualified expanded names/namespace context, schema sequence, exact opaque source round-trip and original first errors.
- Shared Native/Python/CLI semantics: differential-testing same-input lifecycle/context, real per-element selectors, held/fresh/source/atomicity and exact public count/error.
- Finite grammar/compatibility/empty: zero/one/many actual owners, legacy/V1/N-loss/special/unused/repeated paths, ordinary partial policy and no global refusal.
- Native external evidence: pin actual version/actions/packages and independent physical endpoints. Internal self-consistency, schema and Word observations remain separate.
- Provider/evidence adoption: actual completed dependency prefix, scoped/clean microscope/integrated ancestry and policy only at real status changes. No reviewed-state dependency credit.

No public API, binding implementation, crate/trait/feature/font or new budget is selected. Bounded changed success behavior still receives final Native/Python/WASM SemVer assessment. Risk riders add final work and do not replace local regression.

## Hash harness and final acceptance

Expected unchanged for all49 entries. No baseline rerecord is authorized. Any unexpected output delta blocks completion and needs its own explained reviewed behavioral commit. Preserve seven source-bound samples and deterministic font mode. Full final requirements remain `/verify --full`, original F28745A/14G and RC3, independent Q-A430-28, both new-output Word families, F391 original contributor/native deletion, authentic/reference-only/external coverage still assigned to F392, exact SDK3.0.1 Office2019/2021 MaxErrors0, installed Python/CLI/supported versions/typing/WASM/package, original Source/Field/F352/F339/F333/F353/F362/F338 composition/resource constraints, F286 NativeAll/PythonAll/RSS/timing on final source, three-host SemVer, F321 version and the single authorized final hosted CI push/dispatch. No benchmark, oracle or compatibility criterion is waived.

Only the final authorized workflow handles merges/tags/publication. F406 cannot absorb or declare the full F392 producer, F391 original donor debt or sprint delivery complete. Existing failed epochs and all private custody evidence remain intact.

## Rejected alternatives

- Implement the consumer inside unapproved F392. Q144 and normal claim/start prohibit it and recreate the confirmed lifecycle cycle.
- Approve only a convenient fragment of F392 while Q144 blocks full approval. A separate bounded consumer avoids a second live plan or hidden waiver.
- Make F404 renderer LOCAL require full donor A8 before F406. Its explicitly approved boundary retains this next-owner frontier.
- Identify ownership from metadata/text/counts, omit other pair members or remove both notes. Actual reference/source/definition correspondence is required.
- Disable terminal protection, globally reject repeated references or clone/renumber to Word. These change unrelated public contracts and exact identity.
- Replay custody proofs or retain a successful proof across actions. Immediate actual source remains the only ordinary input.

## Implementation checklist

- [x] Root completes registration and canonical ownership/readiness reconciliation, then authenticates actual registration fields.
- [x] Different independent full contract review, Root adoption/approval and actual completed provider-prefix/ancestor checks.
- [x] Claim/start normally, freeze concrete test source/fixtures/configuration/commands and genuine provider-ready OLD premises.
- [x] Actual OLD semantic RED and baseline controls, then only the approved private proof extension.
- [x] Actual fixed positives/old controls, source-restored meaningful sensitivities and all HLD impact.
- [x] Scoped checks and independent working microscope until clean.
- [x] Prepare/integrate/checkpoint under the workflow.
- [ ] Grant later F392 diagnostic separately and retain every named final acceptance debt.

## Open questions and contract state

No unresolved product choice is delegated to the absent user. Root has adopted the bounded split recommendation, size M/regression and F404/F391 edges. Actual registration, provider readiness, fixture admission, old selector outcomes, compiled helper integration and independent review remain required factual/process gates, not assumed successes. If independent assessment identifies a concrete contract gap, register and revise it before approval. This candidate remains DRAFT. No Source, test, semantic RED/GREEN, Native/Word or provider completion is asserted by authoring.


## Root complete contract adoption

Root approves this complete consumer contract after independent full pass1 babfbcee18fb2ad22b0c375ac99c90e22290baeed6486d9e37baa1349e5284e8 records zero defects, smells and nitpicks and independently checks the actual registration delta. Historical candidate/DRAFT statements describe preparation and are superseded by this adoption only at design level. Q1365 registers F406 M/regression with formal F404/F391 prerequisites and no F392 dependency. The registration policy passed256 tests with2 skipped. Both provider contracts are approved, while actual completed LOCAL checkpoints and integrated ancestor checks remain mandatory before claim. No test, source, provider or final acceptance credit is inferred. Every implementation, actual ignored-donor LOCAL, review, HLD and final obligation remains.


## Q-S961-INT-1367, Regenerate the registered backlog summary

Root finds the generated backlog summary still reports761 features and627 done after the F378 provider checkpoint and F406 registration. The actual unique generated-table rows are762, with628 done,53 in-progress,77 pending-equivalent and4 archived. Root adopts mechanical regeneration of the existing summary from its actual milestone row blocks, retaining archived rows in totals and the established omission from active status sums. No feature row, owner, plan behavior or acceptance status changes in this repair. Future claim and completion actions must regenerate this same block from current rows. The existing S96.1 F-X406 registration owns this metadata finding.


## Actual provider-ready preparation, 2026-11-29

F391 now has its explicit genuine LOCAL completion at e021e908, preserving integrated source e452d879 and consumption095db14f. F404 exact Source9 integrates at68431352 and its approved renderer-only LOCAL is recorded completed after reviewed-state policy256/2 skipped and completed-state policy256/2 skipped in117.906 seconds. Root has checked all four source/checkpoint ancestors. Historical readiness paragraphs retain their original authoring context. Both formal execution cells are now done. F406 is still approved and unclaimed, with no tests or product implementation. The actual claim must bind its fresh Base and caller/configuration inventory. Renderer completion supplies no whole-donor A2 or F392 producer result. All original LOCAL, independent destination, sensitivity, review and final obligations remain.


## Q-S961-INT-1377, F-X406 private donor prerequisites must precede either action

Independent initial test-source pass1 D1 finds that the private case checks public revision count8 without exact story/kind/id membership and omits read/list receiver and paragraph immutability plus pending save/reopen/list prerequisites. It also fully checks the Reject comparand only after the first action. Root adopts complete privacy-safe independent public membership, read/list/pending lifecycle and both full literal comparand qualifications before either resolver branch. Preserve raw3 hashes, Native2/1 identities, empty public versus full raw text and every later graph/count/second-comparison obligation. Setup failures remain distinct from semantic RED. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1378, F-X406 publication roots need distinct exact payload mapping

Independent initial test-source pass1 D2 finds that returned publication handles are checked only for run opening and closing bytes. Duplicate or swapped marker/text ranges can pass despite correct package output. Root adopts distinct ordered in-bounds ranges selecting their corresponding actual qualified marker and text runs, exact controlled content and preserved properties, derived independently from original selected roots and retained payload facts. Preserve retirement and full note graph assertions, without copying expected spans from the mapper under test. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1379, F-X406 atomicity snapshots must include typed notes

Independent initial test-source pass1 D3 finds that failure and held snapshots cover package/main/styles/numbering but omit actual typed footnote ownership, content and public note views. A typed note mutation with unchanged package bytes can pass. Root adopts a complete immediate-input snapshot of actual typed notes and applicable public paragraph/note views plus existing held Arc/source associations, retaining every previous model/package check. Compare private snapshots through boolean-only assertions without disclosing their values or deriving expected state after failure. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1380, F-X406 unsafe note tests must respect each action and owner

Independent unsafe-owner oracle pass1 D1 confirms that exclusions introduced only in source note1 do not invalidate the unchanged main paragraph pair or the healthy closed insertion note2. Current OLD terminal failure without the new extractor is distinct from a legitimate fixed Reject that removes note2 and retains note1. Root adopts directed per-owner/action expectations, symmetric removed-owner negatives and exact retained payload graphs. Keep main untracked-run grammar decline as a separate case. Place the retained plain run after pPr and qualify its legal prepared shape rather than testing accidental schema order. Do not force a blanket whole-input refusal or infer fixed success before actual qualification. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1381, F-X406 referenced special owner keeps its early refusal

Independent unsafe-owner oracle pass1 D2 confirms that a qualified reference to separator owner1 triggers the existing exact special-owner validation error before ordinary discovery or main rendering for both actions. The authored Accept count6 and Reject terminal-error expectations cannot describe that public route. Root adopts the exact early refusal and immediate-input preservation for both actions, plus a separate unreferenced special-owner preservation partner with independently fixed census, counts and raw bytes. Do not move special validation later, treat setup failure as semantic RED or grant ordinary movement proof to special notes. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1383, F-X406 temporary note seed starts at two

Source inspection before any F406 build finds that f406_pair_input expects the first public add_footnote result to be1. Document::new has an empty footnote model, and the existing allocator uses max().unwrap_or(1)+1, so the temporary seed IDs start at2. Every controlled row would stop at that setup assertion. Root adopts only the seed expectation2 onward, preserving the independently authored replacement XML IDs1 onward, every final reference/definition graph and the actual public reopen. This reserves the real part before full controlled XML replaces it, with no allocator or product change and no semantic RED claim. Preserve Source1 and the unexecuted incorrect assumption. The existing S96.1 F-X406 story owns this finding.

Q1383 same-invariant closure: the zero-reference control also discards the real f391 helper return ID and removes a literal reference1. Root adopts capturing that actual returned ID and removing exactly its qualified reference run, with actual one-match and zero-reference premises. Controlled imported XML IDs1 onward remain independent and unchanged. Audit other real allocator helper uses for this same assumption, without broad literal renumbering or a new product rule.


## Q-S961-INT-1385, F-X406 tests must live in the existing test module

Actual Source2 first LIB ends101 with eight E0425 diagnostics and six cannot-test-inner-items warnings. The authored F406 block was inserted before the final file brace inside an existing root-level test function, rather than in comparison::tests. Its private F391 helpers are therefore out of scope, super::reopen_staged refers to the wrong parent, and the six requested selectors would not register. Root adopts relocating the complete unchanged authored block into the actual existing cfg(test) tests module and restoring the original containing test exactly. Preserve every fixture, oracle, imported ID, observer and old test. Do not widen old helper visibility, add a module/file, delete helper controls or count compiler failure as semantic RED. Preserve the full failed source and raw diagnostics, then obtain a different affected placement preflight and actual successful build/positive catalogue before any body. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1388, F-X406 pending main text follows its accepted-view getter

Actual Source3 private BODY1 ends101 at comparison.rs:62550 before either resolver action. Its main paragraph oracle incorrectly makes both tracked-content paragraphs empty. ParagraphRef::text calls CT_P::accepted_text, whose accepted revision walker includes Insertion and MoveTo while excluding MoveFrom and Deletion. Root adopts the independent source-derived main view: exclude the moved-from payload and retain the literal moved-to payload, preserving the five physical paragraph slots, exact membership, immutability and pending save/reopen checks. The separate footnote getter still excludes both tracked note payloads and remains empty. Do not learn an oracle from arbitrary failed output, change product getters or count this setup failure as semantic RED. Preserve the failed private body and independently qualify the corrected prerequisite before resolution. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1389, F-X406 publication fixture must satisfy the real field transport contract

Actual Source3 BODY5 ends101 before its intended note-removal domain. Its two arbitrary marker and deleted-text roots under deletion31 fail the existing publication validator. Accept discards that parent at revision.rs:1049. Reject lacks a complete complex field at revision.rs:1206. Root adopts a source-derived legal action-retained complete field fixture with actual distinct ordered roots and independently derived counts, preserving held-input, immediate-input, root rebasing and later-error controls. Do not broaden the product validator or claim these failures as semantic RED. Any invalid discarded-publication expectation requires explicit contract reconciliation rather than silent removal. The existing S96.1 F-X406 story owns this finding.


## Root adoption of the complete Source4 fixture reconciliation

Root adopts the full reconciliation below after the independent candidate preflight reports0 defects,0 smells and0 nitpicks. Its exact immutable candidate is ad17b0713c0c5a199ba83a200e7d69f59d6feb3f1d71506af28a0ccfdce580d2 under manifest95b6f3aaca2e312aaf553d5e9bf71ab082f78c0285befac9d731cf2f050a3775. The actual report is `.claude/reviews/F-X406-tests-source4-pass-4.md`, SHA f805c12f236e1b720171b251d510dd9e44c487f53af549ab494412437f544174. The following complete text supersedes only the incompatible successful arbitrary-root mapping and discarded-parent retirement expectations under Q1378 and Q1389. Every supported removal, publication, atomicity and final criterion remains. This is contract adoption and permission for the reviewed fixture application, not runtime or LOCAL credit.

# F406 Source4 Q1388 Q1381 Q1389 fixture candidate

NORMAL test-fixture remediation candidate, not implementation, adoption or runtime credit. No worker mutation is authorized by this packet. Root's latest instruction requires a different candidate preflight before APPLY. Source3 LIB0 and its full six-body OLD cohort remain immutable. The actual compiler/artifact/case/stage records belong to Root, not this candidate.

## Actual prerequisites and intent

Before the FIRST worker mutation, the author authenticated Source3's31 manifest payloads and all live7196 tracked,355 crate,24 Native and30 configuration entries. POST-COHORT-PRE-MUTATION records UTC2026-11-29T10:10:05.534210Z and all exact map hashes. No worker mutation has occurred. This is genuine post-cohort readback, not a reconstructed post-hoc statement. All candidate changes below are confined to the existing F406 block in scratch.

Q1388 changes only the pending MAIN paragraph getter oracle, retaining independently frozen moved-to slot3 and empty moved-from slot1. ParagraphRef::text -> CT_P::accepted_text -> accepted revision walker provides source authority. The separate pending footnote getter remains BOTH empty. The sealed earlier preparation and its source proof remain applicable. No private literal, author/date or additional ZIP member is printed/copied here.

Q1381's intended early referenced-special refusal requires a legal prepared special owner first. Retyping normal1 while keeping its tracked wrappers fails factory story discovery before that refusal. The candidate instead replaces the exact qualified owner1 range with an independently literal legal separator1 definition, proving unchanged prefix/suffix bytes and preserving all other owners/relationships. Main references stay1/2. The real public reopen must succeed, normal keys must be[2], and public revision count is independently6: four main and two normal2. The existing exact error for both choices remains footnote reference1 targets a special owner, followed by unchanged immediate/held state. The separate unreferenced special preservation partner and every other A4 cell remain unchanged.

## Q1389 exact publication contract reconciliation

Source3's positive fixture was incompatible with the existing complete-field publication contract. revision.rs Base1045-1070 requires roots under one actual selected action-RETAINED Insertion/Deletion parent, covering every child. Base1205 requires a complete complex field with outer begin/separate/end geometry. Arbitrary marker/delText roots under deletion31 are not a successful publication witness. Parent-discard roots are not success-to-None evidence for this API.

Preserve those original two complete literal roots under31 as exact existing atomic negatives for each action, on the same original pair/header input. Accept must return the exact another-or-discarded-revision error. Reject must return the exact lacks-one-complete-actual-complex-field error. Snapshot immediate receiver and held clone before each call and require both unchanged afterward. Their original marker property/text content remains independently fixed. No validator broadening, arbitrary Err acceptance, removed test or reinterpretation of failed output as success occurs.

The successful transport witness uses a SEPARATE normal42 with one action-retained revision300: ins for Accept, del for Reject. Its five full immediate run roots are begin, instruction, separate, displayed result and end. The first run retains bold properties, the result run retains color112233, the instruction is PAGE with explicit preserved spaces, and the displayed result is literal1. Rejected deletion uses original delInstrText/delText and independently expects restored instrText/t according to revision.rs:4125-4127. All other complete literal root bytes/properties remain fixed. Five distinct ordered ranges with exact corresponding complete payloads detect duplicate/swapped handles. The mapper's returned spans do not supply expected literals or expected geometry.

Normal42 is EXPLICITLY an unreferenced retained normal owner, not an invented selected removed owner. The existing Base comparison::tests::ordinary_note_mixed_marked_removal_uses_one_original_coordinate_batch at comparison.rs:32001-32117 has an unreferenced normal42 with retained ins300 and the same five-run complete PAGE-field structure, and actually exercises NotePublication::new plus the public resolver. The present candidate adds an untracked qualified normal marker outside the publication parent. It independently requires normal keys[1,2,42], no admitted reference42 and no complete physical census42 before either successful call. It does not mint comparison ownership or bind field42 to paired removal. The Reject direction is source-derived from keeps_content and deleted instruction/text restoration, still requiring real admission/runtime. Do not call the fixture output of a real comparison producer: it is a controlled public-admission input using the real existing supported field-publication carrier.

The opposite normal1/2 paired owner is still genuinely removed. The pair/note membership is unchanged8, field300 adds1 and unrelated header900 adds1, so pending public count is10. Select the actual original8 IDs plus300, excluding900. Successful selected resolution must return9: four main, two physically removed-note revisions, two retained-note revisions and one retained-field revision. Exactly one header revision remains. Both successful field-publication cases must retain ALL five mapped roots under actual ordinary p/r owners in output bytes identical to the real note package publication. A field's root is not expected discarded merely because a different note owner is removed.

The full final graph is independent: one paired retained note2 for Accept or note1 for Reject, plus normal42 text1/marker1. Main paragraphs are amber, pair0arm0 and jade with the actual paired reference in paragraph1 at char offset17 and its reference-only run. Special definitions and actual footnote relationship rows remain unchanged. Main/note physical revisions and move ranges become0. The unrelated header remains the sole pending revision through save/reopen.

Held prior state remains unchanged across success. A subsequent reject_all must hit the real unrelated final-header-mark failure and preserve the actual earlier successful receiver and current held clone. Existing F391 mixed marked/ordinary and later-error controls still run independently. Source3's invalid discarded-parent expectation is reconciled explicitly into a negative control, while actual note-removal retirement remains positively observed through removed owner absence, counts, graph, ranges and references. No success-to-None promise is retained for an API that requires an action-retained parent.

## Source and coverage boundaries

Candidate changes are exactly the Q1388 getter condition/message, whole special1 prepared fixture, and the existing publication test body. No production getter/validator/resolver, old F391 helper, module/file/import/visibility, passive revision observation, other test body, private data or original accepted native destination is changed. The previous entire Base production/test image recovers by removing the existing F406 block. Revision stays e299063d.

This is not an extension of the production contract. Root already provisionally adopted the legal field direction under Q1389. This packet explicitly reconciles Q1378's marker/text successful-mapping and retirement wording with the real field API: original invalid roots are negative, legal field roots carry successful exact rebasing, and opposite closed-note removal carries retirement. Different independent review must accept this coverage composition before APPLY. If it finds unsupported syntax or incomplete source/error/count premises, stop the candidate rather than changing product policy or silently weakening a requirement.

No additional new work assertions are fabricated. Source3 BODY6's three eligible-owner0-versus2/4/4 frontiers remain pending new extractor work, and five old controls passed only in Root's actual epoch. Source3 BODY1/4/5 setup/oracle failures are not product RED. All actual producer/read/list/selector/graph/atomicity/held/extractor/count/work/sensitivity/restoration/scoped/HLD/microscope/installed/LOCAL/final requirements remain. Candidate syntax and source preservation checks are not compilation or Native qualification.


## Q-S961-INT-1390, F-X406 cached pair searches need actual work observations

Independent Product1 production preflight D1 cites frozen revision.rs.after:2542. The extractor scans cached candidate pairs for each otherwise eligible reference, but its observer records no actual predicate visits. Qualifier construction counters do not measure repeated cached searches. Root adopts a passive counter at the real pair predicate and source-derived numeric zero, one-pair, multiple-pair and shared-inventory owner assertions. Extend only the existing private test observer representation if needed, retaining its existing measurements and all production policy, error order, quotas and independent destination assertions. No fake counts or semantic GREEN credit follows instrumentation. Preserve Product1 and its actual successful compile, then independently assess the affected change before runtime. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1391, F-X406 genuine note paragraph metadata declines before pair proof

The first actual Product2 run passes all private donor premises and independent comparands, yet both pristine actions still return the original terminal error. Controlled pair and work cases pass. Static diagnosis locates an earlier note-shape decline at frozen Product2 revision.rs.after near2697: its paragraph attribute allow-list excludes the genuine source owner rsidDel and destination owner rsidP. comparison.rs skips those owners before the new pair extractor. The main paragraph qualifier already admits these Word metadata names. Root adopts a concrete paired-only metadata closure proposal with strict existing lexical checks, complete actual pair and definition selection, unchanged old ordinary grammar and errors, and discriminating no-pair, partial, foreign and malformed controls. Independently close the exact callable and ordering contract before implementation. A global ordinary-grammar expansion is not implicit permission. Preserve the first failed repair, all passing controlled outcomes and private raw-member limits. The existing S96.1 F-X406 story owns this finding.


## Q-S961-INT-1392, F-X406 publication graph must retain the independent cobalt paragraph

Actual Product2 publication cases pass count9, held state, all five complete root mappings, real later-error atomicity, save/reopen and note definitions, then fail frozen comparison.rs.after:64183. The expected main literal omits the fixture cobalt paragraph. The immutable input builder inserts cobalt between source and destination arms, so its independent complete destinations retain amber/cobalt/moved/jade for Accept and amber/moved/cobalt/jade for Reject. The reference is in paragraph2 for Accept and1 for Reject at the unchanged offset17. Root adopts those source-derived full literals and action-specific reference indices, preserving every existing count, root, property, note, special, relationship, atomicity and lifecycle assertion. This corrects the fixture oracle, not product output or donor identity, and cannot be learned merely from failed output. Preserve the failed attempt and independently preflight the exact correction before affected runtime. The existing S96.1 F-X406 story owns this finding.


# F406 Q1391 paired-only passive paragraph metadata amendment

DRAFT complete bounded contract amendment. Normal causal diagnosis and author proposal only. Requires different actual contract review and Root adoption before implementation. Product2 worker remains frozen, current Product2 source artifacts are not changed, and no new Native/Cargo/Word action occurred. Keep the full existing F406 contract and independent literal destinations, except the precise private callable/ordering extension below. No global F391 grammar widening is selected.

## First decline and unchanged actual history

Product2 private A/R both pass actual A1 and both independent Native2/1 comparands, then retain the terminal note guard. In contrast all76 controlled cells in bodies2/3/4/6 pass. These are actual Root outcomes, not proof that the donor's shape reached the new pair path. Q1392 separately concerns BODY5's late main-graph oracle after its actual positive count9/five-root/held/later-error/note-graph frontiers pass.

Authorized raw3 structural inspection isolates an earlier donor condition. In frozen Product2 revision.rs.after:2680, ordinary_note_shape permits paragraph Word rsidR/rsidRDefault/rsidRPr and qualified w14 paraId/textId only. At:2687 it declines the owner when any attribute is outside that set. Normal1's actual paragraph has Word rsidDel, normal2's has Word rsidP. STRUCTURE records namespace/name/owner IDs and existing eight-hex booleans only. Both new values satisfy the old eight-hex lexical predicate. The normal owner itself has only qualified id, and the disallowed paragraph attribute is reached before its note revision content. No private text, author/date or metadata value is disclosed.

comparison.rs.after:5813 immediately skips a None shape, before reference extraction or inventory. The controlled f406_pair_input note paragraphs omit these attributes. The existing MAIN F404 pair classifier already permits rsidDel/rsidP at revision.rs.after:2051, but it cannot repair the earlier independent note grammar. This is the first source-backed decline on the actual preserved donor note shape. No inference from the terminal error alone or claim of an executed new diagnostic is supplied.

ENTIRE-NOTE-TRACE records the ENTIRE two-owner counterfactual admission, not only the first metadata condition. For each current normal owner it preserves exact authorized XML owner/paragraph/revision/node ranges and IDs, qualified attribute names and 19 guard booleans. All are true under ONLY the proposed two additional valid metadata names: owner identity, Word qualification, direct paragraph/properties/mark order, complete same-direction mark/content metadata, finite run attributes, marker/scalar structure, text token class, whitespace gaps, property order, ParagraphMarks cardinality and marker position. Existing actual A1 supplies the typed two-revision memberships per owner. No second later unsupported shape was found statically. This is not the result of calling the new Rust helper, source-origin proof from bytes or runtime GREEN. Actual current prepared Source/Arc and fixed whole-donor resolution remain mandatory.

F391's canonical exhaustive paragraph row at plan:76 explicitly omits those two names. Therefore adding them globally would change existing ordinary/zero-reference removal and is a real scope extension. Select paired-only treatment instead. Both old-helper Result semantics and the old strict grammar must remain available unchanged. The original failed Q1352/Q1365 and all subsequent donor receipts remain immutable.

## Exact private callable changes and current census

Change the existing grammar method, not add a duplicate parser:

```rust
pub(crate) fn ordinary_note_shape(
    &self,
    owner: Range<usize>,
    paired_paragraph_metadata: bool,
) -> Result<Option<OrdinaryNoteShape>>;
```

false means EXACT old grammar and old Results. true additionally permits ONLY qualified Word rsidDel/rsidP on an otherwise admitted ordinary note paragraph, under the SAME existing length8 ASCII-hex check. All other owner/paragraph/run/property/namespace/gap/marker/special/opaque/scalar/definition rules are identical. The mode is not Source privilege or a default. It does not allow either name on any other element, ignore an unknown attribute, normalize a value or authorize movement from metadata.

Current Product2 census is one method definition at revision.rs:2600, one production caller comparison.rs:5813 and two existing direct grammar tests comparison.rs:32318/:32655. Every current call migrates mechanically with false, preserving its existing assertions and outcomes. The ONLY true call is the new paired fallback specified below. That is a second real use of the same substantive parser, not a forwarding facade. No public/binding signature changes, generic, trait, module, file, type or new note-shape representation.

Factor the existing extractor's substantive direct chain check into one shared same-tree helper:

```rust
pub(crate) fn paired_note_reference_paragraph(
    &self,
    element: Range<usize>,
) -> Option<(bool, usize)>;
```

It finds the exact qualified current footnoteReference span, actual qualified modeled run, direct qualified modeled MoveFrom/MoveTo wrapper with matching actual revision kind, and immediate qualified p. It returns actual direction (true for MoveTo) and actual paragraph element index. It returns None for plain/foreign/unsupported intervening ancestry. Copy the current extractor checks exactly, deriving direction from the real wrapper instead of an expected note direction. No parse/error/source object is introduced. Numeric element indices never escape the immutable tree's operation-local consumer.

There are TWO concrete consumers: the existing paired_ordinary_note_reference_revisions and the new strict-declined owner gate. The extractor keeps its existing signature and Option<OrdinaryNoteRevisions> return. It calls this helper, compares actual direction to its existing addition operand, then retains its existing unique-pair search and every actual occurrence from both paragraphs. Same-tree/counterpart/private-field policy stays. This helper is substantive shared validation, not forwarding-only indirection. All old renderer calls and ParagraphMove initializer remain unchanged.

## Complete owner control flow and Result ordering

Keep the current part borrowed-tree map and optional cached current-scope Accept inventory, all existing marked exclusions, full qualified census and one-reference rule. For each current normal owner:

1. Call ordinary_note_shape(span,false) at its CURRENT position, BEFORE per-owner reference matching. Its Err propagates unchanged. Save its Option. This preserves every original strict Err and every strict Some result.
2. Gather the same admitted references and compare the same complete physical census exactly as current code. More than one actual reference or any mismatch declines. Keep actual part/Arc/definition association, not equal bytes.
3. For strict Some, execute the existing Product2 path unchanged: old ordinary_note_reference_revisions first, Err unchanged, Some direct, and only its None with complete closed-note selection may obtain the inventory/new extractor. Old zero-reference and partial selected-proof behavior stays. Do not reroute a healthy old Some or add new calls on its ordinary ins/del path.
4. For strict None, zero references declines with its OLD behavior. For the sole actual reference, call paired_note_reference_paragraph on its actual retained reference tree. Plain ins/del, no-pair ancestry or foreign/intervening wrappers decline here. Do not invoke the old ordinary-reference helper in this branch: it was NOT called after strict shape None before this amendment, and newly exercising an ins/del helper Err could change an unrelated old Result.
5. For an actual direct move candidate, lazily obtain that same part's qualified_paragraph_moves(Accept,current_scope), reusing Some(empty) or the existing nonempty inventory. Call the existing extractor ONCE with the actual direction obtained in step4. If it returns None, decline before trying extended note grammar. The successful owned revision vector is retained and reused below, never extracted/copied a second time for the same fallback candidate.
6. Only AFTER this actual complete selected pair proof succeeds, call ordinary_note_shape(span,true). Err remains a discovery Result consumed at the existing deferred point after main rendering, with no catch/optional success or arbitrary new error. None declines. A Some must have shape.addition equal to the actual reference direction and every actual closed note revision selected in current scope. An incomplete note definition declines even though the MAIN pair is fully selected. Metadata cannot choose direction or make an unselected note complete.
7. Construct the SAME existing OrdinaryFootnoteOwner with that actual closed shape/current source/ref/census and the retained pair occurrence vector. Its existing final selected conjunction still covers every real note and pair occurrence. Use the existing removal/count/publication/late all-story reference validation/settlement/sole commit unchanged.

The actual pair proof may be reused directly as the prepared reference_revisions branch, using only ordinary local variables/Option<Vec> and the existing owner representation. The strict Some branch still computes its original reference vector once. No duplicate parser, note clone, ticket, Source mapping, registry or new public guard is selected.

Existing discovery errors remain DEFERRED as before: actual main rendering still wins over a discovery error. This extension can newly reach the extended parser's existing attribute/XML Result only AFTER strict None and a genuine complete selected direct pair. It may therefore expose an existing note parse error in that narrow attempted paired metadata domain where old strict grammar declined earlier. This is explicitly disclosed, not a guarantee of unchanged competing malformed-note diagnostics. Plain ins/del/no-reference paths never call true or exercise new reference-helper errors. No valid input gains an invented refusal, generic None/Source bypass or broadened acceptable terminal error.

## Lazy work exception and actual observations

For strict Some, the Product2 closed-complete-note-before-inventory rule stays unchanged. For strict None direct-move candidates, genuine complete pair qualification/extraction now precedes knowing that extended note shape and full note selection succeed. This is an EXPLICIT narrow ordering/work exception. A partial or unsupported such candidate may build an inventory and copy pair metadata before it declines. Do not claim it inherits an old zero-inventory predicate. Marked, repeated/mismatched-census, zero-reference and plain ins/del candidates remain outside this new inventory request.

Cache actual qualification once per reached part, including empty inventory. The shared chain helper's actual element visits are counted at EACH real invocation. On this fallback it can be called by preliminary gate and again inside the extractor, so count both searches, rather than assuming a single traversal. The successful pair occurrence vector is copied only once and reused. Do not call the extractor again after true shape admission. Existing actual pair-candidate predicate counter covers each search evaluation and uniqueness next(), including work eventually discarded with an unsupported/partial candidate. Existing metadata/range/string-copy accounting records real temporary copies. Extend passive numeric-only observations if necessary to distinguish the two actual chain consumers, without changing production policy or imposing a quota.

No budget, Source authority or XML ingress credit is created. The parser retries only an actually selected pair candidate's current note owner and uses existing immutable tree/raw ranges. This is at most the strict grammar scan plus one bounded true-mode scan per such owner, one actual qualifier per reached reference part and actual per-reference candidate search. Account both attempts and copied metadata. Do not replace actual counters with roster sizes.

### Live resource bound and exact passive observation extension

Retained proof storage alone is NOT the bound for the new branch. Let K_proved be all actual reference vectors retained by previously admitted owners in this discovery, K_candidate the CURRENT attempted pair vector with its actual allocated capacity and author/timestamp capacities, and N_candidate the current extended parser's actual note-node maps/ranges/shape metadata. Live storage includes borrowed immutable trees/source Arcs, per-part qualified pair inventories, K_proved PLUS the maximum currently in-flight (K_candidate + N_candidate + conversion storage). Failed/partial candidates incur their real searches, copies and temporary K_candidate even when they add zero to K_proved. Discovery is serial, so it does not retain every failed candidate vector across owners. Drop it on decline.

When converting the successful pair Vec<(Range,Metadata)> into the existing Vec<(String,Range,Metadata)>, account both actual vector buffers while conversion is in flight, plus the actual cloned part strings. Move each metadata/string value into the destination rather than cloning it again. The temporary source vector and new destination vector may coexist until consumption completes. Neither that overlap nor extended grammar scratch is free. Existing owner storage/part keys, current source Arcs, old strict scan and qualified inventory work remain in the total. No Source/input capacity funds them.

Actual attempted time includes strict-note scanning, preliminary direct-chain search, lazy qualification once per part, extractor's own chain search, full visited cached candidates, pair subtree visits/copies and the true-note grammar scan. Sum copies/work over ALL attempts, not just successful owners. Cache qualification and reuse the one successful candidate metadata vector. Do not perform a second pair search to populate the final owner. Unsupported/partial true-mode candidates explicitly record work before decline.

Extend ONLY existing cfg(test) ParagraphMoveWork with f406_extended_shape_attempts and f406_pair_metadata_peak_bytes. Increment the first at each actual ordinary_note_shape(...,true) entry. Update the second from the actual extractor Vec allocation capacity and actual cloned author/timestamp String capacities after each real push, including vectors later declined. Maintain a test-only running cloned-string capacity total to avoid rescanning the whole Vec after every push. Actual existing node/candidate/revision-copy/string-length counters retain their current meanings and include failed attempts. The shared chain helper records real visits each invocation.

The existing cfg(test) f406_take_pair_work changes from an optional array of four usize values to six usize values, preserving indices0/1/2/3 and appending true-shape attempts at4 and actual candidate metadata peak bytes at5. The exact new private signature is:

```rust
pub(crate) fn f406_take_pair_work() -> Option<[usize; 6]>;
```

Existing five call sites stay source-compatible through their indexed/ignored usage. No public or release API changes. Add numeric diagnostics for these fields. New partial-note/unsupported tests require actual complete-pair proof work and true-mode attempt, then declining ownership as appropriate, with nonzero actual candidate storage where metadata was really copied. Keep existing zero ordinary/no-reference observations0 and add corresponding new-field checks.

Positive tests independently measure retained returned vectors/capacities and part/author/timestamp strings, then combine those retained terms with the actual attempted candidate peak and the documented single-candidate parser/conversion terms for bounded work assertions. They must not claim peak RSS from a sum of scalar counters. Final RSS/timing/resource gates remain actual final-source observations. No new hard quota, refusal, panic or capacity is proposed by this accounting.

## Required test-only OLD phase before production amendment

Freeze controlled fixtures and independent expectations against CURRENT Product2 BEFORE this new production change. Root alone owns the actual source-only test batch, independent preflight, build/CAT/BODY grant and disposition. No actual OLD outcomes for these newly constructed metadata cases exist yet. They MUST be measured and frozen, not guessed from a terminal string. Preserve safe partial successes as well as precise refusals. The existing76 controlled GREEN cells and actual donor failures are retained evidence, not substitutes for these new cases.

Add subcases within the existing six carriers, without changing existing literal destinations:

- Controlled complete pair with closed note paragraphs carrying independent valid Word rsidDel/rsidP eight-hex literals, both directions/actions and both attributes swapped between directions. Only real pair role/shape chooses ownership. Actual OLD preserves the strict-grammar frontier. FIXED must resolve count8 and complete independent destination/lifecycle. Donor Native2/1 and ALL existing A1 premises remain mandatory.
- The same complete MAIN pair selection with note MARK-ONLY and note CONTENT-ONLY definition selection, each direction, while every main pair occurrence is selected. These MUST reach successful pair proof and then the extended note-selection gate. Freeze their actual Product2 Result/residual graph first. FIXED preserves that exact old behavior and immediate receiver policy. Include a meaningful compiled omit-extended-note-selection sensitivity whose selected complete main pair passes, so it cannot be killed solely by earlier incomplete-pair decline.
- Additional incomplete MAIN pair with a fully selected extended note: current qualifier declines before true grammar. Freeze exact old Result, which may be a safe partial success. No blanket new refusal or changed successful partial operation.
- Normal ordinary ins/del references with the same two passive paragraph attributes and no moves, both actions, plus an actual zero-reference owner and an empty/no-note input. Freeze Product2 exact count/error/residual graph and preserve it. These never invoke true grammar or pair qualification. Existing strict direct grammar tests mechanically pass false and retain old assertions.
- Qualified Word metadata with invalid seven/nine-digit/nonhex values, namespace-foreign same-local attributes, extra opaque attribute, unsupported property/owner and counterpart note mismatch. Keep every old exclusion and exact actual OLD outcome. Valid rsid values do not excuse an unrelated opaque/foreign/structural defect. Include mixed one healthy extended owner plus one unsupported counterpart to prove per-owner behavior.
- Lazy zero/one/multiple-pair and multiple-owner controls include successful extended candidates and strict-declined unsupported/partial candidates. Assert actual once-per-part qualification, real chain/candidate visits and exact metadata copies, with actual discarded proof work explicit. Keep Product2 ordinary/zero-reference zero-search controls and every current two/four/eight measured search.

After actual OLD is independently disposed, implement only the adopted amendment and obtain fresh FIXED Native/graphs/held/atomicity/source/work. Required sensitivities omit true metadata admission, admit an invalid/foreign value, bypass true-shape note selection, mismatch reference direction and disable whole-pair proof, each with a reached independent assertion and exact restored GREEN. This adds no default-refusal assumption. Full scoped/HLD/microscope to0/0/0/integration/provider LOCAL and installed/final riders remain.

## Q1392 independent tiny oracle correction

The separate candidate image in this packet changes ONLY the late publication test's main paragraph array and Accept reference paragraph. The immutable f406_pair_input inserts cobalt between source and destination arms, and existing f406_controlled_destination independently codifies that order. Actual BODY5 already passes the nine count/five exact roots/properties/held/later-error/immediate atomicity/save-reopen/note graph before its incorrect three-paragraph assertion. Both actions' deeper main-reference assertion was unvisited.

Independent expectation is Accept amber,cobalt,moved,jade with reference paragraph2, Reject amber,moved,cobalt,jade with reference paragraph1. Char offset17, selected9/header1, note42, five roots, relationships/specials and every other assertion stay exact. No production policy or pair proof is changed by this candidate. Keep its separate inverse/full-image proof and obtain different affected preflight before any APPLY. Its corrected tails still need actual execution, not credit from the earlier partial pass.

Root owns metadata registration/adoption and HLD current-intent reconciliation in the existing five files. No new dependency or provider completion status is implied. This proposed extension affects paired closed-note proof only. F391 ordinary/zero-reference grammar remains strict, and all earlier evidence retains its exact original source applicability. END DRAFT.


## Root adoption of the complete paired-only metadata amendment

Root adopts the entire preceding Q1391 amendment and independently reviewed Q1392 tiny oracle correction after the different full contract review reports0 defects,0 smells and0 nitpicks. The approved metadata extension is limited to an actual complete selected pair after strict shape None. Existing ordinary and zero-reference grammar remains strict. All explicit callable migrations, strict-None work and error-order exceptions, failed-attempt capacity accounting and full discriminating matrix apply. The actual new test-only Product2 OLD phase must complete and receive causal disposition BEFORE production changes. This adoption authorizes preparing that test-only candidate and the exact reviewed Q1392 correction. It does not authorize skipping OLD, claim donor success or grant LOCAL completion. The final reviewed implementation remains subject to normal verification and microscope.


## Root adoption of all44 measured OLD compatibility dispositions

Different runtime pass4 reports0 new defects,0 smells and0 nitpicks, SHAab6d9a7b065c948f99a39fd6fc2272c4abf58239a21d7bb9a2750246bf06fa53. Root read the complete44-row result and residual table and adopts the exact immutable `BASELINE-44.json` under runtime manifest a4823acaf4c1fef14e8931e3f6c77c9cebf5b87df0b4e770a7e876048b88339c. Every labeled old Result, full graph, selection, remaining membership and raw main/note hash must become a concrete compatibility assertion, with immediate, held, real-Err atomicity and saved/reopen checks retained. Preserve safe Ok7 content-only operations with their unselected marks, ordinary/zero-reference Ok2, direction-compatible Ok8 with both definitions and empty Ok0, alongside the two exact old refusal causes.

Root authorizes preparing that assertion-only successor on unchanged Product2 production. All44 require actual qualification after independent source preflight before a new production grant. The12 new-domain positives remain expected successful fixes with genuine OLD terminal RED, and the private donor remains unresolved. Do not freeze old discovery-work0 for new direct-move candidates: the adopted narrow fallback permits real qualification/copy/parser work before extended-shape or note-selection decline. Old plain, zero-reference and no-note no-new-work obligations remain. BODY5 has both complete publication cases actually GREEN. No full LOCAL, sensitivity, completion or final acceptance is implied.


## Q-S961-INT-1402, F-X406 assertion translation must preserve unrelated tests

Independent assertion source pass2 cites comparison.rs.candidate:59769 and59777, where two existing heading-boundary test identifiers were renamed outside the F406 assertion carrier. Root adopts restoring exactly those two sites to the actual OLD beforeimage. Preserve all44 adopted compatibility assertions, the12 new-domain positives and unchanged production. Prepare a distinct successor with exact inverse and maps, obtain independent affected preflight, then qualify the44 actual assertions on unchanged production before any production amendment. This is a bounded source-scope finding owned by the existing S96.1 F-X406 story. No status or runtime success follows registration.


## Root adoption of the exact Q1402 assertion successor

Different affected source pass3 reports0 defects,0 smells and0 nitpicks, SHA4515c09cc0fb92cb4a1230e87817036564c0b6075bc06cf7f630eba3886bb951. Root adopts exact assertions2 comparison8916dd34 under manifest179c4bd1. The complete F406 assertion translation remains as reviewed in pass2, while both unrelated identifier changes are restored to OLD. Revision remains exact0738074a and Product2 production is unchanged. Root may apply this exact assertion-only image with full actual guard authentication and progress acknowledgement. Fresh identified build, completed positive exact catalogue and actual44 compatibility qualification remain required before any new production amendment. The12 separate new-domain OLD failures retain their causal RED status. No FIXED, LOCAL or completion is granted.


## Root disposition of actual OLD44 asserted compatibility

Different actual runtime pass5 reports0 new defects,0 smells and0 nitpicks, SHA94b6ba788e3b9ef07f789252378cadbc0c5709cd1c02b539f0ab1c3a038490ec. Root adopts the actual64-case ledger under runtime manifest85b18f90: original8 PASS, all44 exact OLD compatibility assertions PASS,12 required new-domain cases still reach their admitted old terminal failure. They are classified by actual label and stage, including the two mixed cases scheduled later. The aggregate101 is not a compatibility failure and is not FIXED success. Complete actual source/config guard maps and copied artifact remain exact.

The mandatory unchanged-production OLD44 assertion prerequisite is now earned. Root authorizes completing the bounded Q1391 production candidate for independent full affected source/contract review. Actual application still requires that review to end clean and a separate exact Root grant. Preserve the canonical six-value getter, all44 existing behaviors and all prior native/private/publication obligations. No repair, LOCAL/provider readiness or completion is implied by this disposition.


## Root adoption of independently reviewed paired-only production candidate

Different full affected production source/contract pass1 reports0 defects,0 smells and0 nitpicks, SHA323db977aa3b58482a68c764924fb968ae042437770735ff17a1eaf5537c5866. Root adopts exact comparison8319f694 and revision590b5635 under manifestc726606b, after actual OLD44 assertion qualification. The full paired-only amendment, strict ordinary path and error ordering, real full-pair proof before true grammar, complete note selection and six-value work/resource observation contract apply unchanged. All44 exact compatibility predicates and prior76/private/publication/lifecycle obligations remain.

Root authorizes only exact application under the exclusive worker lease with actual before/after maps and current progress acknowledgement. Compile/typecheck and fresh six-body FIXED execution are unperformed. Root must identify the artifact, complete positive exact catalogues, bind fresh owned private outputs and preserve first unexpected frontiers. Sensitivities, scoped verification and full independent working microscope remain required before any LOCAL/integration readiness. This adoption claims no successful repair or completion.


## Q-S961-INT-1405, F-X406 direction sensitivity needs a deciding proof assertion

The production candidate compatibility helper at comparison.rs.candidate:64523 observes actual ownership proofs but does not assert exclusion of the mismatched direction owner. Source analysis shows removing only the direction comparison can still preserve the frozen Ok8 and both-definition result because common removal retains that action-opposite owner. Root adopts a separate bounded assertion-only successor excluding the actual action-removed mismatched owner from the observed proof vector. Preserve all44 literal results and graph/lifecycle assertions. Obtain independent affected preflight and qualify the unmutated assertion before running its meaningful omission sensitivity. Selection sensitivity must account for the existing redundant local and final selection checks rather than claim a masked omission was killed. No product policy change or mutant outcome follows this registration. The existing S96.1 F-X406 story owns this finding.


## Root adoption of the Q1405 direction witness

Different affected source pass1 reports0 defects,0 smells and0 nitpicks, SHAe08b2fc8928772d7fca8ce67f105832bcb7f60a05fa3a2e93e8550f3ee9f756e. Root adopts exact comparison7268829b under witness manifest16c8544e. The sole seven-line assertion requires actual direction-row proof IDs Accept2 andReject1, derived from the physical input roles. All44 literal Results/graphs/lifecycle and all production remain unchanged from independently reviewed8319/590. Root may apply this exact assertion before the fresh FIXED cohort, preserving the production all-targets check at its exact preceding source. Actual healthy assertion execution remains mandatory before its omission sensitivity. Prefer every sensitivity rebased onto the same qualified7268/590 baseline. No sensitivity kill, FIXED or LOCAL is claimed by this adoption.


## Root disposition of the full136 FIXED cohort and sensitivity readiness

Different actual runtime pass6 reports0 defects,0 smells and0 nitpicks, SHA9bc78f494fc0c274c6893550df1ce9fef182c7f2e98e37516bef5b63ba3f776b. Root adopts all136 actual PASS cases under manifestb50eabaa on7268/590, including both authentic donor branches, required12 metadata positives, exact44 OLD compatibility cases, publication lifecycles and healthy Q1405 proof sets. This is bounded FIXED evidence and does not itself establish LOCAL or completion.

Different sensitivity source pass1 reports0/0/0, SHA9c7762d02ae6e2cd54e2a61262fbc864690cc7463f645c55939fdffb10ad7436. Affected rebase pass2 also reports0/0/0, SHA8d561b4dabc50d6c26444bc92e3f36c0df3432df6380bcc33c1ba64a82bce930. Root adopts the exact five proposals under successor manifest381d8493, all based on the qualified7268/590 pair with the direction witness preserved. Separate Root execution grants must bind each exact mutation, actual compiled artifact and completed positive catalogue, then classify the specific reached assertion. Compiler, setup, unrelated assertion or aggregate101 alone is no kill. Authenticate full exact restoration before any next mutation, then obtain restored healthy evidence.

The five current HLD impact files are independently reviewed clean at4f0868277033722daaf4e2f182d77a8589aaca6816b451922c3f03703e07d959. They describe current intent and retain full pending feature/final gates. Scoped verification, actual independent working microscope and normal preparation/integration remain required.


## Q-S961-INT-1411, F-X406 partial-note test must remove its single-element loop

Actual scoped all-features Clippy fails with clippy::single_element_loop at comparison.rs:65057 for for accept in [note == 1]. Formatting passes and all product source remains unchanged. Root adopts replacing only that redundant loop with the same lexical block and a local accept = note == 1 binding. Preserve all four existing partial-note cases, labels, selections, literal Results, graphs and lifecycle assertions. Add no lint suppression or new test. Complete the active independent working review before remediation, then rerun affected formatting, strict Clippy and actual work-body qualification. Prior136 and five-mutation/restored64 evidence retain exact source applicability. The existing S96.1 F-X406 story owns this scoped gate finding.


## Actual local acceptance and pending final sprint checkpoint

The genuine donor LOCAL and controlled implementation evidence passed on the actual F406 worker. Full136 cases under manifestb50eabaa are independently clean at9bc78f49. Five compiled semantic sensitivities and exact restoration, followed by fresh healthy64, are independently clean at41fa65ad. Q1411 then changes only an equivalent test loop form, with complete inverse, unchanged release production and unchanged other five test bodies. Currentaf4e8e3f/590b5635 passes actual format and strict all-target/all-feature Clippy under scope19749d7c and fresh affected64 under runtimec1646fa8. Working microscope pass2 cfd019b5 reports0 defects,0 smells and0 nitpicks, carrying the complete prior aspect review forward. All five listed HLD impact files are current and independently clean at4f086827.

F404 source68431352 and F391 source095db14f are actual ancestors of claimed Base109fa850, and both shared provider rows are done. Root verified these ancestor checks again before preparation. Local implementation is ready for the normal sprint-final-acceptance handoff and batch integration. Formal provider completion still requires recording the actual integrated source and the normal prefix checkpoint. No F392 diagnostic is granted here.

Keep this plan approved. Every named requirement in Hash harness and final acceptance remains pending at the final integrated union, including both Word families and F391/F392 original donor/producer debt, SDK, installed consumers/typing/CLI/WASM/package, immutable49 hashes and deterministic rendering, Source/composition/resource riders, F286 final campaigns, SemVer, F321 and the single hosted CI gate. Do not append delivery ledgers or claim final acceptance at this local checkpoint.


## Q-S961-INT-1412, F-X406 handoff gate fields need exact terminal statuses

The first uncommitted prepare handoff is refused because Test gate and Final checks contain their status words before additional prose rather than the validator's exact terminal status. Root preserves that rejected draft and adopts formatting each named field with its required final comma-pass or comma-pending suffix. Preserve the actual named evidence, source Head and final debt. Revalidate before committing or consuming the handoff. No product source, implementation gate, formal status or phase changes. The existing S96.1 F-X406 story owns this preparation metadata finding.


## Q-S961-INT-1413, F-X406 staged handoff consumption must remain non-forced

Normal git rm refuses a newly staged handoff because it has no committed canonical counterpart. Root preserves the exact durable consumed copy, then adopts normal index-only git rm --cached followed by unlinking only the byte-identical working file. The resulting integration stages only the two reviewed Rust files. No forced Git, history rewrite or custody deletion is used. Record this preparation handling correction with the actual5551f541 integration, preserving the source Head and all final debt. No product source or gate behavior changes. The existing S96.1 F-X406 story owns this integration metadata finding.


## Root approval of actual dependency-prefix completion

Root explicitly approves the workflow local provider-prefix completion for F406 after exact integration5551f541. The genuine eight-element Native donor LOCAL, controlled136, five meaningful compiled mutations with exact restoration, current affected64, strict scoped checks and clean working microscope2 have actually passed and are independently disposed. Integration preserves all355 crate and30 configuration inputs from the reviewed worker. The mandatory reviewed-status policy run passes256 tests with2 skipped.

Record F406 completed in the existing run state and done in the two shared dependency tables to permit the F392 edge. This is provider implementation completion only. Keep the plan approved, all named final riders pending, delivery ledgers untouched and the worker branch retained. Run the mandatory policy suite after this actual status change before the checkpoint is accepted. F392 still needs its own separately approved diagnostic/protocol and normal design/claim lifecycle. No final Word/schema/installed/resource/hash/SemVer/release acceptance is granted here.


## Q-S961-INT-1414, F-X406 provider status must reconcile the shared dependency tables

The run-state mark-feature command records completed but does not change the two shared status tables. Root found both F406 rows still in-progress before granting any dependent action. Root adopts setting only those rows done, clearing the current sprint owner and regenerating the existing backlog summary from all actual milestone rows. Preserve the approved plan, final debt and untouched delivery ledgers. Recheck live capability ownership and run the mandatory policy suite against the actual done-table metadata before accepting the prefix checkpoint. The prior two policy runs retain only their exact run-state and table applicability. The existing S96.1 F-X406 story owns this reconciliation finding.


## Accepted local provider-prefix checkpoint

Root accepts the actual5551f541 source integration and reconciled done-table checkpoint after mandatory policy3 exits0 with256 tests and2 skipped on2026-11-29 at13:56:22 UTC. The earlier policy runs retain their exact applicability. Source and final rider debt remain as recorded above. The plan stays approved and delivery ledgers remain untouched. F392 may now receive its separate diagnostic data and protocol assessment, with no full design or runtime approval implied. Retain work/f-x406-codex through final sprint review.
