# F-X407, Prevent template publication from orphaning retained comment roots

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression

Sole draft under `/design F-X407 --draft` and Q-S961-INT-1617. Registration and the INT recommendation authorize this design, not approval, implementation, runtime or a provider checkpoint. Independent complete contract review is required. No second plan or tracker is created.

## Problem

The actual F381 OLD Native2 packet `.claude/scratch/F-X381-old-native-execution2-20261130/EXECUTION-MANIFEST.json`, SHA256 af63daa9792becbce9f78dd415829d2ec882977bec39bced1a303f21a2d509b8, preserves public template success followed by live and reopened orphan-root errors. T-LEGACY-0 primary and six ordinary template counterparts reach `comment 0 is an orphan root with no source range or reference`. Those are ordinary ownership failures, not modern companion omission. Both S-SOME cells fail an earlier publication premise and supply no ownership result. The different actual evidence review records these limits.

The frozen F381 bank retains original definitions/modern rows0/1/2 and parent-linked header reply1 to root0, while fresh copied roots/replies allocate3/4, then5/6. Removing only definition0 breaks the retained parent. Removing its whole thread deletes retained user content. Adding or moving an anchor changes source meaning. The proper boundary must prove the affected retained graph after the entire template transaction, or refuse without committing.

`crates/rdocx/src/template.rs:3282` prepares/reopens the complete production candidate and then commits without this proof. The existing real Source/Bytes helper does the same at6309. Intermediate copied definitions can legitimately have no published anchors until their fragment is installed, so validation at `template_import_repeated_blocks` would reject temporary state and is not the final transaction boundary.

## Spec reference

- `docs/hld/14-development-backlog.md:17348`, F-X407. Size M, Depends on F-X378, test gate regression, verbatim. Prove affected retained ownership or atomic refusal, without GC, synthetic anchors or blanket legacy validation.
- `docs/hld/03-architecture.md`, Facade conventions at2639 and whole-story comment lifetime at3355-3382. Physical relationship owners, retained thread parentage, affected destructive edits and atomic publication.
- `docs/hld/04-opc-and-packaging.md`, The package and retained comments/current Source publication. Preserve qualified raw entries, relations, content types, opaque XML and actual writer/reader error boundaries.
- `docs/hld/10-bindings-spec.md:5550-5584`, actual General versus Source/Bytes template caller policy, first-copy/callback and unchanged signatures.
- `docs/hld/12-testing-strategy.md:1748-1770` template regressions and Whole-story comment ownership and glossary transfer at5331. Exact old/fixed graph, source custody, atomic refusal and installed consumer qualification.
- `.claude/plans/F-X381-design.md`, A5 and original T/S rows. Their success expectations require explicit INT reconciliation with this new retained-root refusal boundary before they can qualify.

## Dependency readiness and pins

F378 is actually done in BACKLOG/CURRENT, with integration0b79dc04480bf7919bfd0290cc531d7f16d4796a and its genuine dependency-prefix checkpoint. It is the only registered formal dependency. F381 is an active consumer, not a completed provider or an invented formal edge. Its modern transport can progress independently, but its affected template rows cannot silently retain incompatible successful-publication expectations.

Design reads current Root sprint/s96.1 with registration metadata dirty and preserves it. Primary source pins:

| File | SHA256 |
|---|---|
| crates/rdocx/src/template.rs | 834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6 |
| crates/rdocx/src/document.rs | a166573a7d84cc941e104134be06debcff119e40824405c992c676090c5fe9c3 |
| crates/rdocx/src/comments.rs | 2964e89d59de0642d25223ea7e176ec5baef3ef9a9ae8e8d92fc7dcbe87d0c9e |
| crates/rdocx-py/src/document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |
| F381 approved sole plan | 1673edf5d236e1068c853a914bec22f5cab54d7f5dc516ad12bbd385c95d32c4 |

Reauthenticate actual claim Base and any concurrent F381 template changes before source work. No F407 worker or target is created by drafting.

## Source facts and chosen policy

`render_template(&mut self, &Value) -> Result<usize>`, `render_template_versioned(&mut self, &Value, u32) -> Result<usize>` and the existing native formatter method all call render_grammar. Version validation at document.rs55773 remains before rendering. render_grammar2704 owns one operation, lineage and staging candidate. Structural replay, note/story allocations, copied story replay, formatter scalar work and unnamed-story removal complete before final prepare/reopen. No-change return at3276 publishes nothing.

`commit_template` at document.rs57087 invalidates layout then installs a candidate. It is infallible and used as a publication primitive. Do not make every commit or ordinary save globally validate comments. `prepare_and_reopen_staged`33407 is a general package helper shared by many operations and likewise must not acquire a blanket new policy.

The explicit public `validate_comment_ownership` at comments.rs4486 is strict across main/glossary relationships, clones/flushes and refuses every orphan. It is a test oracle and explicit validator, not the proposed render-time global gate. `reconcile_comment_removal`4512 can delete complete threads. Reusing it would authorize GC, which this story rejects.

The private `comment_owned_graph_at`4277 already builds qualified definitions, companion links and parent topology. `comment_source_inventory_at`4072 resolves the actual physical main/glossary owner and related parts. Their lexical and relationship parsers are the primary mechanisms. This design reuses and narrowly extends those concrete mechanisms, without another XML grammar, source-origin inference or use of modern output to learn expectations.

## Approach

### One final transaction owner with two real callers

Add the substantive private method in existing document.rs:

`pub(crate) fn prepare_template_publication(self, before: &Document) -> Result<Document>`.

It first performs exactly the old `prepare_and_reopen_staged()` call. Only its successful returned candidate is passed to the read-only affected proof. Return that identical candidate on proof success, or the new owning error on proof failure. The original receiver is not mutated. The method owns package preparation plus proof, rather than merely forwarding. Its two actual callers are production render_grammar and `f378_publish_repeated_selected_story_fixture`. Both retain `drop(evaluation)` and the existing commit order after successful finalization. The provisional F382 import-only helper6007 does not commit and must not validate intermediate state.

Add the actual proof method in existing comments.rs:

`pub(crate) fn validate_template_comment_publication(&self, before: &Document) -> Result<()>`.

Here self is the fully prepared/reopened final candidate. This method is read-only and never removes definitions, companion rows, relationships or markers. It must not call the public whole-document validator or deletion reconciler. The method returns no synthetic replacement document or granted Source. These are proposed private signatures, not claimed existing APIs.

### Concrete affected-set construction

1. After the old candidate prepare/reopen succeeds, obtain an unpublished staging view of before using the existing clone/flush path. This is necessary because a public receiver can hold unsaved typed comment/story changes. Flush that isolated source view with its normal owning Result and limits, once. Do not serialize the live receiver or admit candidate output as the original source. Keep the final candidate's already prepared package unchanged.
2. Resolve main and actual glossary comment owners separately, retaining their physical relationship scopes. Enumerate each side's real related story targets once, deduplicating equal normalized physical targets before counting. Equal numeric IDs in different owners never join. Use the existing qualified marker scanner and actual package parts, including main, H/F, notes, comments, glossary-local sources and opaque carriers already admitted by that scanner. No filename/rId guess or model-only run census.
3. Compare per-owner, per-id `[start,end,reference]` counts. An owner with no decreased component returns without definition/companion topology validation. A demonstrably undefined decreased marker retains its existing legacy lifecycle. For a defined decrease, collect that ID's actual original root, required ancestors and retained descendants through qualified commentsExtended parent identities. Build a reverse adjacency once rather than repeatedly scanning all unrelated siblings for each descendant. Include any corresponding final candidate members and their referenced parents. No thread identity comes from text, ordinal, byte equality or newly assigned copy IDs.
4. Resolve and prove only that affected ownership component. Select raw definition/companion entries before applying linkage/cycle/duplicate predicates. Reuse existing comment_part_entries, qualified namespace/attribute parsing and physical relation resolution. Strict existing callers retain their complete old domain. In particular unrelated orphan roots, unrelated missing/unknown companion linkage and unrelated producer payload are not reasons to reject an unchanged component. Malformed physical syntax that prevents proving an affected entry remains an explicit unavailable proof and atomic refusal, not all-foreign admission.
5. For each retained affected definition, require unique qualified identity, unambiguous last-paragraph/parent linkage and acyclic ancestry. For each affected root, final marker counts must be individually at most one, starts equal ends, and the vector must not be `[0,0,0]`. A reference-only point `[0,0,1]` is allowed under the existing ownership rule. Every final marker must have its actual owned definition. A retained reply may be unanchored, but its complete parent chain must reach a nonorphan root. New copies do not supply an anchor to an old root with a different id. In particular root0 cannot borrow copied root3's range.
6. F407 performs no graph edits at all. Preserve every retained definition, original parent1->0, opaque companion payload, relation, content type and producer-root context as produced by the old successful transaction. Do not delete root0 or its replies, redirect parent1, add an anchor, retain removed template text, or report successful rendering with an orphan. If that graph cannot remain valid under the selected operation, refuse before publication.

### Reuse without global legacy widening

Extend the existing private graph/definition reader with an explicit optional affected-id set, used as Some only by this proof and None by all existing strict callers. One substantive parser remains. The exact private migration covers comment_owned_graph_at calls at3440,3931,4180,4267,4463 and its definition4277, plus definition reader4121 and its existing callers3930/4288/4550. None retains their exact old statement/error semantics. The Some branch filters before unrelated definition-ID, linkage and cycle validation, while still requiring all physical rows needed for the selected component. Reuse CommentOwnership and existing raw-entry storage. No new public API, type parameter, trait, module, file, generic validator framework or serializer is authorized.

The source marker scan may visit an owning physical part to find selected IDs. That is not a promise of sublinear parsing. Unknown shared physical syntax that genuinely prevents the selected proof refuses. It must not masquerade as validation of every unrelated legacy logical owner. Add an independent valid affected edit beside an unrelated orphan/unsupported companion logical row to enforce this boundary.

### Error and atomicity law

All old parse, evaluation, numbering, import allocation, callback, writer, package-preparation and staged-reopen Results complete in their original order before this new final proof. An existing error wins and the proof is not run. Callback calls and externally visible callback side effects already reached are not rolled back, but receiver/package/held native state is. Never move the proof ahead of a temporary intermediate state or callback merely to produce a tidier error.

For a proved new orphan use deterministic `Error::Other("invalid template: template publication would orphan retained comment root {id}")`. Physical main owner precedes glossary, then source definition order supplies the first new failing component. Other unprovable affected topology uses `invalid template: template retained comment ownership cannot be proved` with an id/owner category but no private payload. Existing parser/reader errors retain their payload when reached. The unchanged Python template mapper18988 maps the new template-prefixed errors to ValueError. It continues mapping old native failures through the existing classes.

The error leaves complete receiver model Arcs, package bytes, ordered relationships/content types, identifiers, comments/extended owner Arcs, live handles, layout/cache state and source document unchanged. Temporary candidate allocations do not publish. Successful commit keeps the existing invalidation/handle policy and exact count, first-copy naming and callback occurrence/location semantics.

### Source and actual work

The proof consumes package/marker/metadata facts, not Field or Template Source authority. Keep the same TemplateEvaluation operation and lineage through old preparation. Source and Bytes receive the same final graph verdict, but Bytes gains no Source, quota, producer registry or read allowance. No new XML-byte cap, budget reset, fabricated zero-work or quota derived from observation.

Record real proof invocations, physical-part byte visits, marker/definition/companion records, lookups, parent/edge visits, affected nodes, staging Arc copies, copied strings/ranges, actual Vec capacities and simultaneously retained original/candidate proof buffers. BTreeMap/HashSet expose logical entries/usable capacity only, with unknown allocator overhead disclosed. All failed-attempt work survives. Checked size arithmetic precedes ordinary reservations. The old unbounded read-only package path remains unbounded rather than inventing a Source limit. Existing bounded writer/reader work remains in its original operation domain.

Use the existing document StagingWork observation owner10060 with a distinctly named private template-comment subsection and cfg(test) private read/reset accessor. Preserve public take_staging_work's six-value protocol, its old meanings and all existing tuples. The two finalizer callers and focused work control are actual consumers. Do not reuse serialized_children or Source fields for graph visits. No second TLS, public observer or new production hook is needed. Capture no-commit/no-change versus changed-but-unaffected versus affected success/refusal, and distinguish fixed setup from measured operation. Counters are deterministic regression evidence, not RSS or final performance qualification.

## Consumer map

| Surface | Real entry and transaction | Required observation |
|---|---|---|
| Legacy Native | document.rs55768 render_template -> render_grammar(false,None) |0/1/2 copies, conditional removal, exact count or final atomic refusal |
| Grammar1 Native | render_template_versioned -> version check -> render_grammar(true,None) | Same graph law, exact old version/missing-data errors |
| Formatter Native | render_template_with_formatter -> render_grammar(true,Some(callback)) | Exact original callback location/occurrence/order before success/refusal, callback Err first |
| Actual Some | Existing f378 helper source_branch=true through genuine operation/source selection and finalizer | Observe actual Source and import before final graph result, no forced source |
| Actual Bytes | Same helper false, genuine Bytes argument | Same graph law without Source credit |
| Python | public Document.render_template(data, grammar_version=None or1), PyO3 document.rs13819 | Dict conversion, two installed calls per required scenario, ValueError and held handle atomicity |
| General import/rich merge | Existing direct import/merge transactions | No F407 finalizer call, preserve old behavior and F381 independent modern graph gate |
| Other edits/save/validators | Existing reconcile_comment_removal and public validate_comment_ownership | No new global validation or GC policy, existing strict explicit calls unchanged |
| CLI/WASM | No template-render callable found in current exposed surfaces | No new endpoint, preserve read/save behavior, final package/WASM riders remain |

Nested loop/if, table-row/block content and copied H/F/note programs all converge on the one production finalizer. No per-import rejection is added. No Python formatter API is invented.

## Behavior contracts and evidence

| State | Exact policy | Source/policy basis | Discriminator |
|---|---|---|---|
| Root0 loses all anchors while reply1 stays parented to0 | Refuse, keep original receiver entirely | Existing root/parent law comments.rs4486 and INT Q1617 | Original Q1603 bank |
| Anchor survives in an actual preexisting selected-owner story | Success if final component remains valid | Existing physical inventory4072 | Genuine header-only root anchor, no extra padding added after failure |
| Last root reference remains, range removed as part of user template | Permit coherent point `[0,0,1]` | Existing validator4494 | Fixed point and partial/unmatched negative |
| Existing unrelated orphan or unknown companion row | No new whole-document validation when its marker topology is unaffected | HLD03 Facade conventions | Healthy affected edit plus independent unrelated legacy owner |
| Missing/ambiguous affected graph | Atomic refusal, no optional success | INT adopted prove-or-refuse choice | Duplicated selected definition, dangling parent, foreign lookalike |
| Template Err before finalization | Exact old error, new proof0 | Existing staged render order | Callback, old mandatory relation and final reopen failures |
| No changed output | Existing return, no new proof/commit | template.rs3276 | Empty data/scalar miss |

No numerical unit conversion is introduced. Comment i32 IDs and qualified8hex paragraph identities retain current parser/allocator rules and case policy. Scope identity is physical owner plus ID, never a global integer. This is a deliberate behavioral correction, separately labelled in the normal implementation commit. It does not alter first-copy allocation.

## Acceptance criteria

| ID | Input/setup | Expected observation | Consumers | Local evidence | Final/debt |
|---|---|---|---|---|---|
| A1 | Frozen F381 Q1603 original bank with root0/reply1 and0/1/2 copies | Old public Ok/orphan preserved, fixed exact template refusal, original rows0/1/2 and parent unchanged | Legacy/versioned/formatter | f407_template_retained_comment_graph_transaction | No modern omission credit from old error |
| A2 | Genuine valid positive root retained in actual existing story or reference-only point | Exact source/final graph, counts, old user bytes, save/reopen ownership valid | All three Native methods | Same aggregate positives | Schema/Word pending |
| A3 | Actual Some and Bytes selected copy removes old root anchors | After genuine importer, final refusal or proven valid component, no Source invention | Existing f378 helper | f407_template_source_bytes_final_comment_ownership | S-SOME admission premise separately due |
| A4 | Earlier callback, source, relation, parse and staged reopen failures plus new invalid graph | Exact reached old error and complete receiver/held state unchanged | Native and applicable Python | Error competitors in same aggregate | No synthetic setup RED |
| A5 | Unrelated legacy orphan, malformed logical companion, equal IDs in main/glossary, aliases/foreign ids | Only affected physical component governs, unselected bytes/payload preserved | Shared proof and public render | f407_template_comment_scope_and_work | Qualified schema contexts, no text identity |
| A6 | Temporary copy definitions lack anchors before real final insertion | Valid transaction succeeds, no early guard | Repeat/table/nested/copied H/F and notes | Positive lifecycle pair | Whole old template regressions |
| A7 | Fixed input through Python legacy and grammar1 | Same graph/refusal class, installed artifact proof, held state and receiver untouched on refusal | Public installed binding | test_template_retained_comment_publication | No Native-for-installed substitution |
| A8 |0/1/many affected nodes, large unrelated payload, failed prefix | Actual deterministic visits/copies/capacities and old six-slot protocol, no new Source credit | Two finalizer callers | f407_template_comment_scope_and_work | Existing RSS/Source final gates unchanged |
| A9 | Three plausible omissions: skip proof, test-helper-only proof, all-legacy validation or GC alternative | Compiled real semantic assertion failures with exact restoration and healthy rerun | Shared final boundary | Named sensitivities after fixed GREEN | Compile/setup failure is not a kill |
| A10 | F381 A5 T/S clauses and fixtures | INT adopts explicit original-bank refusal versus genuine positive counterpart before F381 qualification | F381 coordination | Source-bound contract crosswalk below | No retrospective rewrite of1673/OLD51 |

## F381 A5 T/S reconciliation required before approval

Preserve original28/51 bank, Source3, af63 actual results and the1673 plan unchanged as historical evidence. F407 does not change those frozen fixtures in place. Its own tests reconstruct the same ordinary baseline and compare old successful-invalid output with the fixed refusal.

INT must amend the sole F381 active contract separately: any unchanged T-LEGACY-0/1/2, T-GRAMMAR1 or T-FORMATTER candidate whose retained root0 loses all anchors must now expect the deterministic final refusal and full state preservation. Original definitions and original modern prefix rows0/1/2 cannot be deleted to keep a prior expected success. Source-derived new copies3/4 and5/6 remain allocation-prefix observations, not permission to commit an invalid graph. No modern full-graph GREEN follows from a refusal.

The genuine positive A5 counterpart must derive from an independently authored valid source topology in which the affected root keeps a real source anchor under the operation, with no synthetic extra anchor inserted to rescue the failing bank. Retain first-copy names, exact expected ID maps, repeated-copy graph, callbacks and reopened payload. It may use the existing header as the intended root anchor at initial authoring, with reply ownership and complete source shape fixed before any output. Refusal and positive input identities must stay separate.

S-SOME has an existing earlier publication-observer failure in OLD51 and must first qualify its actual Some premise, independently of F407. S-NONE already reaches the ordinary orphan. Neither may borrow the other Source mode. Once admitted, both must use the same final affected proof and either demonstrate coherent successful closure or exact atomic refusal. This is a consumer-contract change requiring INT adoption and different review, not an author waiver or a new F407 formal dependency on F381.

## Test matrix

| Case | Combined axes | Expected decider | Wrong mechanism rejected |
|---|---|---|---|
| C1 | Original Q1603 template0/1/2 and grammar/formatter | Exact orphan refusal after all old work | Deleting only root0, thread GC, accepting invalid graph |
| C2 | Source/Bytes selected copy with retained header reply | Actual old-to-new maps plus same final verdict | Hook-only fix or Source privilege |
| C3 | Valid source root anchor survives in header, point-only root, zero removals | Success, exact graph/count and reopened validation | Blanket refusal/validation of all comments |
| C4 | Partial start/end pair, duplicate selected definition, dangling parent, foreign same-local id | Deterministic scoped refusal, receiver untouched | All-foreign pass or optional missing proof |
| C5 | Same numeric id in main/glossary and unrelated legacy orphan | Correct physical owner and unrelated bytes retained | Global ID join or global legacy gate |
| C6 | Nested conditional, table row, copied H/F/note, provisional unanchored copies | Wait for final transaction, valid result succeeds | Per-import or intermediate validation |
| C7 | Callback Err and final reopen Err compete with orphan | Existing exact error first | Early proof hides older mandatory Result |
| C8 | Extra unrelated payload, repeat/failure, scalar miss | Actual work and zero no-change proof | Fake counters, quota reset or repeated whole-record copies |

Use bounded cases, not every Cartesian product. Lower raw grammar, comment mutation APIs and rich import keep their own existing controls. This story does not broaden unsupported placements or modern transport.

## Rejected alternatives

- Global validate_comment_ownership at every save or commit adds a new gate for unrelated legacy owners and misses caller-specific transaction intent.
- Existing reconcile_comment_removal can delete root0 and descendants, which violates the adopted preservation-only proof/refusal policy.
- Per-import validation rejects temporary copied definitions before their real anchors publish.
- Deleting only root0, redirecting reply1, retaining deleted template text or synthesizing an anchor changes user content or leaves invalid linkage.
- Fixing only the cfg(test) Source/Bytes helper leaves production render_grammar unsafe.

## Test plan

| Timing | Category | Exact proposed carrier | Asserts |
|---|---|---|---|
| LOCAL OLD/FIXED | regression | Existing document.rs tests, f407_template_retained_comment_graph_transaction and f407_template_source_bytes_final_comment_ownership | Real old public success then orphan, fixed refused/healthy positives and every stage/state |
| LOCAL scope/work | regression | Existing comments.rs tests, f407_template_comment_scope_and_work | Actual selected topology, same-owner/foreign/legacy isolation, resource work and old protocol |
| LOCAL installed | regression | Existing test_core.py, test_template_retained_comment_publication | Fixed same-input legacy/grammar1 public call, receiver/held/refusal/save-reopen under exact installed wheel provenance |
| LOCAL sensitivity | regression | Same existing artifacts and unchanged assertions | Omit final proof, helper-only route, whole-document validator substitution, GC substitute. Actual admitted assertion failure, restored source and healthy body |
| Scoped | workflow | /verify --scoped F-X407 and independent /microscope F-X407 --working | HLD, source/config, fmt/strict affected lint, original template/comment regressions, normal prepare/integrate |
| Final sprint union | qualification | Full existing comment/F316/F318/F319/F378/F381 suites, Word/schema, installed supported versions/typing/WASM, resource/Source/hash49/seven samples/CI/SemVer/F286 | All original gates once over integrated result, no final credit from local proof |

Backlog test gate is regression. Proposed names are not existing callable tests and must be authored in existing carriers before execution. No new tests file or binary. Freeze literal physical graphs, exact error/stage expectations and per-case pass/fail/unvisited records before OLD, then one source-bound compiler/artifact/catalogue/body batch under an actual lane grant. Do not replay F381 whole51 merely to observe the same unmodified frontier. Reuse its historical OLD only for exact applicable premises and qualify F407's fresh tests. Installed LOCAL is mandatory before a completed provider-prefix claim, not deferred as an oracle-only gate.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/14-development-backlog.md

Update only owned current-intent sections after implementation and independent review, retaining other stories' intent. No changelog, AS_BUILT or tracker edits from a worker. This design changes none of them.

## Risk routing

Matched rows: shared semantic behavior and cached facts require the complete consumer map, held/fresh/live/reopened graph observations and actual Source/Bytes distinction. Grammar/empty/compatibility requires0/1/2, nested/table/callback and unrelated legacy controls. Parser/serializer and XML relocation require HLD04/06 reading, qualified scope and unknown-byte/sequence preservation, final schema/Word proof. Existing public Rust/PyO3 semantics change by new atomic refusal, so HLD10, three-host SemVer/package dry-run/size and WASM checks are final-union riders, with standard binding test exclusions. Resource/optimization requires deterministic actual work and final existing resource thresholds. Completion metadata requires policy only when INT actually changes state. No new public signature, external oracle design, module/trait/dependency/font/default-feature change.

Internal success/refusal agreement is not Word or python-docx parity. Any external comparison must pin its actual producer/version under differential-testing guidance. Unavailable Word/schema evidence stays pending.

## Hash harness

Expected all49 baselines and seven samples unchanged. New refusal of an otherwise successful invalid template is an intentional separately labelled F-X407 behavior commit. Do not re-record baselines, fold this into another story or disguise it as cleanup. An unexplained delta blocks completion.

## Implementation checklist

- [ ] Independently review full draft, settle Q1617 and source/caller proof before approval.
- [ ] INT reconciles the active F381 A5 T/S contract without rewriting historical1673/OLD51.
- [ ] Reauthenticate actual F378 completion/Base/source and obtain normal claim/start/source grants.
- [ ] Author/freeze complete OLD literal graph/error/atomicity bank in existing carriers and qualify actual first frontiers.
- [ ] Implement the shared finalizer and scoped graph branch, migrating old private callers with None exactly.
- [ ] Prove no-change/unrelated-owner/old-error behavior and actual new work without Source or quota changes.
- [ ] Qualify fixed, meaningful sensitivities, focused installed LOCAL, HLD, strict/scoped and different full working review.
- [ ] Normal labelled commit/prepare/integrate with actual source Head and explicit final debt, INT owns state and policy.
- [ ] Retain schema/Word, hash49, full resource/installed/CI/SemVer/sprint-final gates until actually performed.

## Open questions

| ID | Scope and recommendation | State |
|---|---|---|
| Q-S961-INT-1617 | Adopt final candidate affected-component proof or atomic refusal, preserving parent-linked replies and unrelated legacy owners. The proposed helper/signature/filter/receipt boundary above is the concrete recommendation. | INT adopted the policy direction. This full draft mechanism, exact selective reader migration and error/LOCAL crosswalk still require different independent contract review before approval. |
| Q-S961-INT-1617, factual readiness | Prove at source preflight that optional selected-id filtering occurs before unrelated logical graph validation in both raw-definition and companion readers, with all old None callers byte/behavior preserved. The original-only source staging flush is new read-only proof work after old candidate reopen, not an existing free operand. | Not implemented. If existing parser seams cannot preserve unrelated imported logical states, report the exact missing private operand and revise this sole draft. No fabricated provider availability. |
| Q-S961-INT-1617, consumer adoption | INT must explicitly adopt F381 original-bank refusal and independently authored coherent positive counterparts, plus separately settle S-SOME's actual publication premise. | Pending, no dependent approval/status change authored here. |

The source-grounded decision is explicit, while its new callable implementation and tests remain prospective. A draft cannot be started. No user confirmation is requested in draft mode, and no code/runtime/source lease or independent approval follows from this author END.
