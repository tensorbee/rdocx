# F-X407, Prevent template publication from orphaning retained comment roots

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression

Sole draft under `/design F-X407 --draft` and Q-S961-INT-1617. Registration and the INT recommendation authorize this design, not approval, implementation, runtime or a provider checkpoint. Independent contract passes2 and3 are clean. No second plan or tracker is created.

## Problem

The actual F381 OLD Native2 packet `.claude/scratch/F-X381-old-native-execution2-20261130/EXECUTION-MANIFEST.json`, SHA256 af63daa9792becbce9f78dd415829d2ec882977bec39bced1a303f21a2d509b8, preserves public template success followed by live and reopened orphan-root errors. T-LEGACY-0 primary and six ordinary template counterparts reach `comment 0 is an orphan root with no source range or reference`. Those are ordinary ownership failures, not modern companion omission. Both S-SOME cells construct genuine Source and assert imported.source Some before failing an unnecessary late-only publication counter. They supply no downstream ownership result. Q1615 corrects that premise to the actual nonempty selected Header roster and source_parent Some. The corrected nonvacuous Header and new modern transport have not executed. The different actual evidence review records these limits.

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

Revision2 binds Q1625 and the independent contract pass1 D1 without claiming a pending provider. F381 ProductSource1 is the immutable `.claude/scratch/F-X381-product-source1-20261130/MANIFEST.json`, SHA256 e5192f7993a32f7f10f4c0dd355fc0f279163d65fa801656e780ef047b4f4af0. Its comments.rs.after is103a1d20e0df21c3830788e8670f1ec21b7c2793ecae76de4485c16e7906e30f. The selected consumer at1374 and graph signature4527 are actual frozen implementation, not integrated Root availability. Q1620's alias correction is being authored separately. No unsealed successor source is adopted here.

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

Use one shared private logical projection, retaining F381's actual selected operand rather than redefining Some as a final-publication role. The common proposed signatures in existing comments.rs are:

```rust
fn comment_owned_graph_at(
    &self,
    owner: &str,
    parsed: Option<&CT_Comments>,
    companion_overrides: Option<&BTreeMap<String, Vec<u8>>>,
    selected: Option<&HashSet<i32>>,
) -> Result<CommentOwnership>
fn comment_definition_entries_at(
    &self,
    owner: &str,
    selected: Option<&HashSet<i32>>,
) -> Result<Option<(String, Vec<CommentPartEntry>)>>
```

`owner` is the actual main or glossary relationship owner in self's package. `parsed` remains the corresponding actual typed comments view, and overrides remain the existing staged companion bytes for that owner. Neither supplies Source authority. None retains full old validation and the graph's actual internal marker inventory in the same old fallible order. Some is only a caller-supplied logical ID projection within that owner, including any ancestors required by that caller. Some returns an empty graph marker map, exactly as F381 Source1 at4535 does. It never asserts that no physical markers exist, grants missing proof, chooses transaction policy or automatically runs F407. Some(empty) is an empty logical request, not None. The definition reader receives the same selection from the graph. Its direct old consumers pass None. Reuse CommentOwnership and CommentPartEntry, no new public API, trait, type parameter, module, file or alternate grammar.

| Concrete caller census | Operand and ownership |
|---|---|
| Integrated Root graph calls3440,3931,4180,4267,4463 and definition4277 | Migrate old graph calls with None. Preserve source import, owned identity, old/next paragraph publication overrides and public ownership validation Results |
| Integrated Root definition reader4121, direct calls3930/4550 and graph call4288 | Direct old calls None, graph forwards its selected operand. Existing strict parsing, duplicates and error order remain unchanged |
| F381 frozen Source1 graph calls3654,4181,4430,4517,4784, signature4527 | These are the same five old None roles after offsets shifted, not five additional policies. Its direct definition calls4180/4871 remain None, graph call4543 forwards selected |
| F381 actual General modern transport1374 | Some of imported.selected_comment_ids after its real ordinary import closure and owner check1360. Logical row/linkage proof only, internal markers suppressed. Its allocation, demand, Source publication and late old-error boundary remain F381-owned |
| F407 original and final component proof | Some of separately computed original/final affected closure IDs, on the corresponding unpublished before view and fully prepared candidate, with parsed/overrides None. Physical marker counts remain in separate before/after inventories owned by F407, never in the suppressed graph markers |

F407 first uses the existing qualified entry/attribute readers to resolve the decreased defined IDs and the physical paragraph-to-definition and companion-parent links needed for their ancestor/retained-descendant closure. This discovery scans physical rows but does not validate every unrelated logical thread. It then passes each side's complete required closure to the common graph. A required parent omitted from the projection is unavailable proof, never an implied root. A genuinely removed complete component has no retained final definition to validate, while a retained descendant requires its original root. This is separate from F381's already selected ordinary import closure and does not change that caller's selection algorithm.

For either Some caller, before accepting selected terminal, parent-paragraph or durable ownership, compare its qualified keys against other physical definition/companion owners. Case-equivalent paragraph keys on a selected and an unselected definition are ambiguous even if only one selected row exists. Reject selected terminal/parent collisions, selected durable collisions and links whose physical ownership cannot be uniquely established. Do not skip the unselected identity census before this comparison. This is the same invariant as Q1620, not permission for a second implementation. An unrelated distinct known owner's row may be skipped before its own duplicate/linkage/cycle checks. A malformed ID/key that prevents deciding whether it aliases the selected closure cannot be asserted unrelated. Preserve actual qualified namespace parsing, opaque bytes and owning physical syntax errors. No blanket validation of every unrelated logical row follows from the identity census.

Required shared controls are strict None old-result/error-order partners, both consumers' case-equivalent selected/unselected terminal and parent overlap negatives, selected durable overlap, and distinct unrelated-owner positives. F407 additionally asserts actual independent before/final marker counts, affected closure and final refusal/success. F381 asserts its actual selected row transport, not those finalizer predicates. Each keeps its own atomicity and measured work, with no Source credit from graph facts.

### Shared source ownership and either integration order

F381 owns its modern selected importer and Q1620 correction. F407 owns the finalizer, external physical count/closure proof and the common definition-reader projection extension it needs. Before implementation, pin the actually available predecessor, census every graph/definition call and reconcile the exact shared comments.rs hunks with the other owner. The frozen e519 snapshot establishes the overlapping contract, not an available dependency or an approved implementation of its five recorded defects.

If F381 integrates first, F407 keeps its four-argument graph and Q1620 alias rejection, extends the existing definition reader with the same selected operand, and adds its second Some caller with external counts. If F407 integrates first, it introduces that exact common contract on the integrated Root None callers and its own Some proof. F381 later rebases its pending private graph/definition hunks onto that implementation, retains its own Some transport call and tests both projections. Neither may overwrite the other's selection semantics, duplicate the parser, remove the alias guard or assume a pending helper is callable. If concurrent implementations exist, one integrator composes the shared hunks with both owners paused, then qualifies the actual composed source before dependent acceptance. No new formal edge or cycle is inferred.

Readiness requires the actual integrated or explicitly composed callable image, the complete resulting caller census, strict None preservation, both Some alias/isolation controls and F407's final physical-count proof. Different source/working assessment and source-bound LOCAL remain mandatory. A clean draft contract does not establish those runtime facts. F381 A5 success/refusal adoption remains separately pending as specified below.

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
| A2 | Purpose-built conditional deletes both range markers while its genuine preauthored outside reference survives, with Header reply parentage retained | Exact source/final graph, counts, old user bytes, save/reopen ownership valid | All three Native methods | Same aggregate positives | Schema/Word pending |
| A3 | Actual Some and Bytes selected copy removes old root anchors | After genuine importer, final refusal or proven valid component, no Source invention | Existing f378 helper | f407_template_source_bytes_final_comment_ownership | Corrected Header roster and new modern runtime separately due |
| A4 | Earlier callback, source, relation, parse and staged reopen failures plus new invalid graph | Exact reached old error and complete receiver/held state unchanged | Native and applicable Python | Error competitors in same aggregate | No synthetic setup RED |
| A5 | Unrelated legacy orphan, malformed logical companion, equal IDs in main/glossary, aliases/foreign ids | Only affected physical component governs, unselected bytes/payload preserved | Shared proof and public render | f407_template_comment_scope_and_work | Qualified schema contexts, no text identity |
| A6 | Temporary copy definitions lack anchors before real final insertion | Valid transaction succeeds, no early guard | Repeat/table/nested/copied H/F and notes | Positive lifecycle pair | Whole old template regressions |
| A7 | Fixed input through Python legacy and grammar1 | Same graph/refusal class, installed artifact proof, held state and receiver untouched on refusal | Public installed binding | test_template_retained_comment_publication | No Native-for-installed substitution |
| A8 |0/1/many affected nodes, large unrelated payload, failed prefix | Actual deterministic visits/copies/capacities and old six-slot protocol, no new Source credit | Two finalizer callers | f407_template_comment_scope_and_work | Existing RSS/Source final gates unchanged |
| A9 | Three plausible omissions: skip proof, test-helper-only proof, all-legacy validation or GC alternative | Compiled real semantic assertion failures with exact restoration and healthy rerun | Shared final boundary | Named sensitivities after fixed GREEN | Compile/setup failure is not a kill |
| A10 | F381 A5 T/S clauses and fixtures | INT adopts explicit original-bank refusal versus genuine positive counterpart before F381 qualification | F381 coordination | Source-bound contract crosswalk below | No retrospective rewrite of1673/OLD51 |

## F381 A5 T/S draft-reconciled adoption proposal

Preserve original28/51 bank, Source3, af63 actual results and the1673 plan unchanged as historical evidence. F407 does not change those frozen fixtures in place. Its own tests reconstruct the same ordinary baseline and compare old successful-invalid output with the fixed refusal.

Root has adopted this reviewed policy direction and requested the coupled sole-plan crosswalk. The F381 A5/matrix/test-plan/checklist amendment is now a draft-reconciled proposal, pending Root final adoption and different changed-contract review. F381 keeps its approved General mechanism and no new code authority follows. Its unchanged original51 bank is interim qualification only until the fixed consumer bank and real F407 guard exist. For the unchanged inputs, any unchanged T-LEGACY-0/1/2, T-GRAMMAR1 or T-FORMATTER candidate whose retained root0 loses all anchors must now expect the deterministic final refusal and full state preservation. Original definitions and original modern prefix rows0/1/2 cannot be deleted to keep a prior expected success. Source-derived new copies3/4 and5/6 remain allocation-prefix observations, not permission to commit an invalid graph. No modern full-graph GREEN follows from a refusal.

The genuine public affected-success counterpart is a purpose-built conditional-removal source, separate from the Q1603 repeated input. In main body order author an own-paragraph `{% if enabled %}`, one paragraph containing the sole qualified rangeStart0 and rangeEnd0 around ordinary text, an own-paragraph `{% endif %}`, then a surviving paragraph containing the sole qualified commentReference0 outside the conditional. Retain the genuine preauthored Header reply1 parented to0 and its physical markers, relationships and payload, with the same owned comment/modern row identities throughout this positive transaction. Freeze its complete initial graph before rendering. No extra reference is inserted into a failing input. Root0 counts are initially111 and become001 when disabled, or remain111 when enabled. Header reply ancestry remains genuine, not borrowed from a new copied root.

Actual grammar closure is source-backed: template.rs4241-4281 accepts own-paragraph if/endif, parse_block_level4333 constructs If independently of For, and evaluate_program_blocks1443 omits the disabled body's execution. replay_program_blocks1739-1760 retains the actual outside Item. The importer at template.rs2040 is only entered by ExecutedBlock::Repeat1953, not this conditional deletion. The existing public conditional test at5715-5731 covers both legacy and grammar1 APIs. The ordinary graph validator comments.rs4495-4502 accepts001 because starts equal ends, counts do not exceed one and the root vector is nonzero. Thus this affected-success domain needs no split selected triple, new General admission or importer bypass. An unchanged scalar-only control remains separate and cannot substitute for this actual marker decrease.

Prospective positive observations belong in the already named F407 transaction carrier: public render_template, versioned grammar1 and existing formatter, with source-authored optional outside scalar for callback assertions, and same-input installed Python legacy/grammar1. Freeze complete physical111->001/111 vectors, retained parent1->0 and Header owner, modern rows/payload, held/unselected/source state and immediate/reopened ownership before runtime. Those concrete fixtures and executions remain unperformed, so source feasibility is not LOCAL GREEN. No successful destructive public repeated-copy input is promised. The original Q1603 repeated bank requires adopted final atomic refusal. Exact allocation-prefix/first-copy/callback obligations remain for their actual reached repeat prefixes and genuine rich/private copied-graph controls.

The actual F381 repeated-append helper retains original owners and is genuine private current-Source lifecycle evidence only. It is not public render/formatter/Python parity or proof of the new finalizer. The coupled sole-plan amendment remains pending Root final adoption and different changed-contract review. No Source, quota, API or formal dependency change follows from this positive domain.

S-SOME's actual OLD51 Source constructor and imported.source Some assertions passed. The later positive scoped_header_publications assertion was unsupported for the unchanged Header. Q1615 preserves those genuine Source facts and replaces only that late-counter premise with one actual selected Header, physical part/StoryId and source_parent Some. The corrected nonvacuous roster and new modern transport runtime remain due independently of F407. S-NONE already reaches the ordinary orphan. Neither may borrow the other Source mode. Once admitted, both must use the same final affected proof and either demonstrate coherent successful closure or exact atomic refusal. This is a consumer-contract change requiring INT adoption and different review, not an author waiver or a new F407 formal dependency on F381.

## Test matrix

| Case | Combined axes | Expected decider | Wrong mechanism rejected |
|---|---|---|---|
| C1 | Original Q1603 template0/1/2 and grammar/formatter | Exact orphan refusal after all old work | Deleting only root0, thread GC, accepting invalid graph |
| C2 | Source/Bytes selected copy with retained header reply | Actual old-to-new maps plus same final verdict | Hook-only fix or Source privilege |
| C3 | Purpose-built public conditional111->001/111 with retained Header reply, plus zero-removal control | Success, exact graph/count and reopened validation | Blanket refusal/validation of all comments |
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

- [x] Independently review full draft and settle Q1617 through contract passes2 and3, with source/caller contract closure before approval.
- [x] INT reconciles the active F381 A5 T/S contract through Q1634 without rewriting historical1673/OLD51.
- [x] Reauthenticate actual F378 completion/Base/source and obtain normal claim/start/source grants.
- [x] Author/freeze complete OLD literal graph/error/atomicity bank in existing carriers and qualify actual first frontiers.
- [x] Implement the shared finalizer and logical projection contract, preserving all old None roles and F381 Some semantics, alias checks and separate external physical counts.
- [x] Prove no-change/unrelated-owner/old-error behavior and actual new work without Source or quota changes.
- [x] Qualify fixed, meaningful sensitivities, focused installed LOCAL, HLD, strict/scoped and different full working review.
- [ ] Normal labelled commit/prepare/integrate with actual source Head and explicit final debt, INT owns state and policy.
- [ ] Retain schema/Word, hash49, full resource/installed/CI/SemVer/sprint-final gates until actually performed.

## Open questions

| ID | Scope and recommendation | State |
|---|---|---|
| Q-S961-INT-1617 | Adopt final candidate affected-component proof or atomic refusal, preserving parent-linked replies and unrelated legacy owners. The proposed helper/signature/filter/receipt boundary above is the concrete recommendation. | INT adopted the policy direction. This full draft mechanism, exact selective reader migration and error/LOCAL crosswalk still require different independent contract review before approval. |
| Q-S961-INT-1625 | Shared reader signatures, all old None roles and actual F381/F407 Some consumers, selected/unselected alias rejection and both integration orders are specified above. | Revision2 recommendation addresses pass1 D1. Pending different complete affected contract pass2, draft remains unapproved. |
| Q-S961-INT-1617, factual readiness | Prove at source preflight that optional selected-id filtering occurs before unrelated logical graph validation in both raw-definition and companion readers, with all old None callers byte/behavior preserved. The original-only source staging flush is new read-only proof work after old candidate reopen, not an existing free operand. | Not implemented. If existing parser seams cannot preserve unrelated imported logical states, report the exact missing private operand and revise this sole draft. No fabricated provider availability. |
| Q-S961-INT-1617, consumer adoption | Coupled sole-plan amendment is draft-reconciled pending Root final adoption and different changed-contract review. Conditional111->001 public positive feasibility is source-backed above, its exact literals/admission/runtime remain pending. No destructive repeated-public success is promised. Original51 is historical/interim until actual guard/consumer bank qualification. Separately qualify Q1615's corrected Header roster and new modern transport, preserving actual OLD SourceSome success. | Pending, no dependent approval/status change authored here. |

The source-grounded decision is explicit, while its new callable implementation and tests remain prospective. A draft cannot be started. No user confirmation is requested in draft mode, and no code/runtime/source lease or independent approval follows from this author END.


## INT approval, 2026-11-30

Approved under the standing user ruling adopting INT recommendations. Independent contract pass2 closes the shared-reader mechanism and pass3 closes the coupled F381 consumer amendment, each with0defects,0smells and0nitpicks. Q1617, Q1625 and Q1634 are answered and adopted. This approval supersedes the preceding historical pending-review wording. The two actual final publication callers, strict None and separate Some roles, no-change and old-error priority, affected physical ownership, bounded public success/refusal domain, actual work and installed LOCAL requirements form the approved contract. Numeric public additions and new XML placement are inapplicable because neither is introduced.

F378 is actually completed and integrated. F381 remains a running consumer with its current modern mechanism independently reviewed, not a completed or assumed provider. Both real integration orders still require explicit shared-hunk reconciliation and actual callable-source qualification. The F381 owner must acknowledge this revision before affected work. Claim/start, authored fixtures, all actual LOCAL and final acceptance remain unperformed. The factual readiness row above is an implementation preflight obligation, not an unresolved product decision or permission to broaden the parser.


## Q1646 supplied-input test selection adoption

Apply the existing approved F374 Q1488/Q1492 selection contract to this story's eight mandatory Rust-exported-input Python cells. The function carries s961_same_input, registered in the existing rdocx-py pyproject marker list. The current ordinary binding CI selector is not f295_final_growth and not s961_same_input. Update the existing three policy expectations and negative F295 inversion operand together, retaining the same-input exclusion in that negative. These are four existing files including test_core.py, with all earlier markers and test bodies preserved. Explicit source-bound LOCAL and final selection remains mandatory. No skip, extra fixture generator, new module or dependency on pending F374 is introduced. Independent source reassessment and actual policy/selection checks remain required.


## Q1660 existing F378 T/S consumer reconciliation

The existing f378_public_template_row and f378_scoped_row test consumers reach the same two approved final publication callers. For their exact original destructive cases that remove root0's last anchor while retaining its definition and Header reply parentage, F407 owns atomic refusal and complete original receiver/held/package custody. Preserve genuine import, map, Source/Bytes, first-copy and callback prefix observations where actually reached, without inventing access to an uncommitted candidate. General/rich success and independent healthy conditional public coverage remain unchanged. Historical F378 source-bound LOCAL/provider completion is retained as history, with no reopened delivery ledger or assertion of acceptance on this changed source. The current F407 implementation and affected scoped consumer bank must qualify the new policy together before LOCAL completion. This is the same approved finalizer invariant, not a new public API, dependency, GC policy or quota. Source-freeze and independent review must include this bounded consumer crosswalk.

## Q1665 completed Header dependency consumer adoption

The existing appended f378_header_only_dependencies_remain_outside_scope control predates actual F380 completion. Its original selected Header, style and numbering fixtures remain unchanged, while the current importer must preserve those dependencies. Replace only this obsolete exclusion with source-derived positive map, saved/reopened definition and Header reference assertions, retaining original donor custody and unrelated owners. The selected style is absent from the original host, and its numbering has no preexisting host definition, so the established allocator rules determine the new identities. Do not alter the frozen original F40728/Python8 bank, other General/rich consumers, product import rules or any hash baseline. Independent bounded contract/source assessment and actual affected regression remain required.


## Actual local preparation checkpoint, 2026-11-30

The approved1b7 contract is implemented and has source-bound local evidence. Claim Base is4d6d9eba52ef01de846cbcc797429a4b286a7ede. Actual original Native8 includes the original28 controls, Source3 affected F37832 all pass, and installed8 passes against the fresh wheel and durable actual Rust inputs. Their original source/artifact identities remain unchanged. Four sensitivities have supported semantic outcomes with exact restoration and a final healthy8. K3 requires the independent per-case material assessment, while its original automatic false flag and campaign outer1 remain preserved.

Independent full working pass1 identified Q1676 failed-prefix observation and Q1677/Q1678 strict lint defects. Source5 test-only OLD actually fails copied6 versus frozen12 after the unchanged inactive/error predicates. Source6 applies the independently reviewed producer observations and equivalent lint corrections. Actual finite14 completes all phases0: versions, formatting, strict affected lint, fresh library artifact, help, all three catalogues before their parser/common-reader/scope bodies, all three bodies, affected prose and whitespace. The parser completes all four partners. Execution130MF8c8f3a25 and HND33f4a317 retain source/config/artifact and actual child outcomes. Original public/installed/sensitivity applicability is explicit, with no relabeled earlier execution. Unique affected Q1646 worker policy6 actually passes with zero skips.

Independent working pass2 reports zero defects, zero smells and zero nitpicks in `.claude/reviews/F-X407-working-pass-2.md`. The separate INT final assessment does not substitute for that independence. The five current-intent HLD files are implemented and reviewed. No unperformed full harness, Word or external gate is claimed. Normal labelled preparation/integration remains an orchestration step, rather than an unimplemented product item.

Prepare the sprint-final-acceptance checkpoint and integrate as reviewed. Actual F381 shared-reader union and its own consumer qualification remain explicit composition debt. Final native/comment/template and installed typing/WASM/package union, Word/schema, immutable49 harness and samples, Source/resource/RSS/timing, authorized hosted CI, SemVer/F286 and sprint verification/review remain pending. This checkpoint grants no provider completion, final delivery or publication credit.


## Q1690-Q1692 current selected-transport proof amendment

This is the current intended private contract for the three Source10 E-LINKAGE frontiers. It is prospective, unimplemented and unpassed. Root adopts the bounded direction, subject to a fresh different changed-contract assessment before any product grant. Status remains approved for the existing mechanism. Preserve every older mechanism, checklist, fixture, expected assertion and evidence epoch, except that the explicit signature and caller-sensitive unmatched-row rule below supersede older four-operand graph signature snippets and any inference that logical projection alone proves complete modern transport. No earlier checked item is new-source qualification.

Integrated F4079b38dcbb is available Root code, including its shared selected reader and actual finalizer. It is not a pending provider assumption or a new formal dependency. F381 remains based atac8 with Source10 dirty composition and its historical1673 worker-plan snapshot. Do not transplant a retired F407 worktree or pretend9b38 is an ancestor of that old F381 Base. The future F381-owned common-hunk integration must preserve the current Root F407 mechanism. Root owns shared HLD and sprint state. This amendment changes neither formal F378 dependency nor delivery status.

Source10 actual finite24 is sealed at `.claude/scratch/F-X381-Source10-native-preparation4-20261130/EXECUTION-MANIFEST.json`, SHA256 df210cf199c52bc1829de5f83c72a7bba0b1eb49032620864f34ca8d50801652. Actual51 is48PASS/3FAIL, with duplicate receiving a generic collision error and terminal/missing-ids returning Ok before their refusal assertions. Their later atomicity checks are unvisited. Nine other bodies, all14 T/S refusals, six conditional public partners and the current logical Some/None/work controls retain their source-bound results. Source8 installed Python8 remains historical. No amended implementation, repair GREEN, LOCAL, completion or final gate follows.

### Exact private declarations and repeated-signature precedence

The single inherent definition in existing `crates/rdocx/src/comments.rs` becomes:

```rust
fn comment_owned_graph_at(
    &self,
    owner: &str,
    parsed: Option<&CT_Comments>,
    companion_overrides: Option<&BTreeMap<String, Vec<u8>>>,
    selected: Option<&HashSet<i32>>,
    require_proven_unselected: bool,
) -> Result<CommentOwnership>
```

The existing definition reader stays exactly:

```rust
fn comment_definition_entries_at(
    &self,
    owner: &str,
    selected: Option<&HashSet<i32>>,
) -> Result<Option<(String, Vec<CommentPartEntry>)>>
```

These declarations control every older repeated signature in either sole plan, including F407's earlier shared-reader code block. There is one implementation of each, no overload, forwarding wrapper, new public method, trait, generic, module or product file. Update the actual definition and all production/direct-test invocations together. The definition reader still receives only the actual selected Option, not the new operand. CommentOwnership, CommentPartEntry and CommentIdentityIndex retain their existing types and fields. There is no model, Source, publication or work-record initializer migration beyond the actual call argument.

The bool is a private consumer requirement to prove a row unrelated before excluding it from selected transport. It is not a feature flag, public option, Source role, authority token or replacement for selected. `None` retains its full old marker inventory, reader/error domain and fallible order and ignores the bool. `Some(empty)` returns the same empty logical graph with an empty marker map before new scanning or storage, for either bool. Nonempty Some still projects exactly its supplied IDs and never gains physical marker authority or an automatic finalizer. Genuine Source and Bytes consumers are orthogonal to this logical Option and bool. No ambient observer/TLS flag, package equality, pointer, filename or QName spelling chooses the requirement.

### Exact eight production calls

Citations bind frozen F381 Source10 comments771b6b82. Current integrated Root F407 alone has the corresponding seven calls without F381's not-yet-integrated transport. The eight-call union is actual in that F381 worker, not an assertion that Root already contains F381 transport.

| Existing call | Source10 line | selected | require_proven_unselected |
|---|---:|---|---|
| F381 fragment_modern_comment_parts, after completed ordinary import and actual owner check |1337|Some(imported selected IDs)|true|
| Existing prepared comment-source snapshot |3680|None|false, ignored|
| Existing strict owned-source check |4316|None|false, ignored|
| Old paragraph publication precheck |4862|None, parsed old|false, ignored|
| Next paragraph publication with actual staged overrides |4949|None, parsed next|false, ignored|
| Existing strict public ownership consumer |5344|None|false, ignored|
| F407 actual original affected-component proof |5579|Some(actual original closure)|false|
| F407 actual final affected-component proof |5582|Some(actual candidate closure)|false|

The three direct definition calls remain4315 None,4988 graph-forwarded selected and5797 None. There are thirteen existing direct graph test invocations in the common comments carrier. Migrate their current logical/None controls with false, preserving every old operand and expected result, including the unknown-unrelated positive at9883-9895. Add directed true/false comparisons only in existing test carriers. The real F38151 consumers reach true through the real production transport call, not a mock graph. No extra Field getter, callback, Source read, public parameter or hidden fallback is introduced.

### Q1690 duplicate error and source-order contract

At the existing Some physical durable-claims prepass, defer ONLY a duplicate group with more than one claim when EVERY claim has a uniquely resolved physical terminal owner and EVERY such owner belongs to the actual selected set. Let those groups reach the unchanged ordered owned-row loop and its existing lexical/numeric/duplicate validation. For the frozen selected0/1 input this retains row0's first valid durable and reports the old row1 error `comment 1 has invalid or duplicate durable identity`.

Do not format an arbitrary ID in the prepass, prevalidate a later row, or permit an earlier malformed selected row to lose its old error. Mixed selected/unselected, selected/unknown and unresolved/ambiguous physical claims retain the existing generic early collision guard. Existing physical selected-key multiplicity, selected/unselected paragraph or parent overlap, and selected nonterminal linkage checks keep their current priority and meaning. In particular the Root selected0/unselected3 durable-collision test keeps its exact generic error. None does not enter this Some-only prepass and retains its old results. This is restoration of the original selected ordered error for an already-owned group, not a test-message update.

### Q1691/Q1692 transport versus logical exclusion

Retain the existing qualified entry parser, case-normalized physical identity census, selected definition projection and Extended/CID/CEX processing order. Do not run a whole strict None validation, prefetch a later part to decide an earlier error, or introduce another interpreter.

For Some with true, an unmatched paragraph key may be skipped only when the existing physical definition census proves a nonempty owner set wholly outside selected. An unknown key is not proof of unrelated ownership. Do not validate the unrelated owners' logical thread/duplicate/terminal completeness merely to establish their IDs are outside the selected set. Existing selected/unselected alias guards still run first. A key naming a nonterminal paragraph of a selected definition remains an owning linkage refusal, not unselected evidence.

In the same existing CID walk, retain durable keys of rows whose paragraph ownership has actually been proved unselected. A later unmatched CEX durable may be skipped only through that actual owner-derived evidence. Otherwise return the existing qualified-key linkage error at that source-order point. This uses the existing parser/identity facts and no inferred link from row order, numeric coincidence, opaque producer values or matching text. Some with false retains current F407 logical exclusion behavior, including its distinct unknown-unrelated row positive and all physical alias checks. It does not certify that excluded rows are safe for a transfer consumer.

For the unchanged terminal input, DEADBEEF has no physical definition owner. True refuses with `comment companion paraId DEADBEEF has unprovable linkage` before modern publication. It must not drop that claim and its dependent CEX00000010 while copying only selected reply1 metadata. For missing-ids, the actual source owner has CEX and no CID relationship. The physically retained unlinked CID part is not an owner or mapping witness. With no proven unselected CID-derived durable, the first nonempty unmatched CEX00000010 refuses with `comment companion durableId 00000010 has unprovable linkage`. It must not become successful empty modern demand.

Preserve valid legacy absence. All modern relations absent, empty owned parts, CID-only and complete known-unselected-only rows remain their existing admitted domains. No row is synthesized for a selected legacy definition. A selected definition lacking a modern row is not itself an error when no unproved modern claim is being excluded. F381's actual empty imported selection still returns before modern lookup. F407's boolfalse logical graph remains an affected proof input, with physical before/final inventories and policy owned by its existing finalizer. Neither flag authorizes garbage collection, reanchoring, root deletion or rescues a missing selected parent.

### Existing Results, lifecycle and work

F381 still reaches modern qualification only after every old ordinary import/allocation/bookmark/parent/relationship/callback cause and its actual owner check. Source parts are resolved from owner relationships before the graph exactly as now. Preserve source part/namespace ownership, old malformed-XML/attribute/value errors and the existing per-part parse-before-row-validation order. No new parser, serializer, getter, Source constructor or model read is added. None old results and Some(false) logical results stay unchanged except the specifically defined all-known-selected duplicate deferral. Both raw and already typed source views keep their existing parser/projection ordering. The bool does not select parsed models or overwrite raw companion bytes.

All new exclusion evidence is operation-local to the graph call. Borrow the existing immutable physical index and selected set. A true/nonempty call may keep a local standard durable-key set for proven unselected CID rows, dropping it on every success/error. False and None must not allocate that added evidence. Do not retain it in Document, a cache, model, Source, registry, TLS or pending callback. No reader lock or borrowed XML event outlives its existing parse scope. Original/final F407 closures are separate actual arguments and may not borrow each other's authority. A failed or unavailable true proof never becomes a false-mode retry.

Record actual extra claim visits/lookups, normalized string copies including transient discarded duplicate keys, usable HashSet capacity growth and failed-prefix retained storage in the existing private TemplateCommentWork owner. Keep its six-value public staging protocol, existing subsection meaning, checked additions and failure epilogue. Logical BTreeMap entries are not allocator capacity, and measured retained payload is not exact heap/RSS. Reuse parsed entry values where lifetimes permit rather than scanning or cloning package XML again. The bound remains the existing row/identity walks plus actual claim visits and local proven-unselected key storage, without a new global search. No parser/copy/failed-prefix work becomes free Source work, new allowance, reset, quota or revised resource threshold.

Only successful publication commits the existing staged candidate. Refusal preserves original package/model/identifier/live-owner Arcs, ordered relationships/content types, selected and unselected payload and source. Old real callback side effects already reached remain observed, with no callback replay. No writer or XML placement change follows: qualified direct rows, source order, namespace context, unknown attributes/children, simultaneous identity maps and destination envelope rules remain exact.

### Acceptance and retained evidence

Keep every original51 input and exact oracle, including the three currently failed E-LINKAGE variants. No expected error string is changed to match Source10 output. Requalify the real common walk with true selected/selected duplicate, true terminal unknown and true CEX-without-CID, beside the unchanged false selected/unselected collision and false unknown-unrelated positive. Preserve None old errors and both modes' Some(empty), selected nonterminal/parent/alias negatives, valid legacy absence, CID-only, empty parts and known-unselected positives. Include actual namespace alias/foreign/encoded key partners under the same parser, no new grammar.

Retain all original28 labels/51 variants, six standalone bodies, fourteen adopted destructive T/S refusal predicates, six conditional111to001/enabled111 public partners, General/rich/modern positives, genuine current Some/Bytes repeat and held/save/reopen/source assertions. Source10 nine passing bodies remain old-source evidence, not an amended-source pass. Installed Python8, Native all51, sensitivities, scoped/full working review, all Source/resource/capacity controls and named final Word/schema/hash49+7/compatibility/package/typing/WASM/CI/SemVer/F286/sprint riders remain due with their actual source applicability. No broad rerun or baseline re-record is authorized here. A future batch needs a frozen source/caller/initializer/preservation map, different applied assessment and separate Root lane grant.

### HLD impact and risk-routing supplement

The existing five-file HLD impact list remains the complete work list. Root coordinates current-intent owned hunks only, after implementation. `03-architecture.md` distinguishes selected transfer proof from affected logical proof and keeps actual provider ownership. `04-opc-and-packaging.md` states proven-unselected exclusion, exact old errors and unchanged direct-row/opaque namespace placement. `10-bindings-spec.md` keeps public signatures and Python mappings while describing modern selected complete-or-refuse and F407 final atomicity. `12-testing-strategy.md` retains the exact three frontiers, mode crosswalk, failure work, actual source epochs and installed/native obligations. `14-development-backlog.md` retains each story's owned mechanism/test gate and incomplete composition debt. No HLD, shared tracker or delivery update is made by this amendment.

Matched risk rows remain shared semantics/cached projections, grammar/empty compatibility and parser/error/copy preservation. Follow differential-testing composition guidance with same actual caller/input, live/held/saved/reopened states, zero/one/many and true/false/None isolation. Existing HLD04/06 preservation and final schema/application checks remain, with no new writer or PresentationML behavior. No public Rust/Python surface or package feature is added. Existing final SemVer/WASM/packaging and binding exclusions remain rather than inventing a new public-API rider. Completion-policy checks occur only when Root changes shared delivery state.

- [x] Different changed-contract assessment of this entire amendment, then explicit Root product grant.
- [x] Implement the one common-walk operand and complete eight-call/direct-test migration with real work and old-error preservation.
- [x] Freeze complete source/inverses/caller and test preservation, obtain different applied assessment, then execute the separately granted affected batch.
- [x] Reconcile owned current HLD intent and remaining local/installed/final debt against the actual amended source, without relabeling old records.

## Local amendment completion reconciliation

Q-S961-INT-3175 reconciles the four preceding implementation checkboxes with already integrated evidence, without a new product run. The changed selection-role contract was independently assessed in `.claude/reviews/F-X381-F407-selection-role-contract-pass-1.md`. The common graph, actual eight-call roles, retained F-X407 controls and five HLD hunks were independently assessed in `.claude/reviews/F-X381-integration-pass-1.md`. Product integration d755883a is an ancestor of the current sprint source.

Actual Root integration qualification has14 children, each exit0, including the original51 aggregate and retained F-X407 parser, logical, None and physical-alias controls. Its execution manifest is4ae64c2f1c4c9f3189f6e9ed539b1c18f16dd33fb5ebd4a7b1751e96177249fe. `.claude/reviews/F-X381-integration-runtime-evidence-pass-1.md` retains the actual command, source, artifact, wait and outcome assessment. These are existing local and focused integration observations at their actual epochs. They do not become current full-suite results.

Plan status remains approved, sprint state remains reviewed and every applicable final native, installed, schema, resource, harness, compatibility and full sprint obligation remains pending. The four corrected boxes record completion of the local amendment only. No completed-provider, final acceptance, release or repeated execution follows.
