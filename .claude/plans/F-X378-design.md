# F-X378, Remap note and comment references in copied fragment stories

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Canonical draft adopted by INT from the frozen F378-design-draft1 proposal328eba93 after complete read and packet authentication. The original proposed text and manifest remain immutable evidence. This is the sole authoritative design plan. Independent contract review and approval remain required. No implementation, Source, target, execution, status transition or completion is recorded.

## Problem

The existing shared fragment importer copies selected header/footer stories before final comment IDs are allocated, then applies that map to main/notes but not the copied stories. Note discovery and note-ID remapping also omit references first appearing in those selected stories. This affects existing General/Python/rich and template consumers, not only the future Native caller modes in F374. Current evidence is static dataflow and contract proof. No current public admission, return, panic or semantic RED has been executed for F378.

The exact source facts are `.claude/scratch/S96.1-restart-20261116-1/F378-INTAKE-SOURCE-FACTS.json`. General import_fragment at document.rs:40776 calls field.rs:5615/5843. Python insertion at Py document.rs:14491 calls the same General policy. Rich import at field.rs:5595 selects external=false. Template repeat at document.rs:54121 and :54152 selects the same importer with actual Some and None Source paths. Existing note/comment closure at field.rs:8164 does not inventory separately selected header/footer source XML. The note map at :6286 reaches main/notes/comments at :6352-6377. The comment map allocated at :6858 reaches main/notes at :6868-6909. Neither reaches copied_stories patched at :6817-6838.

## Spec reference

- `docs/hld/14-development-backlog.md`, F378/Q-S961-INT-116 and F374's provider dependency.
- `docs/hld/03-architecture.md`, shared fragment ownership and actual physical source/relationship authority near3295.
- `docs/hld/04-opc-and-packaging.md`, rich fragment selected closure and repeated record ownership near2198-2224, checked source/publication and raw payload preservation.
- `docs/hld/10-bindings-spec.md:1840-1849`, import_fragment companion closure/conflicting identities/atomic publication, and :5203, Python insertion closure and held-view policy.
- `docs/hld/12-testing-strategy.md`, Word document-operation parity controls and Source/build/artifact provenance.
- `.claude/WORKFLOW.md`, Acceptance contracts and composition checks, formal provider-prefix exception and actual independent review.

## Approach

Repair the existing importer in field.rs, with only necessary existing private helper changes in document.rs/comments.rs. No public signature, class, trait, generic, feature flag, shipping module/file/binary, second copier, global relationship table or general graph/style framework. Preserve every caller's existing policy. No new Source API, diagnostic export, predicate, role, credit, quota or exception reset is authorized.

### Selection and the finite owner record

Use one bounded unpublished selected-owner roster at the existing importer, not a package-wide story scan. Each entry retains the actual source StoryId, source part and actual selected XML. Note entries additionally retain the existing kind/owned note ID, and comment entries their existing owned comment ID. Keep the actual Source context where one already exists. The concrete private representation can be a tuple/vector or fields added to the existing fragment-copy record. It must carry these facts rather than infer them from a destination ordinal, equal XML or numeric rId. This is temporary imported input, not a retained history/cache or read certificate.

Extend `fragment_dependency_companions` at field.rs:8164 to return the selected owner identity with its XML instead of anonymous companion bytes. Its existing pruning and comment-selection consumers use those same records. Retain the actual StoryId obtained at the existing note/comment source-owner lookup. Do not reconstruct ownership by parsing IDs as source positions. A necessary private return-value extension is not a new public or lower Source interface. Existing fragment-note lookup at document.rs:41911 already resolves its actual story/owner and Source context.

Seed the selected body and only header/footer owners actually selected by the included internal section relationships. Excluded final body sectPr does not select its final headers. Follow the existing qualified relationship reader and discover_fragment_part_closure at :8785, preserving its missing/signature checks and part-local targets. Do not treat all package headers, filename suffixes or a foreign same-local attribute as selected. Reuse the existing note/comment seen sets and fixed point, adding newly encountered selected owners to the same finite queues. A selected note/comment can introduce another note/comment or a supported related dependency. Every identity is visited once per owning source/kind/ID, with repeated references sharing one final definition/map. Related resource traversal remains the existing OPC copier's responsibility.

The roster is discovery input, not authorization to import an unrelated story to make an incomplete thread pass. Preserve the current General full111 count and bookmark ownership guard. The body, selected notes and newly examined selected stories must prove the current complete supported shape before their maps are applied. New scanning does not adopt F374's Native markerless/point/pair transport policy. Existing malformed/partial refusals stay real. The Base outcome of a newly examined partial header/comment state must be characterized honestly, not asserted to have already refused.

### Preparation, allocation and first-error order

Preserve the current existing-input prefix: fragment load/prepare, selected-body dependency and identity checks, styles/numbering, selected main relationships, selected comment relationships, note allocation/dependencies, part closure and owned allocation. Preserve deterministic original source/queue order and allocation prefixes for preexisting body/note/comment inputs. Append newly discovered owner work without reallocating an old identity or recomputing a different old map. New failures cannot replace an already determined old mandatory failure.

The implementation must keep authoritative original dependency definitions available in its unpublished input while dependency selection is extended. Current prune at :7138 runs before later story discovery and must not irreversibly discard a definition required by a newly discovered note/comment. Feed newly discovered NOTE/COMMENT usage through the same existing style/numbering dependency and conflict-map helpers. Keep original maps/definitions and add only the newly selected dependency work. Do not clear the old map and reserve new IDs for the old prefix. Reuse the actual completed results, not a second parser/writer as evidence of the first call. Source-backed execution must retain its actual required read/production calls, not replace them with a model snapshot.

Choose the minimal internal preparation/queue refactor that enforces these phases. If a new-owner-only fallible lookup is prepared earlier, retain its Result and raise it only after earlier existing mandatory results have been honored. Do not perform a new effectful Source operation earlier merely to defer its error text. Where successful old parsing is reused, retain the actual resulting selected input and context. Competing old bookmark/relationship/style failures versus new missing selected companions are deciding Base/fixed controls. No generalized validation pass, repeated public operation, hidden resource reset or replayed callback is permitted. Any discovered need to change a public first error or old successful identity prefix stops for an explicit same-owner contract amendment, not an unrecorded implementation convenience.

All required destination note/comment IDs and part names are allocated through their existing owned allocators before final reference publication. Maintain one final note map keyed by actual source note owner/kind/ID and one final comment map for the selected owned comment graph. Source para IDs and parent links follow the existing comment copier. Preserve kind separation, deterministic ordering and existing checked exhaustion/graph errors. Source comment numbers and unrelated destination IDs are not identity authority.

### Final patching and part reuse

Retain actual original copied-owner inputs and completed maps through final publication. Q118 publication revision2 below explicitly distinguishes the unchanged old phase-A publications from conditional new-owner-only phase-B final updates, pending independent approval of that schedule. Join each story's current own bookmark/other identity map with the existing cross-owner map using F318's existing precedence. Then apply the final note/comment map to its actual transported XML as well as the already supported main/note/comment owners. Preserve source order, qualified aliases, reference-run attributes, all unknown retained payload and existing identity/relationship edits. No whole-element rewrite or two cascading applications of the same map. Header/footer implicit pStyle/numId repair is F380, not this final note/comment map.

Equivalent destination parts remain immutable behind existing users. A candidate part may be reused only when the complete required final-reference transformation leaves its bytes/owned meaning unchanged under the existing policy. If a required map changes references, reserve/copy a fresh part through the existing policy and existing copier, then patch only that new owner. Do not share a stale Source story or mutate a reused header. Apply relationship remapping through each source part's own .rels, including identical rId spelling with different targets in main/header/footer/note/comment owners.

The outer public operation retains its existing candidate, reopen and single commit. A selected closure/refusal may mutate an unpublished candidate, but never source, destination live state or a returned output list before success. No validator-only refusal substitutes for transporting the supported ordinary full-shape input. Unselected stories/definitions and existing destination owners remain untouched.

### Separate ownership limits

F380 owns the independently registered header/footer-ONLY implicit style/numbering dependency/map loss, including pStyle/numId absent from main/notes/comments. F378 preserves the style/numbering needed by its newly selected NOTE/COMMENT payload through the existing machinery. It does not silently take arbitrary header formatting, source-default font materialization or conditional style rendering into this story. Coordinate any concrete shared roster interface with F380 before Source grant. Shared files alone do not create a dependency.

F381/Q-S961-INT-120 is the separately routed selected modern-comment metadata transport/policy work. The current copier transports comments/commentsExtended, not selected commentsIds/commentsExtensible entries. No existing General unsupported-modern preflight was found in the bounded source trace. F378 neither claims those entries survived nor adopts F374's prospective Native-only refusal as General behavior. Its positive LOCAL roster uses ordinary comments/commentsExtended only. Any modern fixture observed during this work retains its actual outcome and is routed to F381. Missing/ambiguous ordinary owners and graph errors remain F378 deciding controls. No new modern schema/copier or silent metadata-loss waiver is approved here.

## Public contracts and consumer map

Public signatures and argument behavior remain unchanged:

- `Document::import_fragment(&mut self, &ContentLocation, &DocumentFragment, FragmentConflictPolicy) -> Result<()>` and `DocumentFragment::from_range(&Document, &ContentLocation, &ContentLocation, bool) -> Result<Self>`.
- Python `Document.insert_document(other, *, at, policy=None) -> None`, including bool/usize conversion, empty/index, policy and held-view publication.
- `Document::mail_merge_rich(&MailMergeData, Option<&mut dyn FnMut(&MailMergeFormatContext, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>`.
- `Document::mail_merge_sections_rich` with the same arguments returns `Result<Document>`. Nested regions are `MailMergeRecord.regions` with `MailMergeValue::Fragment(Vec<u8>)`, not a new method.
- Existing legacy/versioned/formatter template render signatures stay unchanged. Native insert/append mode repair and its infallible API remain F374.

| Consumer | Actual entry and policy | Proving rows |
|---|---|---|
| General fragment | document.rs:40776 -> DocumentFragment::import_content_staged1598 -> field.rs:5615, external=true, explicit reuse/rename policies | G-H-R/G-H-N/G-F-R/G-F-N, N and refusal rows |
| Python insertion | Py document.rs:14491-14520, for_insert_document optional policy, candidate and publish_api_candidate | Same frozen input plus actual installed Python rider, no fabricated Python append |
| Rich independent outputs | field.rs:5190 -> expand_rich_body -> :5544 -> import_rich_fragment5595, external=false | R-SEPARATE |
| Rich sections/regions | :5236 shared candidate, actual nested region expansion and F318/F319 remap | R-SECTIONS/R-REGIONS |
| Template Source path | document.rs:54050 template_import_repeated_blocks with actual TemplateFragmentSelection::Source, :54121 Some evaluation/input, source_owned_numbering=true | T rows and S-SOME |
| Template byte fallback | Same production template_import_repeated_blocks, actual TemplateFragmentSelection::Bytes and None importer input, with required same-evaluation current-comments writer/read publication after its old prefix | S-NONE uses this actual coupled callee, preserves imported.source=None and all positive graph predicates. Separate strict uncoupled refusal remains required, public absent-program-source origin is not manufactured |
| Existing Generic/body-only Native | existing General caller policies and current native_body_only remain unchanged by this provider | Old supported/refusal controls. F374 later enables its separately reviewed Native policy |

## Behavior contracts and evidence

| Boundary | Exact contract | Source/predicate |
|---|---|---|
| Owner identity | Physical source StoryId/part plus kind/owned ID, never global rId or destination ordinal | Existing source-owner/note lookup, copied selected header and footer each checked against its own targets |
| Discovery | Finite transitive selected owner closure, one selected definition per actual source owner/identity | Existing seen sets and selected_fragment_comment_ids at comments.rs:2472, no package-wide definition import |
| Ordinary graph | General full111 and existing malformed/partial/bookmark rules, actual parent/para linkage | field.rs:15964-15997 and actual owned definition graph. No F374 cardinality adoption |
| Maps | Old prefix stable, new maps complete, no cascading reapplication, unchanged unrelated owners | Colliding IDs, kind separation, repeated records, actual physical marker/reference equality |
| External/opaque | General current external allowance, rich current direct/descendant external refusal, existing signature/missing/embedded-renamed-target checks | field.rs:6039-6162,6465 onward and discover_fragment_part_closure8785 |
| Source/resource | Actual owning context, real read/producer Result, old first cause, no new credit/quota/reset | Some/None test inputs through actual existing method and existing Source/resource negative controls |
| Publication | Candidate-only until successful reopen/commit, source exact, actual Python held scopes | document.rs:40776-40826 and Py publication, complete package/model/identifier/revision snapshots |

No new units, rounding, scalar conversion, XML payload grammar, getter semantics or argument default is introduced. Counts are existing integer IDs/occurrence counts, not a new quota. Schema/application behavior remains a final qualified oracle obligation.

## Dependency readiness and pins

Formal Depends on remains none as registered. Current state has F318 completed at integration20a0a6844590093a767d0ed76b4574643547b2e6 and F319 completed at07975428a8141492b660f5e5fbcb84d6d5e811ae, handoffs consumed. Their actual existing implementation is a source premise, not a claim to have executed their final native riders. F348's active different-tree worker is an exclusive shared-file Source/integration scheduling concern, with no demonstrated new API provider edge. Do not read or reuse its target/artifacts. F380/F381 remain separate owners. Establish a formal edge only if an explicitly selected concrete provider interface actually requires it.

F374, F380 and F381 now depend on F378. F380 consumes the actual selected-owner roster before dependency pruning, as recorded under Q118. Approved design is not completion. Any of these consumers may start only after the explicitly approved genuine LOCAL gate below actually passes, independent clean review and scoped evidence exist, source is integrated as its Base ancestor, and Root records the formal provider checkpoint under WORKFLOW. No reviewed-only, plan-only, caught expected refusal or Source metadata result can unblock that edge. F374 retains its own Native style/cardinality/modern-transport decisions.

Current Source pins used in this proposal are field.rs a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3, document.rs6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87, comments.rs793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf, and Python document.rs e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9. Reauthenticate current integrated Base and all overlapping owner amendments before claim or Source edits.

## Acceptance criteria

| ID | Input/setup | Expected | Local proof | Final debt |
|---|---|---|---|---|
| A378-1 | Full body root plus complete selected header/footer reply, colliding populated destination, both policies | Every physical atom resolves to its copied owned definition and parent, source/unrelated destination owners unchanged | G rows, actual old admitted semantic RED and fixed GREEN | Schema/Word and installed union |
| A378-2 | Notes first introduced by selected header/footer, repeated and transitive refs and same rId/different targets | Complete finite selected closure, kind/owner-specific IDs/maps, one definition per selected owner, exact own graph | N/X rows, real saved/reopen assertions | Full resource/Source union |
| A378-3 | Independent rich, combined records and nested region occurrences | Each actual occurrence keeps its own copied companions/maps, template-shared owners unchanged | R rows, all returned outputs and callback/count vectors | Existing F316/F318/F319 final riders |
| A378-4 | Actual template Source and byte-fallback branches, legacy/versioned/formatter0/1/2copy | Same relevant owner graph/first-copy behavior, real Source calls/context/error, no new credit | T/S rows and actual existing Source/refusal controls | Full Source/Field/F362/F353/composition debt remains separate |
| A378-5 | Equivalent related part without edits and matching bytes requiring a different final reference | Actual safe reuse in first case, fresh copy in second, existing users never mutated | U rows, before/after complete part bytes and owned target graph | Package/typing/resource union |
| A378-6 | Partial/invalid/missing/opaque/signature/external and late failure, competing old errors | Existing first cause and original state, no partial publication, no failed setup called RED | Refusal rows and exact pre-call snapshots | Safety/schema/native union |
| A378-7 | Newly discovered note/comment style/list dependencies | Existing supported definition closure and conflict map retained for those payloads, no arbitrary header-only style repair | N/X fixtures include a style/list reference unique to their note/comment payload | F380 remains separate |
| A378-8 | Actual Python same-input insertion and lifecycle | Current General result/parts, correct held/fresh staleness/refusal, source unchanged | Existing test_core.py fixture, actual installed extension path/hash | Supported installed versions/typing/WASM/SemVer |
| A378-9 | Entire finite Native LOCAL roster plus Source-restored semantic mutations | All real expected rows reached and correct on identified final source, old/fixed applicability exact | Named aggregate32rows, scoped/clean review/integrated ancestor | All final riders retained, no final plan completion from prefix |

## Exact proposed Native LOCAL provider gate

Use the existing Native document.rs cfg(test) surface and existing lib binary. Proposed exact selector: `document::tests::f378_selected_story_companions_preserve_all_local_contracts`. It must execute exactly the32named rows below and bind every actual Result/setup/graph/assertion observation to the frozen source and binary. Tests may use substantive fixture helpers in that existing module and the bounded existing-template-module helper defined below, not a new module/file or public debug API. A per-row caught setup error remains a failed qualification row, not a successful expected semantic refusal.

| Labels | Exact bounded setup and deciding observation |
|---|---|
| G-H-R, G-H-N, G-F-R, G-F-N | Header or footer full reply, body root, host IDs0/1, distinct source/host/unrelated parts, reuse_equivalent or rename_all. Literal expected physical markers/parent graph/owned part targets |
| N-H-FOOT, N-F-END | Header-only footnote and footer-only endnote, IDs colliding by number, newly selected note/comment style/list dependency present, kind-specific saved definitions/references exact |
| X-REPEAT-TRANSITIVE | One repeated selected note reference plus note->comment->note closure, one copy per owner, internal images sharing rId spellings but different real owner targets |
| R-SEPARATE, R-SECTIONS, R-REGIONS | Same wholly internal fragment in2independent record outputs,2combined section records, and2nested region occurrences. Check each output/occurrence's actual copied owners and shared exclusions |
| T-LEGACY-0, T-LEGACY-1, T-LEGACY-2, T-GRAMMAR1-2, T-FORMATTER-2 | Current public legacy0/1/2copy and grammar1/formatter2copy, unchanged callbacks/first-copy/no-op/source input, actual selected companion maps |
| S-SOME, S-NONE | Actual existing template_import_repeated_blocks called with valid actual Source and separately actual Bytes selection, current evaluation/context and source_owned_numbering. Both branches execute their real old producer/read paths. A Generic None call alone is insufficient |
| U-NO-EDIT, U-NEEDS-MAP | Equivalent destination leaf with no final changes reuses under current policy. Required final note/comment edit forces a new owner, old users/bytes exact |
| E-BODY-POINT, E-NOTE-PAIR | Existing General partial-count refusal families, whole pre-call state unchanged. Newly scanned partial-owner outcomes are separately characterized before adding a promised negative |
| E-EXTERNAL-DIRECT, E-EXTERNAL-DESCENDANT | Rich current direct/descendant external refusal. General partner permits its existing supported external edge and preserves actual owner |
| E-MISSING-NOTE, E-MISSING-COMMENT, E-MISSING-STORY, E-MISSING-REL | Independently absent selected note, definition, header/footer part and owned relationship, actual old/new failure stage and exact candidate/source state |
| E-SIGNATURE, E-OPAQUE-TARGET, E-LATE-ALLOCATION | Existing integrity-bound closure refusal, opaque embedded-renamed-target refusal, and actual checked owned allocation failure after earlier candidate work. No mock-only early Err |
| E-OLD-BOOKMARK-FIRST, E-OLD-REL-FIRST | Old malformed bookmark versus new missing companion, and old selected relationship failure versus new note failure. Exact predecessor first Result retained before/after repair |

The label count is32, not an estimated runtime count. Freeze full fixture bytes, calls, expected values, old Result classes/messages and actual produced owner IDs before product repair. During Base qualification distinguish actual admission/semantic failure from constructor, type, preflight or fixture failure. A failed prerequisite cannot justify changing the promised graph to a simpler passing case. Any necessary fixture correction needs explicit source/evidence applicability and preserves every intended contract row.

All32rows must reach the correct expected semantic/refusal predicate on fixed Source. Supported success rows additionally require save/reopen ownership and exact physical references, metadata and unchanged payload/owners. The LOCAL gate also consumes applicable existing F318/F319/internal-source controls or runs only affected named cases in a bounded group, preserving full original tests for final union. No whole workspace or F331126/F32970 repeat is invented at this prefix.

This Native LOCAL is proposed for the formal F374, F380 and F381 provider edges. Root and an independent contract reviewer must explicitly approve it before execution/completion. Actual installed Python A378-8 remains required final feature acceptance and is scheduled separately. The Native prefix cannot be described as installed/binding, schema/Word or whole-feature final completion.

## Test matrix and meaningful sensitivity

| Mutation or axis | Decisive rows and wrong behavior rejected |
|---|---|
| Skip selected header or footer discovery | G-H/G-F and N-H/N-F reject missing owner/definition despite main-body success |
| Skip final comment map in copied story | G collision rows reject old header/footer ID pointing to host thread |
| Skip final note map or key by unscoped number | N/X reject missing/wrong kind or same-ID owner target |
| Stop recursion/repeated-reference dedup | X rejects omitted transitive definition or duplicate allocation |
| Mutate/reuse equivalent old owner despite final map | U-NEEDS-MAP rejects old-user mutation or stale transported references |
| Bypass strict partial/external/opaque guard | E rows reject widened admission and changed first cause |
| New-owner error replaces old mandatory error | E-OLD rows discriminate actual ordered Results, not exception class alone |
| Early commit/drop source context | Late allocation/S rows reject state leaks or missing actual owning Source/result |

Compile actual semantic mutants in the same owned tree/target under separate grants, preserve actual fresh artifact/profile/logs and exact source restoration. No compile/setup failure, equivalent edit or unexecuted description counts as a kill. A Source/resource failure is its actual first cause, not an allowance to increase limits or borrow another owner's credit.

## Test plan

The one **test gate** is regression.

| Timing | Category | Command/case | Required evidence |
|---|---|---|---|
| Before repair | regression | New Native aggregate on exact tests-only Base | Real admitted graph/map RED plus actual unchanged/refusal controls, full fixture/source/artifact/first-cause bindings |
| Local fixed | regression | Exact Native LOCAL aggregate and bounded affected existing helper controls | All32rows correct, actual source/source-owned contexts, real selected public consumers and complete saved/reopen predicates |
| Local fixed | regression | Meaningful compiled mutations and exact Source restore | Named semantic assertion failures, no compile/setup kills |
| Feature acceptance | regression/binding | Existing test_core.py proposed `test_fragment_selected_story_companion_maps`, actual installed Python | Same input, complete parts/held/fresh/public error behavior, actual imported extension identity |
| Scoped/provider | workflow | `/verify --scoped F-X378`, prose/drift/diff, actual independent microscope0D0S0N, integration and Root provider checkpoint | Actual approved Native gate and source ancestor before F374 starts, no final ledger completion |
| Final union | integrated/risk | Original full F316/F318/F319, SDK/Word, installed/typing, Source/resource, hash49, CI/SemVer/F286/full verify/sprint review | Every original final acceptance retained, no local surrogate or baseline rerecord |

Use Rust1.97.1, locked/offline/jobs2, RUST_MIN_STACK8388608 and an exclusive per-tree target under actual INT compiler/process ownership. No Cargo, formatter, test, policy or probe is authorized by drafting. Batch related local cases in the existing binary, background logs and immutable output archival. After real status changes Root runs the mandated256tests/2skips policy suite. Never overlap current policy/compiler leases or use F348's tree/target/output.

## HLD impact

- docs/hld/03-architecture.md: selected source-owner discovery and final note/comment map authority, distinct callers.
- docs/hld/04-opc-and-packaging.md: complete selected ordinary companion closure, map-before-final-publication and safe reused-part policy.
- docs/hld/10-bindings-spec.md: General/Python/rich/template supported ordinary scope and unchanged signatures/refusal/publication.
- docs/hld/12-testing-strategy.md: actual Native32-row provider gate, same-input installed binding evidence, Source/error and final qualification.
- docs/hld/14-development-backlog.md: reconcile F378/F374 provider contract and current intent with reviewed evidence, no premature completion/history rewrite.

## Risk routing

- Shared semantic consumers and cached/held projection: canonical composition guidance, actual owner and same-input General/Python/rich/template graph/lifecycle controls.
- Parser/serializer/XML relocation: HLD04/06 qualified grammar, schema sequence and unknown raw payload, unchanged Source read/write ownership and final SDK/Word.
- Compatibility/order/empty/source scope: explicit0/1/2copies, full/partial/refused cases, exact old first errors and actual Some/None context.
- Public behavior/PyO3: unchanged API signatures and intentional preservation repair, actual installed typing/runtime, final semver/archive/WASM with normal binding exclusions.
- Evidence/capability adoption: actual approved provider gate and integrated ancestor, metadata policy on status changes, no reviewed-only completion.

No new dependency, feature, trait/module/public Source API, font/layout/unit conversion or performance-budget claim. F380/F381 remain separate owners. Final risk union runs once, not per local row.

## Hash harness

Expected unchanged for all49existing baselines. Intentional selected companion graph repair is this story's separately labelled reviewed behavior delta, not a baseline rerecord. Any unexpected hash change blocks completion. No golden, archive, README or dependency update is implicit.

## Implementation checklist

- [x] Root adopted the sole approved contract and finite Native provider gate after independent contract review.
- [x] Claim and source-policy/overlap acknowledgments retain actual Base e1458886 and work/f-x378-codex.
- [x] Freeze all32 Native rows, admitted old-source semantic RED and every failed setup/predicate epoch separately.
- [x] Implement selected-owner discovery, single allocator maps, final owned publication and actual production Bytes continuation.
- [x] Qualify exact first-error/atomicity, Source/Bytes, no-new-work, genuine leaf reuse/freshness and strict uncoupled controls.
- [x] Qualify current Source10 full32 and added controls, meaningful restored sensitivities, fmt/changed-crate strict lint and feature-local prose/adapter/diff scope.
- [x] Complete five owned HLD intent hunks at canonical f334566e and independent cumulative working pass3 with zero defects and smells.
- [x] Commit the tested worker source and validating final-acceptance handoff, then integrate reviewed source without carried HLD/provider regressions.
- [x] Record actual integrated ancestry and Root-authorized genuine LOCAL provider-prefix checkpoint before dependent implementation.
- [ ] Execute actual installed Python, exact same-package Native qualification and all named final acceptance at the scheduled boundary. No final completion from prefix.

## Open questions

| ID | Affected rows | Recommended decision | Status/provenance |
|---|---|---|---|
| Q-S961-INT-116 | All A378 and F374 provider edge | Repair existing shared ordinary selected-story note/comment closure/maps with this finite Native LOCAL. Preserve old policies, Source rules and separate F380/F381 ownership. Do not create a general copier/API | Registration adopts INT direction. This concrete scratch proposal and LOCAL gate still require Root adoption and independent closure, not another absent-user question |

Actual Base admission, types, Source path reachability and expected negative first Results remain execution prerequisites, not claims that this draft ran. If they contradict an assumed supported path, stop for bounded same-owner revision rather than weaken the roster or silently widen a policy. This author's proposed contract is not an independent review verdict or self-approval.


## F380 concrete provider reconciliation, Q-S961-INT-118

F380 consumes the finite selected-owner roster defined above: actual source StoryId, owning part and selected XML, available before dependency pruning and final copied-owner publication. F380 must not reconstruct those facts from destination names or run a second header discovery. This is a concrete formal F380 to F378 edge, alongside F374. Both dependent designs require this approved contract and actual integrated provider completion before implementation.

The existing G-H/G-F, N/X and S-SOME/S-NONE LOCAL rows must additionally inspect the actual roster returned by the repaired existing private dependency helper. Bind literal expected source StoryId/part/XML selections, positive selected header/footer availability before pruning, repeated-owner deduplication and exclusions of unrelated package stories. Compare the real source-backed owner/context and actual caller policy, not an instrumentation constant, destination ordinal or equal bytes alone. These are conjunctive assertions within the same32rows, not another test binary, public debug API, new source read/copy, credit or quota. Preserve all existing first-error/allocation and graph acceptance. F380's header-only style/list map repair remains unimplemented and outside F378, while F378 must supply the real roster facts it promises. Independent contract review must assess this exact provider amendment before approval. No actual LOCAL or dependency completion is claimed.


## F381 concrete map provider reconciliation, Q-S961-INT-120

F381 consumes the same actual selected-comment roster and the single completed allocator result, not regenerated IDs or a second copy. The existing comments.rs private import method will retain its actual comment/paragraph maps in a concrete crate-private data record in that existing file:

```rust
pub(crate) struct FragmentCommentImport {
    pub(crate) source_owner: Option<String>,
    pub(crate) selected_comment_ids: Vec<i32>,
    pub(crate) comment_ids: BTreeMap<String, String>,
    pub(crate) paragraph_ids: HashMap<String, String>,
}
```

Its existing method takes the current source/commentsExtended/ids arguments plus `source_owner: Option<&str>` and returns `Result<FragmentCommentImport>`. This is a concrete internal data result for the existing field importer and F381 modern transport, without a public API, wrapper forwarding method, framework or new file. The real source comments-definition part is supplied from the existing fragment/roster. The empty-selection branch returns None/empty records without looking up a new owner or introducing an error. For selected comments it retains the real checked definition owner, source-definition iteration order and the maps actually produced by the existing single allocator loop. Preserve current missing-source, ordinary graph, relationship and allocation first-error prefixes. No detached or filename-guessed owner can authorize modern transport.

The paragraph map preserves exact current spelling/content/lookup behavior and actual allocation order. Do not normalize its keys, regenerate values, alter original ordinary patch lookups or reserve another ID to populate the result. F381 may create its own bounded case-qualified modern view and refuse modern selected ambiguity under its separately approved policy. The result's source_owner denotes the comments-definition part, while F381 resolves implicit commentsIds/commentsExtensible relationships from the actual source MAIN owner carried separately by the selected roster. These owners must never be substituted for each other.

Within the existing G/N/S LOCAL rows, bind the real returned comment map to actual copied definitions and physical marker IDs, and the real paragraph map to actual source/copy paragraph IDs and commentsExtended parent linkage. Assert selected-comment order and empty no-op behavior. These conjunctive observations qualify the existing32row provider contract for F381 alongside F374/F380, without adding modern transport here. A debug constant, guessed canonical ID, matching error or rerun allocator cannot satisfy them. Actual modern durable maps/selected rows remain F381. Independent contract review must assess this complete provider contract before approval, and all actual implementation/LOCAL/integration remains pending.


## INT approval after independent contract1

INT approves the complete selected-owner and single allocator-map provider contract, including Q118/Q120 and its genuine32row LOCAL for F374/F380/F381. Actual independent contract1 reports0defects/0smells/0nitpicks on reviewed plan5c72764e, report .claude/reviews/F-X378-contract-pass-1.md SHA2ee94a7c99bce3b3b4ecbd850f3bd740c8cbd2cdcb3b25c88f196fab0b1da055. Earlier draft statements are preparation-time evidence. No implementation, fixture admission, Source/runtime success, LOCAL pass, provider completion or final acceptance is supplied. All actual execution, scoped/independent review and integrated source barriers remain mandatory before dependent claims. Final riders and delivery ledgers remain pending.


## S96.1 template-row publication setup amendment, 2026-11-27

This clarifies the existing S-SOME/S-NONE test surface before claim. It adds no shipping behavior or acceptance waiver. One bounded `#[cfg(test)]` helper may live at module scope in existing `crates/rdocx/src/template.rs`, where the real private evaluation fields are accessible. It accepts the actual mutable template document and branch selector and returns `Result<()>`. Leave the existing F382 provisional-import helper and its tests unchanged. The same sole Native aggregate retains all32 labels and every existing deciding predicate. No new file, module, binary, public constructor or Source authority is authorized.

Initialize the actual applicable input collection, operation, staging lineage, original/current owner preparation and evaluation in the same order as `render_grammar` at template.rs:2745-2774 and :2854. Include the actual selected-header model and retained inputs where required by that production collection, rather than assuming F382's body/comment-only setup covers them. Select the fixture's actual first body paragraph, including its internal `pPr/sectPr` header reference. The final body section properties remain excluded. Both branches use identical frozen physical selected input. Source selection uses the actual parent Source slice, `compose_sources` and `close_source_namespaces`. Bytes selection uses that same selected item with qualified namespace closure. Call the real `template_import_repeated_blocks` with live evaluation, first-copy flag, allocation vector and pending-drawing set. Inspect actual branch Source presence and returned roster/map/allocation facts. No source setup, admission or semantic result has yet been executed.

Retain the operation and evaluation through actual owner publication and staged reopen. After allocation, reacquire the current containing owner through `canonical_root_base` at template.rs:2444. The imported program represents a complete physical owner, as constructed at document.rs:20727. Extract only the selected direct imported item's range relative to `imported.ranges[0].start`, using its actual Source or raw bytes and qualified namespace closure. Build replacement from the fresh actual owner's prefix, imported item and suffix, following the existing composition at template.rs:2254-2279. Do not insert the entire imported owner as a paragraph or use the synthetic imported program as the publisher's original fingerprint.

Use the actual Scoped/Unscoped publication dispatch at template.rs:3052-3066. Scoped output calls `template_publish_program_source` with the fresh actual owner and the same operation, lineage and sources. Unscoped output invalidates the model source cache and calls `template_publish_program`. Preserve the publishers' exact current-owner equality and single-owner-range requirements. Keep evaluation alive through `prepare_and_reopen_staged`, then drop evaluation before the existing `commit_template`, matching template.rs:3252-3254. Propagate genuine failures, with no invented successful Result or caught setup failure counted as semantic evidence.

For each S row, inspect the selected first-paragraph header reference before import and after committed save/reopen. Resolve its real relationship from the owning main part, require the correct internal header relationship type and copied physical target, and inspect that target's mapped note/comment references against the copied definitions, paragraph-parent links and owned targets. Require excluded final-section/unrelated headers and old users/payload to remain unchanged. Inspect the real Q118 roster and Q120 allocator maps as already required. A provisional graph, equal bytes alone or printed label cannot satisfy these predicates. The helper does not substitute for any public legacy, grammar or formatter row. Freeze exactly the32-label set and cardinality, visit each label once, and preserve every actual row failure until all complete predicates pass.

Independent review of this material setup clarification remains pending. The earlier clean approved contract is retained. No claim, implementation, Base admission, RED/GREEN, LOCAL completion, dependency unblocking or final acceptance is supplied by this amendment text.


INT adopts the bounded template-row setup clarification after actual independent affected contract2, report `.claude/reviews/F-X378-contract-pass-2.md` SHA83eb364835adf515e994ddd99783d1cc58fbe2c6b2514f9f26b7e6a65efb35ae, with0defects/0smells/0nitpicks on plan1d23d1e5. Import Some/None and final Scoped/Unscoped publication remain distinct decisions. Bytes import may legitimately compose into the actual current parent Source and publish Scoped. This disposition approves the concrete setup contract, not fixture admission, runtime, provider completion or final acceptance. The sole plan remains approved and implementation readiness may proceed through normal claim checks.


### Q-S961-INT-1121 to Q-S961-INT-1123, F378 baseline preflight remediation

INT adopts actual independent preflight `.claude/reviews/F-X378-baseline-test-preflight-pass-1.md`, SHAc414e5e1514ce5e238690b1d4e4edb9677314797e8b15bb02e0c48b26dc29742, three defects and zero smells/nitpicks. Register each under existing S96.1 F-X378 and adopt these bounded fixes without widening product scope.

- Q-S961-INT-1121, advertised inverse artifacts: both sealed inverse.diff files equal their forward directions. Preserve the original19-member packet and manifest. Add separately named genuine candidate-to-Base inverse artifacts, independently apply them to recover exact Base and retain the already valid pure-insertion proof. No source change or runtime replay is earned by this evidence correction alone.
- Q-S961-INT-1122, exact foreign/opaque preservation: add conjunctive physical-slice and expanded-name/scope assertions for the frozen x:keep/x:name=x:token payload and foreign same-local commentReference777 atom. Keep authored attributes, source meaning and legitimate qualified closure explicit. A presence-only x:keep test cannot prove those bytes. Preserve all existing graph/public-route predicates and fixtures. No actual product corruption is inferred.
- Q-S961-INT-1123, transitive endnote multiplicity: add the complete saved/reopened physical and parsed finite endnote inventory, with exactly one selected copied transitive definition at its actual mapped identity and the preserved host definition, no extra copied counterpart. Preserve legitimate preexisting special definitions separately if the actual fixture producer supplies them. Keep existing references, source graph and host checks. No runtime duplication is inferred.

Freeze only these test/evidence corrections, retain exact shipping and preexisting code, then obtain independent affected review and rebind the finite first Native baseline request. No native baseline has run yet. All32 labels remain once, actual setup/type/admission failures remain failed prerequisites, and Q118/Q120 direct private-result predicates remain explicitly pending actual implementation after Base capture. Product repair, semantic RED/GREEN, LOCAL completion and final acceptance are not supplied by preflight. All original local, full microscope, scoped/integration and final sprint gates remain pending.


### Q-S961-INT-1124, F378 first-row libtest output decoding

Register this S96.1 runner finding under F-X378. Actual Root-owned baseline81429 completed three waited commands with no unresolved child: LIB0, exact catalogue0, sole aggregate101. Raw output ends with LOCAL32 visited=32 failed=23 and nine row PASS results. The first G-H-R BEGIN_SETUP shares the libtest test-name prefix on the same line. The decoder requires every row marker at line start, misses only that first BEGIN and reports all32_visited_once=false/stopped-unqualified. Preserve this original result and raw evidence unchanged.

INT adopts a separately labelled derived decoding correction for that one exact anchored libtest selector prefix. Authenticate raw streams, final aggregate count, all32 distinct BEGIN/PASS/FAILED memberships and actual waited receipts/source guards before recording the derived observation. No global text stripping, source change, test replay, runtime pass or automatic semantic RED credit is allowed. The actual aggregate still failed23rows. Classify each real first cause separately, including admitted graph faults, expected refusals and unsupported setup/predicate hypotheses, before any product repair. Future runner metadata may handle the same exact prefix while retaining the original failed decoder epoch.


### Q-S961-INT-1125, F378 formatter original-location predicate

Register this new S96.1 test finding under F-X378. INT adopts independent actual-frontier classification `.claude/reviews/F-X378-baseline-frontier-classification-pass-1.md`, SHA28171ed98d6bdc287ac6d813f40d9de86a228f422a478f96aa1e2cb832ac936d. The report has two defects: this new formatter assertion and existing Q1124 decoder, with zero smells/nitpicks. Actual T-FORMATTER-2 public rendering count2 succeeds, then fails a distinct-copy-location assertion. HLD10 original-location contract3142-3148 requires both deliveries to retain the full original ContentLocation, with occurrences0/1 distinguishing them.

Adopt the bounded test-only correction: capture the typed actual original ContentLocation before render, require both callbacks equal it, and keep original path, occurrence/order/count and downstream graph assertions. Check provenance against the retained original document, without inventing postcommit old-location validity. No public callback behavior or product change is authorized. Preserve the original actual failure and obtain affected independent review and runtime applicability.

The same report confirms T-LEGACY-0 is the already tracked F341 U1/A8 owner-disappearance domain. Keep its exact required input/failure and all32 gate. Record the F341 acceptance-provider readiness edge for A378-4: complete F378 LOCAL remains pending until that real domain is qualified. Unaffected F378 implementation may continue within its existing approved bound. No F341 publisher repair, substituted surviving-header fixture, LOCAL pass or dependency unblocking is authorized here.

S-NONE failed before semantic-map observation at an unqualified mixed Source/Bytes publication context. Reopen that precise setup/handoff contract, identify a genuine existing unscoped-program producer and its actual evaluation/companion publication path, and independently assess before affected source repair. Do not force Source=None, fabricate Source, reset credits, change reader fallback or substitute Generic None. Retain the failed epoch and full32 obligation. U-NO-EDIT leaf reuse does not permit comment-ID reuse: retain the actual host/map/source-definition ownership requirement and later unvisited assertions. Other failed rows remain separately unclassified. All actual32/9PASS/23FAIL and pending local/final gates remain unchanged.


## Q118 bounded two-phase preparation and publication revision2, INT approved

Revision2 addresses the one publication-handoff defect in independent affected contract1, report `.claude/reviews/F-X378-Q118-two-phase-contract-pass-1.md`, SHA1dfe25a428ffb83948499b64ecb22ce49f5e15f8a494dbd37123319ab2f7701f. INT selected provisional phase A plus conditional new-owner-only final phase B as the design direction. This author's revision is pending a different independent affected review and INT adoption. It does not approve its own implementation. The clean style/numbering helper and map contract below is retained unchanged. The whole plan remains approved only for its unaffected contract and actual partial map work. Before any affected implementation, the worker must acknowledge the independently adopted revision in its existing progress record. No source, status, provider completion or new runtime result follows this design edit.

### Frozen applicability and phase boundary

The textual premise is the authenticated20-member partial-source packet `F-X378-product-impl1-20261127` in the F378 worker scratch, manifest SHA548c6111b59790c2c7ec3253f8a4f4a5cbc4714d5f279733caac8634b83284c8. Its original field.rs is9535e0df39615c09f6d47f2e4c1e2fdc09021b3fa78ae0abfe51563ac6be9dc0 and partial field.rs is829b4fb1a4b6cdfadc34e65b480b76014ccfec5ac6805a87ff0ee093ce5b5b26. The existing final-story map and Q120 result changes do not implement Q118. These source pins and the static examples below supply no semantic RED, type-check or native pass.

Keep phase A's entire existing-input prefix intact. On frozen field.rs, this includes prune7160 called at5988, source-owned numbering validation6011, collision preparation6014, old main/comment relationship work, old note and part allocation/copy, the actual comment allocator and reference publication, insertion/numbering at6974-7004 and all subsequent old note and marker publication before return. Preserve their relative order, actual results and Source operations in partial829b, including copied-story publication at6932, insertion/numbering at6986, scoped note publication at7081 and final marker processing before7106. These are actual publications into the unpublished candidate. They are provisional only for a current-operation owner that newly selected phase-B work subsequently requires changing. They are not skipped, deferred, simulated or rerun to reconstruct their results. The append boundary is after this complete mandatory old prefix, not merely after pruning or numbering. The conditional final consumer below runs before the importer returns to its existing caller. The outer candidate still reopens and commits only once.

Before destructive pruning, retain the actual existing `Arc<CT_Styles>`, optional `Arc<CT_Numbering>` and already available input storage/Source handles needed to recover original owner spelling. Retaining an Arc handle does not scan or read another owner. Keep the existing first-definition-per-style-ID rule. No whole-Document clone, fresh parse of the document, new owner lookup, package-wide scan, Source read/repeat/finish or new Source construction is permitted at this retention step. Old successful Source outputs remain owned by their original phase. Retaining original input does not authorize resetting the operation, replacing those outputs with a model or regenerating their lineage.

Phase A uses precisely its old dependency closure, original definition order and allocation/validation path. Record its actual completed maps and processed original definition identities. Phase B discovers and closes only the appended selected-owner note/comment dependencies, using the retained original definitions and the same existing helpers. Compute a delta by original style/abstract-numbering/numbering identity. Reuse every already processed identity and its actual result, including identity mappings. Do not revalidate or allocate an old definition just to populate a result. New definitions are processed in original source order. Shared old abstract numbering uses the old abstract map without reserving another ID.

New-owner-only parsing, lookups, graph checks, fallible Source operations and allocations execute after the old mandatory prefix. Earlier inert selection references can identify pending work, but deferring an error string does not justify performing its effectful Source operation early. An old mandatory style, relationship, bookmark, note or allocation failure must remain the actual first failure even when a newly selected owner is missing or malformed. Preserve the exact no-new-owner call sequence, including Source calls and existing errors, rather than invoking a second empty preparation pass.

### Concrete private helper seams

Keep all helpers and records in the existing field.rs/document.rs. The following shapes specify the bounded data and consumers, not a new public interface. Existing names may be retained where their arguments/results can be extended without duplicating implementations.

```rust
pub(crate) struct FragmentDependencyMaps {
    pub(crate) styles: BTreeMap<String, String>,
    pub(crate) abstract_numbering: HashMap<u32, u32>,
    pub(crate) numbering: HashMap<u32, u32>,
}
```

Each map is keyed by the original source definition identity. Entries retain actual completed results. The style map includes identities for processed unrenamed definitions so its domain also identifies completed selection. Keep nonidentity replacements separate when executing the unchanged old collision patch loop. Abstract and instance maps retain the two actual maps already computed by `remap_merged_numbering`, rather than recovering one from serialized output. This concrete result serves the existing phase-A importer and its phase-B delta consumer today. It is not retained document history or a generic dependency registry.

At field.rs:7420, separate the existing collision decision from its owner mutation sufficiently to retain the actual style result. The bounded planner has this concrete shape:

```rust
fn plan_fragment_style_collisions(
    destination: &Document,
    styles: &CT_Styles,
    numbering: Option<&CT_Numbering>,
    reuse_equivalent: bool,
    reuse_equivalent_numbering: bool,
    source_owned_numbering: bool,
    maps: &mut FragmentDependencyMaps,
) -> Result<BTreeMap<String, String>>;
```

It records processed identity and nonidentity results in `maps.styles`, returning only the new nonidentity replacements for the existing mutation seam. Its old consumer remains `import_fragment_content_with_state` at6014. Its appended consumer supplies only newly selected definitions plus the completed result. Preserve the old comparison rules at7442-7470 and suffix search7472-7481. Existing equivalent-numbering comparison may accept the concrete numbering model instead of a whole Document so the delta consumer does not construct a synthetic Document. Original styles, numbering and owner XML stay distinguishable from their mapped outputs.

The phase-A collision mutation retains its existing source/owner order and actual Source operations. Phase B applies dependency styles only to its new note/comment owners and new dependency definitions. It must not invoke the existing whole-note-part/all-comments patch loops7543-7610 a second time over phase-A outputs. Reuse the qualified `word_value_edits` and `apply_fragment_xml_edits` seams with explicit actual selected owners and their actual original Source/storage provenance. No second header discovery is introduced. Header/footer-only implicit style/numId repair remains F380.

At document.rs:53915-54091, expose the actual abstract and instance maps from `remap_merged_numbering` and factor its definition allocation/publication work from its body paragraph rewrite. A concrete internal definition helper has this bounded argument/result contract:

```rust
fn merge_fragment_numbering_definitions(
    &mut self,
    numbering: Option<&CT_Numbering>,
    styles: &CT_Styles,
    reuse_equivalent: bool,
    source_owned: bool,
    maps: &mut FragmentDependencyMaps,
) -> Result<()>;
```

Use the existing concrete CT type paths/imports. The helper retains the existing checked abstract/instance allocators, equivalence checks, style numId update and publication logic. Already mapped original identities skip allocation and publication. The phase-A wrapper `insert_document_fragment_content_staged` and its existing callers retain the exact `reserve_merge_bundles`, layout invalidation, style merge, body insertion and numbering order at53732-53778. Its body paragraph rewrite consumes the actual map produced by that call. Its return can carry the concrete maps for the field importer while unchanged callers consume only their existing numbering result. Do not add a forwarding-only wrapper.

The appended field consumer imports only delta definitions, without inserting or draining old body content again. Reuse the existing merge-bundle capacity/reservation and style graph validation with concrete delta style/numbering inputs instead of a fabricated Document. Keep phase A's existing `reserve_merge_bundles` and `merge_styles` behavior. Adapt their concrete input seam only as needed for the actual delta consumer. Validate and merge delta styles with their final mapped style/numbering references, while preserving existing equivalent-style and numbering rules. Same-document source-owned mode retains the real phase-A validation/map result and performs the equivalent existing validation only for new definitions at phase B. It cannot silently switch to ordinary copied numbering or model fallback.

### Actual owner handoff and conditional final publication

This revision deliberately amends the earlier strict one-publication schedule. A genuine required phase-A publication may precede discovery of a newly selected owner's final note/comment map. Preserve that actual old production and error boundary, then perform only the required new-owner-specific phase-B final production. Do not describe two actual productions as one or hide their Source cost. The final combined map still transforms original source-keyed values once, without cascading replacements through an already mapped value.

Carry a bounded operation-local pending-owner record beside the existing `stories`/`FragmentNoteCopy` collections, not a document cache, read certificate or generic copier. Its concrete facts are the actual source owning part and original owned storage, any already available original ScopedWordSource from this operation, the actual source StoryId/kind/owned ID when obtained, destination owning part, fresh-copy versus preexisting-reuse decision, actual phase-A bytes and Source when produced, and the own identity/marker/relationship results actually computed by phase A. Retain only existing handles before pruning. Inert unresolved relationship selections are not checked StoryIds. Resolve a newly required physical identity in phase B against the retained actual source storage and its owning relationship, before that delta's pruning/publication. Neither equal bytes nor a destination ordinal supplies source identity.

At the existing source preparation and copy seams, retain the actual original storage/Source before mutation and each actual produced output as it is returned. Keep original, phase-A and final coordinate frames distinct. For a header copied by the ordinary `copy_fragment_part` path at field.rs:8741, a stored Vec is an actual ordinary copy result, not evidence that a ScopedWordSource also exists. A scoped field is populated only from the actual corresponding producer/context, including the existing related-source handoff at document.rs:1535-1590. Do not create an input Source, reset the operation, coerce Some to None or serialize a model to manufacture missing original provenance.

Keep dependency-definition maps separate from final owner-transport maps. `FragmentDependencyMaps` contains only the source-keyed style, abstract and instance results defined above. The final consumer additionally retains the actual kind/owner-specific note maps, the actual `FragmentCommentImport` comment and paragraph maps, per-owning-part relationship maps and part-copy decisions, and each copied owner's own/cross-owner bookmark and other identity precedence. Phase B extends the completed result for new identities only. Do not infer a note map from a style result, use an rId without its owner, or recover any allocation from output text.

Expose the actual marker-family maps already built inside `fragment_marker_id_edits` at partial field.rs:8320-8419 along with its existing edits. Its old consumer applies the same returned edits in the same order. The final B consumer retains the actual old marker allocations rather than rerunning that allocator or recomputing them against changed occupancy. Preserve each result's original family/source-key association, actual input frame and produced output. This is an extension of the existing private result with two concrete consumers, not a validation certificate or another allocation mechanism.

The comments continuation uses the same actual allocation/publication loop and its completed `FragmentCommentImport`. Keep the fresh-call contract and empty early no-op unchanged. Factor the substantive loop only as needed for its fresh and appended consumers. For the appended selection, resolve and validate only the required new selection/edges through the existing ordinary graph policy, retain existing comment/paragraph mappings and skip their allocation/publication. New allocations follow the original definition order within the new delta, and new parents may use the already completed paragraph map. Keep the real comments-definition owner separate from the source main owner. There is no second independent old-graph allocation or regeneration of the completed record.

Distinguish final selection metadata from allocation chronology. Final `selected_comment_ids` lists the complete selected IDs in original source-definition order, using the retained actual definitions and final membership without rerunning a Source producer or allocator. Actual allocation chronology remains the completed A prefix followed by B's new delta order. A newly selected earlier source definition cannot reorder A's allocations. Preserve the actual A and B map results/observations rather than claiming that the final sorted selection metadata describes their allocation chronology. The empty fresh-call result still has no owner and empty maps/order.

The exact final consumer is the appended block inside `import_fragment_content_with_state`, after the current old prefix and before construction of its returned `ImportedFragmentContent` at partial field.rs:7106. It consumes the retained A result and pending owner records plus completed A/B definition and transport maps. For each affected newly imported owner, form the final qualified edit set from its actual original XML/source-key frame and combined maps, preserving the original own/cross-owner precedence. Use the existing `body_identity_edits`, `fragment_note_id_edits`, `word_value_edits`, `relationship_value_edits` and `apply_fragment_xml_edits` seams. Reuse the actual old identity/marker allocations. Bind all edit coordinates to the input used to derive them and preserve checked nonoverlap. Do not apply a whole combined map globally to A's produced bytes, replay an old producer to obtain its map, or run the old whole-note/all-comments mutation loops a second time.

A header already copied freshly by A can therefore receive its conditional final B output at the same new owning part. An existing host part reused by A cannot be changed behind its original users. If B's completed required transformation changes it, reserve/copy a fresh part through the existing owned allocator and copier, retaining the original source owner/part relationship. Allocate the necessary real relationship and repoint only the selected reference belonging to this operation's imported owner. Identify that reference from the recorded source-owner/relationship-to-actual-A-output correspondence and a checked current coordinate frame, never from an equal numeric rId, matching text or whole-host replacement. All original host users, part bytes and relationships remain unchanged.

Retain A's actual typed, XML and Source outputs. A required new relationship repoint uses the actual A parent output as the input to that narrow new edit, preserving A's already completed results. It is not a reapplication of the combined old identity maps. Only if this phase-B parent change affects returned typed content, consume the real final B source through the existing actual Source reader, or the existing ordinary parser in the actual ordinary mode, to obtain that final typed result. Do not repeat old body insertion/drain, merge-bundle preparation, style merging or numbering allocation. If the parent is unchanged, retain its actual A result without another read or production.

Scoped note publication uses the actual `publish_fragment_note_staged_in` result and updated `put_related_source` binding at document.rs:43958-44022. Scoped header publication must use its real current containing-owner/source handoff, such as the existing checked `template_publish_program_source` at55762 with its actual full-owner/range equality, and a genuinely produced B replacement from this same operation. Any B-specific current-owner preparation/read and composition is new declared transport work after A. It is not an old-source replay solely to reconstruct facts. No callability success is inferred from naming these methods. Matching original provenance, current owner geometry, lifetime and Source budget availability remain explicit implementation and native qualification boundaries. If a required real producer or source is unavailable, retain the actual first failure and leave that affected path pending, without a model fallback, forced None, new Source API/input role or invented certificate.

Every additional B compose/read/repeat/finish, output publication and retained storage lifetime counts as actual new-owner work under the existing operation and budgets. No original credit, resource limit, quota, public policy or role is renewed or increased. When no appended owner work requires a final update, return the actual A result without a second empty preparation/Source/publication pass. An A failure returns before B begins. A B failure discards the unpublished candidate and preserves its actual first cause. There is one outer reopen/commit and no provisional live-document or output-list publication.

### Single application and discriminating obligations

A static discriminator follows directly from frozen field.rs:7433-7441 and7472-7477. Destination style A conflicts with source A used by the old body. A newly selected header note uses a different original source style named AMerge1, absent from the old pruned closure. The old completed map must remain `A -> AMerge1`. Blindly unioning the new note before old preparation reserves AMerge1 early and incorrectly changes the old suffix to AMerge2. In the appended phase, the original source AMerge1 now conflicts with imported destination AMerge1 and maps to AMerge1Merge1. Replaying that new map globally would corrupt the old body's already transformed A reference.

For a newly selected owner, derive edits once from its actual original XML and Source provenance using the combined source-keyed map. Original A becomes AMerge1 and original AMerge1 becomes AMerge1Merge1 in one simultaneous edit set. Never apply the two substitutions successively to generated values. Leave unaffected old outputs unchanged. The only conditional updates to an A output are the affected current-operation final publications and narrowly owned parent-reference handoff explicitly defined above, with their additional work and first-error boundary retained. The same rule covers dependency definition references and numId mappings where a destination value is also another original source key. Retained input handles must survive the old helper's whole-part mutations. Equal bytes or an already transformed working part cannot substitute for original owner authority.

Within the existing32-row aggregate, extend the relevant N/X/G/S assertions conjunctively to cover this suffix/cascade discriminator, nonidentity numbering, an old/new shared abstract definition and an old first error competing with a new missing dependency. Inspect actual returned maps, old outputs and new saved/reopened physical owners. Bind the real old map prefix and final new targets, not only reference/definition equality after a mistaken common rename. Source-backed controls must use their actual Some context and real existing operation. Ordinary None controls retain their existing caller policy. S-NONE's qualified template publication setup remains unresolved under Q1125 and cannot be credited by a Generic None run, forced Source absence or synthetic producer. No absent private symbol or uncompiled test is semantic RED.

Add a concrete owner-transport collision within the same relevant32 rows: body root0 selects old reply1, destination comments0/1 make A allocate source0 to2 and source1 to3, while the selected header also contains a complete independent source comment3 first discovered in B. Retain the actual old map and allocation premises. Its final header must keep original reply1 mapped to3 and map original comment3 to its separately allocated new identity. Applying B's source3 replacement to A output would incorrectly redirect both. Bind both physical full111 graphs, definitions and parent linkage after save/reopen, not just an equality between two mistaken outputs. This is a required setup/actual-map discriminator, not a claim those allocations or admission already ran.

Include the safe-reuse partner where a preexisting equal header may be reused by A before a new dependency map exists, but B's required changed reference forces a fresh copy and only the imported parent reference is repointed. Check actual owning root/part namespace scope and original host users as well as source-backed Some context. Combine a genuine old mandatory failure with a new missing companion and require the original exact first Result before any B producer. Compare actual no-new-work Source call order and produced results against A, and retain the existing unknown raw bytes, qualified aliases and owner-local rId controls. These are conjunctive additions to existing relevant rows, with no removed/replaced case or extra test binary.

Revision2 closure disposition is pending independent assessment. Its intentional provisional/final schedule resolves the design direction for the reported contradiction only after that review and INT adoption. The style/numbering helper blocks, their map representation, public consumer/argument policy, HLD list, original32 labels, original acceptance rows and unrelated Q1126 disposition are unchanged. Source-backed callability is expressly not yet demonstrated. No affected implementation permission, new native result, LOCAL completion or final gate follows this author edit.

All32 labels and full predicates remain required. T-LEGACY-0's F341 provider domain, the unresolved S-NONE context, Q120, F374/F380/F381 provider barriers, all existing scoped/microscope/HLD obligations, immutable49 baselines and final sprint gates remain unchanged. This clarification adds no new test binary or Source observer and does not amend the separate E-LATE fixture. Actual source compatibility, affected contract review, runtime admission, RED/GREEN and final acceptance remain pending. INT must obtain a different independent review of this exact amendment before granting its affected implementation.


### Q-S961-INT-1126, F378 late-allocation fixture precondition

Register this new S96.1 test-precondition finding under F-X378. INT adopts independent report `.claude/reviews/F-X378-late-allocation-fixture-pass-1.md`, SHA6894cf1a8d91d2958ae2943a19289fd4d693b207e1f73ea515807500e3e22cb3, one defect and zero smells/nitpicks. The checked owner allocator is maximum-plus-one. The fixture instead adds MAX to an already opened host and saves through Document before reopening, permitting normalization of that nonpreserved relationship before the tested import. Actual baseline/partial imports unexpectedly succeeded, but neither observed the post-setup MAX. No product allocator failure is established.

Adopt direct original-package construction: first save the ordinary populated host, modify the resulting OPC package with the real MAX relationship/unchanged target/content type, serialize through existing package writer, then open normally. Assert actual main-owner MAX/type/target and normally scanned preserved membership before the same public import. No identifier mutation, forced error, mock, quota or product change. Preserve the source/header requiring fresh physical copy and complete atomicity checks. Require the exact existing owner-specific checked relationship-allocation error after the existing copy call, rather than a generic exhaustion substring. Corrected fixture admission, exact first error and rollback remain actual runtime obligations, not supplied by source review. Keep both old failed epochs and all32 gate.


## INT adoption of Q118 publication revision2, 2026-11-27

INT approves the affected revision2 contract after consuming actual independent contract2 `.claude/reviews/F-X378-Q118-two-phase-contract-pass-2.md`, SHA5d2d44b87529b78726257179bb4f14fb6faf73ccad3991749fe5150f513df073, zero defects/smells/nitpicks on planeee9c113. Its reviewer authored the unchanged earlier style/numbering block and explicitly excluded that block from this pass. The prior different reviewer independently assessed that preserved block without an additional finding in contract1 SHA1dfe25a4. The changed provisional/final handoff was authored by the implementing owner and reviewed by a different actual agent. Root authenticated all17 revision members and read the full narrow revision before adoption.

The intentional actual provisional-A and conditional new-owner final-B schedule supersedes the earlier incompatible final-publication timing only in its named domain. Preserve actual old results, source-keyed maps, original/A/final frames, old errors and the exact no-new-work path. Do not convert this approval into Source authority, reset/copy credits, model fallback, a quota change or a claim that the named scoped publisher already works. Actual type/borrow/owner/provenance/Source-budget compatibility remains required implementation evidence. Record a concrete unavailable producer before changing this bound.

The worker must acknowledge this adopted revision before affected implementation. Actual partial Source829b/fad80/7d0/21f0 has25of32rows passing, including the original General4 mapping RED/GREEN and corrected Q1126 exact late-error/rollback. Q118 discovery's remaining five rows, known T0/F341 and S-NONE context, direct Q118/Q120 observations, full LOCAL/mutants/HLD/scoped/independent implementation review/integration and all original final gates remain pending. No feature status, provider completion, dependency unblocking or final acceptance follows design adoption alone.


### Q-S961-INT-118, preserve the Native body-only caller exclusion

INT adopts independent early implementation report `.claude/reviews/F-X378-Q118-first-two-chunks-implementation-pass-1.md`, SHA84e36cc57f71c917e59bc6e9b49876b11ce2bf4da24f44b55e8c824b4108617b. Its one supported defect is the same Q118 caller-selection invariant, with zero smells/nitpicks and no new Q-ID. Frozen impl2 calls the late selected-owner closure unconditionally, although the actual public Native insert policy sets native_body_only and its old prefix excludes companions, notes and comments. The new traversal bypasses that exclusion. This is source-supported extra fallible work, not an executed public failure.

Keep new discovery and conditional continuation within the actual caller's selected-companion policy. Native body-only must retain its original excluded-companion results and avoid new companion parsing or Source work. Preserve approved General and real template discovery. Add a discriminating existing-carrier control using the real Native insert policy and relevant companion exclusion/first-result behavior, alongside General/template positives. Do not enable F374's future Native companion behavior or substitute Generic None evidence. Preserve frozen epochs, acknowledge this disposition, remediate separately and obtain affected independent review and actual source-bound qualification. Full32, direct returned results, T0/F341, S-NONE and all local/final gates remain pending.


### Q-S961-INT-118, existing scoped full-part B publication handoff

INT adopts bounded independent callability report `.claude/reviews/F-X378-Q118-scoped-header-publication-callability-pass-1.md`, SHA685168c7479395232a6365816286564e8c52e81c06690528ed1aa04fc461826c, with zero new findings. The existing private Document::template_publish_scalar_source is a substantive full-related-part publisher already used for full-part textbox edits. Its actual nonmain branch accepts a genuine produced B Source and checks the current A destination bytes only as a publication precondition. It does not require an A-produced header Source. Existing TemplateEvaluation operation, lineage and sources fields are crate-visible and supply the exact operands directly, without a new API, accessor or forwarding wrapper.

Use this existing handoff only for an actual new-owner B transformation after the complete A prefix. Produce the complete B part from retained ORIGINAL same-operation Source and original-key edits carrying actual completed A maps and new B results. Distinguish full-part Source coordinates from physical owner ranges and closure-inserted offsets. Preserve full root frames, declarations and unmodelled payload. Validate actual header/footer root and source owner, real source/destination part correspondence, owned fresh target and narrowly imported parent reference. A reused host part stays immutable until the approved fresh-copy/repoint establishes an owned target. Current bytes and matching names cannot create input authority.

Pass the same evaluation's actual operation, lineage and source map after ending incompatible borrows. Composition, repeat/finish and publication consume existing budgets as real additional B work. Preserve the no-new-B path without another producer pass and never replay A merely to recover Source. Genuine ORIGINAL SourceSome is still required. If unavailable, keep that scoped path pending and report the missing producer, with no new refusal, Source fabrication or fallback approved here. Actual type/borrow, admission, graph, Source-work and semantic qualification remain mandatory. All original Q118/Q120, full32, T0/F341, S-NONE and final gates remain unchanged.


### Q-S961-INT-1132, F378 obsolete marker freshening helper

Register this S96.1 source smell under F-X378. Actual routine check42033 returns0 with one dead-code warning for private freshen_fragment_marker_ids at field.rs:9691 in frozen impl6. A source-wide identifier inventory finds only its definition. Its work is now performed through the actual marker-edit/map consumers. No strict-Clippy failure or behavioral defect is claimed.

Remove only this unused private helper, preserving the live marker-edit/map implementation, all callers, allocation order and tests. No lint suppression, replacement wrapper or new test is needed for unreachable private code. Preserve the checked source epoch and use the already required fresh native build and eventual scoped/microscope gates to qualify the successor. No output delta or baseline change is intended.


### Q118/Q1125, full F378 microscope pass1 corrections

INT consumes independent full worker microscope1 in work/f-x378-codex, report `.claude/reviews/F-X378-working-microscope-pass-1.md`, SHAad3718ec343142deed819544ba439a786f2e313026ce2fe12a9460ed2c4d261a. Three supported defects, zero smells/nitpicks, remain under existing Q118 and Q1125. The sole review record stays in the worker for eventual preparation/integration. Native30/32 is partial, not a clean microscope or LOCAL gate.

For Q118 definition scope, retain the actual header/footer roster but drive F378's appended definition selection only from newly selected note/comment payloads. Header-only pStyle/numId import belongs to F380. Preserve existing phase-A maps and legitimate final map use. Add a header-only style/list discriminator alongside genuine new-note positives, without enabling F380 or dropping original source definitions needed by that later consumer.

For Q118 identity closure, allocate and retain actual own bookmark and other identity results for the entire newly selected note/comment closure before final cross-owner transport. Apply existing own-versus-cross precedence with original-key coordinates and kind/owner distinctions. Preserve phase-A maps without replay or global cascades. New notes must supply their real bookmark mapping to header and other selected references. Newly appended comments also require their own bookmark/control/drawing identity allocation, not merely paragraph/comment IDs or marker-family freshening. Add conjunctive copied-note/header-anchor and new-comment collision controls with actual saved/reopened definitions, target names and IDs. Resolve any affected earlier-owner handoff seam explicitly rather than patching already mapped strings blindly.

For existing Q1125, capture the real original typed ContentLocation from the document before rendering and require both formatter callbacks to equal it. Keep path, occurrence order, count and graph assertions. Agreement between two callbacks alone is insufficient. No product callback defect is inferred from the old weaker test.

Preserve the adopted partial829b phase-A schedule. The review retracted its preliminary Base-versus-partial marker-order concern and did not register it as a defect. Batch meaningful new controls and actual case RED/GREEN, remediate separately from the ended review and run another independent full pass until zero findings. Keep all32, T0/F341, S-NONE, missing-original-Source reachability, Source/no-new-work/first-error observations, meaningful mutants, strict/scoped/HLD/integration and final gates pending at their actual boundaries.


### Q118, original-occurrence handoff for earlier-owner references

INT adopts the bounded independently assessed old-A reference-to-new-B contract in `.claude/reviews/F-X378-Q118-old-owner-reference-handoff-contract-pass-1.md`, SHAef2dab19f67261b2db94fbce0931782b47f582bfed29be6a73b894485d4d3cce, zero defects, smells and nitpicks. This narrows the previous new-owner-only publication schedule solely for proven earlier-owner reference scalars. It does not authorize a second identity pass. Retain operation-local inert pre-first-reference-transform input, actual per-owner completed A bookmark maps, actual source/destination owner and clone correspondence, and final A output. Before complete A, retain only already available values and handles, with no new parser, fallible lookup or Source work.

After B name allocation, derive reference-only edits through the existing namespace-qualified local anchor, simple instruction and grouped complex instruction grammar. Prove the original/current logical reference kind, count, order, physical owner, real clone path and field-stack/carrier correspondence. Validate each current A logical value against the actual completed per-owner A result. For complex instructions compare the predicted concatenated instruction, since existing A mapping writes it into the first carrier and empties later carriers. Do not require original/current carrier byte equality. Apply B only to the original target newly owned by B and absent an earlier owning precedence. An original A target mapped to generated B must stay B while an original B target newly mapped to C becomes C, even when both current strings equal B. Never match by generated value, replay A or call the full identity mapper on A output.

Use real current fragment Source and conditional changed typed reread for main content, and genuine same-operation current full-part Source with checked owned destination for selected notes. Comments require correspondence through their actual allocated model clone and serialization. The private dirty-comments flush can produce Source but establishes no field-callable current full-comments ingress after shape changes. That precise scoped-comments producer and operands remain unproved and pending. No broad preparation solely to recover Source, bytes/model fallback, new Source role/API, new refusal, allocator replay, credit or quota reset is approved. Report an unavailable handoff explicitly rather than silently omitting affected references.

If new B names are empty, skip the new correspondence parser entirely. Otherwise count the actual bounded census even if no target matches. An empty edit set skips additional compose/read/repeat/finish/publication and typed reread. Preserve definitions, IDs, numbering, relationships, host and unselected owners. Add adversarial main and selected-note/comment original-A/generated-B versus original-B/new-C controls, own precedence, repeated occurrences, simple/split-complex instruction preservation and namespace/id-over-anchor cases in the existing test entrypoint. Retain actual first-error and no-new-B sequencing obligations. The worker must acknowledge this adopted contract before affected implementation. Current milestone's three genuine regression repairs pass, but full32 still has T-LEGACY-0 and S-NONE failures. Scoped-comments ingress, actual implementation and Source-work qualification, meaningful mutants, full microscope/scoped/integration, provider completion and all final gates remain pending.


### Q-S961-INT-1134, F378 REF note-copy constructor completeness

Register this S96.1 source finding under F-X378. Root actual native77518 on frozen field13343e2e stops after its sole LIB child with E0063 at field.rs:19449. The production prepare_ref_note_copy constructor lacks source_part, source_id and destination_id added to FragmentNoteCopy. This is not a cfg-test initializer. Catalogue and body are unvisited, with no semantic successor credit. Preserve the failed source, exact compiler output and source guards.

Complete this existing constructor from its actual source_part, old_id and selected or allocated destination id, preserving the REF helper's existing validation, identity allocation, error order and returned XML. Do not invent placeholder identity values, Source authority or a new API. Inventory every initializer for the extended carrier before freezing the narrow correction. Qualify it with the already required fresh compile and focused regressions, retaining the separate same-Q118 reference compatibility finding and every provider/final gate. No output delta or hash baseline change is intended.


### Q118, retain unrelated partial complex-field input during reference transport

INT adopts independent bounded implementation review in the F378 worker, `.claude/reviews/F-X378-old-reference-implementation-pass-1.md`, SHA5b73fb3a51eebc3ac4ac97cd8919967e08bf9a0051c9be5c53451f3f55ad41c3. Its compatibility defect remains under existing Q118, with Q1134 separately registered for the missing production constructor fields. Zero smells and nitpicks are recorded. The sole review stays in the worker for eventual integration.

Frozen field13343e2e adds a census EOF refusal whenever a complex-field stack remains pending. Any new B bookmark name invokes that census before reference relevance is known. Existing A identity traversal and the lower projector preserve unmatched retained markers rather than imposing this complete-field admission condition. An unrelated incomplete field can therefore gain a new operation refusal without any required B edit. This is a supported static compatibility defect, with no executed partial-field RED yet. Actual successor77518 stopped at LIB E0063, leaving catalogue and body unvisited.

Preserve and compare actual unmatched-tail and field-stack correspondence without editing it as a completed reference. Keep completed-reference owner/path/kind/order, actual A logical prediction, carrier checks and all original-key controls. Do not reject partial input earlier, fabricate model data or delete the correspondence policy globally. Add a normally admitted partial-marker owner with an unrelated new B name and preserve its source/no-edit behavior. Batch that discriminator with the mechanical Q1134 constructor repair to establish its actual first frontier, then remediate in a distinct source phase and qualify the unchanged control. Preserve prior original-occurrence RED, exact compile failure, scoped-comments and old-note Source boundaries, full32 provider failures and all original gates. No new Source authority or public refusal policy is approved.


### Q118, return appended note allocations to template program preparation

INT adopts independent F378 qualification report `.claude/reviews/F-X378-old-note-Some-qualification-pass-1.md` in the worker, SHA2ac1f258bddb24d6cf8093ebd90b9501fbf3d62b914b88a0c2ad492148d25045. It records one existing Q118 implementation handoff defect, zero fixture/observer defects, smells and nitpicks. The new public versioned-render attempt uses a final normal reader after all input construction. Its actual final expanded-program lookup returns the prepared-source provenance error. Public success and Source/publication/graph assertions are unvisited. This late error does not prove every internal old-note publication was unexecuted. The current aggregate is29/32, retaining prior ordinary controls and the two earlier failures.

The A path records each actual copied-note allocation in note_copy_sources. The B path allocates and publishes newly selected normal notes but omits that existing return record. Template preparation consumes precisely this allocation batch to bind copied note programs, so the expanded B endnote is missing its genuine origin handoff. Fix that shared invariant for both Footnote and Endnote, using the already retained actual kind, original part/id and allocated destination part/id. Append each existing tuple once immediately after successful B publication. Preserve A ordering, actual owner deduplication and every existing error boundary. No parser, Source operation, API, role, allowance, replay, new refusal or model fallback is added. No-B and Native-body-only paths stay unchanged.

Existing header records already use their actual handoff. Comment programs are deliberately excluded from this template-note consumer, so adding Comment tuples would be incorrect. Keep scoped-comments current-producer debt separate. Freeze the bounded source fix and qualify the unchanged public fixture after independent affected assessment. Require actual public success, nonempty earlier-note edits, real current/published Source bindings and allocated identities, and both copied/original saved graphs before SourceSome credit. Full32, public None, T0/F341, meaningful mutants, no-new-work/source/strict/scoped/integration and all final gates remain pending.


## Proposed production Bytes continuation closure, 2026-11-28

NONAUTHORITATIVE until INT adoption after independent affected contract review. Proposal1 and its D1 review remain unchanged. The original A378-4/A378-9, all32, public surfaces and final gates are retained.

## Actual consumer and corrected placement

The actual production consumer is Document::template_import_repeated_blocks at document.rs:55968. It already owns the live evaluation. Production replay selects Bytes at template.rs:2033 and calls this method at :2035. The existing S-NONE helper also calls the same method at :6192. The method's Bytes arm constructs the real fragment, invokes ordinary import with actual None at document.rs:56078 and runs ordinary preparation at :56112. The missing current-comments publication handoff therefore belongs in this actual method, not only in its cfg(test) caller.

Withdraw proposal1's cfg(test)-only placement and visibility change. Both the production method and existing set_story_source_xml_in are in document.rs, so this correction requires no visibility change, new helper, API, module, parameter or production bypass flag. The existing Source-selection arm remains exact. Bytes selection and actual None importer input remain exact. The returned imported program.source remains None. Nothing forces or overwrites the parent program's source.

## Concrete production sequence and guard

At method ingress, after determining scoped from the actual selection variant and before any existing ordinary factory/import/preparation can change the package, retain only for Bytes the existing comments part name and actual current package Arc, if present. This is an O(1) identity snapshot plus normal name/Arc storage. It is not a source read, model scan or new ownership certificate. Do not touch the Source arm or allocate a comments part to take this snapshot.

Execute the entire old method prefix in its existing order: identity allocation, fragment construction, ordinary None-input import, identity-state restoration, ordinary prepare, current/copied-story drawing claims, imported-program parsing and table-row shell checks. Preserve every original Result and first error. Resolve the current table-row versus normal return value into a local using those same validated values, then run the following coupling before returning it. Do not move new fallible writer work before an old mandatory check or return the imported program before its required coupling completes.

For Bytes only, compare the actual current comments part/name/Arc with the ingress snapshot. No current comments model/part means no comments handoff. An unchanged name and identical current Arc means no new publication and no handoff. Both cases perform no new comments writer, reader, repeat/finish, allocation of identities or Source operation. Preserve their existing later errors. In particular do not use this hook to repair an unrelated source binding already absent before the import.

If a real comments part/model now exists and its current published Arc is newly created or replaced by this method's ordinary prefix, perform exactly one required full-part handoff. A replaced Arc with equal bytes still needs a real current producer, not rebinding the old source by byte equality. Bind the actual model, resolved part name and current bytes. Missing/inconsistent publication after an admitted comments-producing prefix is a real failure, not permission to fabricate a part or skip the handoff.

Use these actual existing callables and operands:

1. Borrow the current CT_Comments and use evaluation.lineage.comments_writer_inputs(comments).unwrap_or_default(), the same actual origin selection as the existing scoped emitter at document.rs:34759. Do not construct substitute text/Field/raw origin pairs.
2. Call evaluation.operation.source_model_comments(comments, &inputs.texts, &inputs.fields, &inputs.raw), lower document.rs:7227. This validates actual origins and the writer, performs actual Field work and writes the complete comments model with existing write_xml_in/w14 closure. Its successful returned source is the actual producer authority.
3. Call that operation's repeat_source and finish_source. Require complete emitted bytes equal the current ordinary-published comments bytes. Byte equality is only the additional exact-publication selection predicate. It is never the source authority. Do not strip declarations, normalize a mismatch, substitute another producer or use arbitrary raw XML as a new Source.
4. End the model/input borrows, construct the existing TemplateMainWriter from the same evaluation's operation, lineage and sources, and call set_story_source_xml_in(self, &part, emitted_bytes, Some((&mut writer, produced_source))). Its signature/body remain unchanged. The existing comments branch at document.rs:19038 actually reads that source, installs the current model/bytes, records comments_reader_source and binds the installed Arc at :19079-19084. Keep its paragraph-publication reconciliation and errors. Do not assign reader/source maps manually.
5. Return the already validated imported program, whose source remains None. The caller then performs its existing canonical_root_base and owner publication through the same evaluation. Strict comments refresh at :35103 remains untouched and requires the genuine current producer. All public document commitment remains after successful final staged reopen.

Ordinary CT_Comments::to_xml at lower comments.rs:176 and scoped source_model_comments use the same writer/root closure. Existing substantive comments test at document.rs:115480 checks ordinary/scoped bytes and actual reader handback at :115560. This is current callable evidence, not an actual F378 positive or a guarantee that a later fixture mismatch may be ignored.

## No-new-B, no-comments and error/work contract

All existing B-suffix discovery, correspondence, allocation, mutation and no-new-B early exits remain exact. This hook neither replays A nor scans B a second time. It has no work when no current comments exist or the ordinary prefix kept the exact current part/Arc. It does not invoke an optional parser to decide that metadata predicate.

If A itself actually published new comments during a Bytes import, the current-comments coupling is required even when the later B suffix is empty. That real work cannot honestly be called zero merely because B is empty. Count it separately from B's unchanged no-new-work path. This explicit addition is part of the proposed contract and must be independently adopted before implementation, not hidden in a test or waived from resource accounting.

The changed-publication case incurs one complete model emission with actual writer/origin/Field validation, repeat/finish output, one scoped comments read/publication, source-map storage and current model installation. It has no new budget allowance, quota, free read or original-input credit. Existing checked work and errors remain real. New handoff failures occur only after the entire old callee prefix succeeded and before its successful return. Earlier import/allocation/prepare/drawing/program errors stay first. A Source input, no-comments input and unchanged-comments input do not acquire these new handoff errors.

Old caller-held/public input atomicity and final commit boundaries stay unchanged. The accepted support repair couples newly ordinary-published comments to the same evaluation, rather than swallowing the existing guard or claiming public None reachability. Unknown/raw payload and selected identities remain subject to complete byte parity plus original full graph/part/refusal assertions. A changed identity or payload is not allowed to hide behind common remapping of an expected value.

## Same-callee qualification and strict negative

S-NONE must exercise this actual production Bytes arm with its real None importer input and returned source=None, then execute every original actual-parent publication/save/reopen and graph predicate. No test-only writer handoff may surround the call. Keep all original32 labels, expected counts/graphs, actual roster/maps, excluded final section, old users/payload and public T routes. S-SOME and the other rows retain their existing policy.

Retain a fresh genuine uncoupled negative through the existing substantive scoped_template_comments_dirty_refresh_and_fragment_reader_keep_actual_fields_and_text test at document.rs:115480. Its ordinary clone already performs real ordinary comments emission at :115549 and therefore owns a newly published Arc without the original writer binding. Use a fresh clone of that ordinary-published state and the existing original operation/lineage with its actual unpaired sources to call refresh_related_story_caches_in(Some writer). Require the exact existing lost-source error, unchanged package/relationship/comments state and no public commit. Do not remove a map entry, force a source=None field or use a production disable flag. Discard this failed clone/context before the test's existing independent positive writer/readback path. This is an additional conjunct in an existing test, not a replacement for S-NONE positive coverage.

The first future bounded composed batch can therefore share one lib artifact for the exact32-row selector and this one existing comments test: one build, two exact catalogues, two bodies. Preserve real first frontiers and no automatic101 credit. No new test binary/controller is required. Root grants execution separately after review/source freeze. Meaningful later sensitivity must omit this actual production handoff and fail S-NONE at its source guard, with exact restoration, rather than mutate only a fixture.

## Exact contract correction and remaining origin fact

The accepted consumer at canonical F378 line81, A378-4 at :113 and adopted S-row setup at :255-259 require the actual template Bytes continuation, not merely a test-only repaired context. Proposal1's placement failed that correspondence. This revision keeps that production consumer and adds the real same-callee handoff needed to satisfy its contract. A378-9 retains the complete LOCAL gate. No row/refusal/public surface is deleted or an Err counted GREEN.

Actual None passed to the shared importer is preserved and tested. Genuine public current-program-source absence remains separately unobserved. The census's exact main-opening-record/related-current-Arc predicates, and the distinction between bytes-backed Source and None, remain recorded. This production-callee closure does not invent a public producer or prove global unreachability. If the adopted contract separately requires a public absent-program-source origin witness, retain that named proof requirement until an actual input/caller is established. No LOCAL conjunct is silently transferred to final debt by this author proposal.

F341's integrated bac288b96dca1f793d59a54e23a190671388f69f independently addresses T0. No part of it is applied to this dirty worker here. Reconcile only its real current mechanism under a later source grant, preserve all failed epochs, and freeze exact composed identities before the proposed32-row/comments batch. Full source/refusal/mutant/scoped/HLD/microscope/integration and final installed/schema/Word/hash/resource gates remain mandatory. This proposal is ready for a different independent contract assessment, not approved or implemented.


INT adoption, 2026-11-28: Root adopts the exact production Bytes continuation revision above after independent affected contract pass2 SHA0368c0fc7c003c16d05c390f3212e1120eccb7c0d3f2ee166061072b722e666c reached zero defects, smells and nitpicks. Its proposal-stage wording remains historical. The sole plan stays approved. A378-4 and the finite LOCAL roster require the actual Source and Bytes callees and their real parent continuation. They do not manufacture a public absent-program-source origin witness. That separate origin fact remains unobserved, with no global unreachability claim or waiver of a separately applicable requirement. All32 predicates, the genuine uncoupled negative, work/error controls, F341 composition, sensitivity, scoped/microscope/integration and final riders remain required before their respective credit. No product outcome or provider completion follows this design adoption.


INT test-gate adoption, 2026-11-29: Q1324 requires the active opaque-reference and known-original/current-opaque logical-correspondence controls specified in working microscope pass2. This is a tests-only closure of the existing unsupported-reference policy. All production, supported Source5 GREEN, original tests, LOCAL and final riders remain intact. Direct callee observations do not establish public admission.


INT test-gate adoption, 2026-11-29: Q1328 adds a genuine relationship-free equivalent header/footer leaf discriminator for the existing late-map fresh-owner contract. Actual Source6 M05 survived all32 rows because the equal-header fixture has its own relationship and is already copied by the old phase. Preserve that actual survivor and the original U rows. Added coverage must prove real leaf eligibility, distinct old users, required final map, fresh final owner/repoint and exact saved/reopened graphs. No new product behavior or Source authority is selected.


INT test-gate adoption, 2026-11-29: Q1332 adds the old-bookmark versus mandatory-main-relationship first-cause discriminator. Existing old/new-note competitors remain unchanged. Preserve actual Source6 M07 all32 survivor and use the same exact old identity-guard relocation only after a fresh fixed baseline and independent test review. No product or Source policy changes.


## Q-S961-INT-1343, F-X378 comments observation strict lint

Actual Source8 formatting passes, then changed-crate strict lint stops101 on eight collapsible_if diagnostics in the new test-only comments work observations at document.rs:19099,19108,56596,56610,56619,56628,56637,56646. Root adopts the equivalent let-chain form at these eight closures only. Preserve counter conditions, increments, actual call sites, runtime fixture expectations and production bytes. Preserve the failed Source8 epoch. Independent affected review and fresh strict checks precede Native qualification. The existing S96.1 F-X378 story owns this finding.


## Q-S961-INT-1347, F-X378 foreign leaf assertion namespace

Actual Source9 Native leaf BODY2 stops101 at document.rs:63502 after genuine relationship-free initial reuse and the no-edit graph checks are reached. The new foreign q:commentReference assertion incorrectly calls f378_attributes, which always filters element namespaces to Word at document.rs:61539. Its foreign attribute-URI operand does not change that element filter. Root adopts an explicit namespace-aware foreign-element and foreign-attribute census confined to the new test block. Preserve the existing Word helper, foreign777 literal, exact qualified and opaque expectations, production and all other test bodies. The first no-edit cell and later map/footer cells require fresh actual qualification after correction. The existing S96.1 F-X378 story owns this finding.


## Q-S961-INT-1356, F-X378 integration append and duplicate test blocks

The normal squash integration reports a Python test append conflict and auto-merges duplicate already integrated F359 and F390 test blocks into field.rs and document.rs. Root preserves the entire existing Python file as an exact prefix and resolves to the already reviewed Source10 append. Each exact old F359/F390 block occurs once in original Root and tested Source10, twice in the automatic candidate. Removing only the redundant copy recovers each complete tested file byte for byte, retaining every existing test exactly once. All355 resulting crate inputs now equal tested Source10. Root adopts this bounded reconciliation, preserving conflict/automatic before-images and requiring independent integration review before commit. No new production behavior, source authority, test oracle or final acceptance is claimed. The existing S96.1 F-X378 story owns this integration finding.


## Genuine LOCAL provider implementation checkpoint

Root records provider implementation completion after integrated source 0b79dc04480bf7919bfd0290cc531d7f16d4796a exactly matches all355 Source10 crate inputs. Full working pass3 and actual integration reconciliation are clean. Native LOCAL32, leaf4, exact first causes and atomicity, real comments-work4, active opaque correspondence, strict uncoupled controls, meaningful source-restored sensitivities and applicable scoped strict/prose/adapter checks pass under their retained actual source identities. Reviewed-state policy passes256 tests with2 skipped. This is the explicitly approved Native provider gate for F374/F380/F381, not final feature acceptance.

The plan remains approved. Actual installed Python and exact same-package Native, original General/Python/rich/template composition, typing, SDK/schema, Word, Source/resource/F286, immutable49 hashes, packaging/WASM/CLI, hosted CI, three-host SemVer, full verification and sprint review remain pending. The unobserved public absent-program-source origin is not manufactured or waived. No AS_BUILT or SPRINT_TRACKER delivery entry is written. Consumers remain unclaimed at this record and must inherit the actual integration commit as an ancestor of their recorded Base before implementation. Five dirty carried worker HLD files and the worker branch remain preserved.
