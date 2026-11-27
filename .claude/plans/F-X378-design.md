# F-X378, Remap note and comment references in copied fragment stories

**Status**: approved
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

Retain copied selected stories until final note/comment maps exist. Join each story's current own bookmark/other identity map with the existing cross-owner map using F318's existing precedence. Then apply the final note/comment map to its actual transported XML as well as the already supported main/note/comment owners. Preserve source order, qualified aliases, reference-run attributes, all unknown retained payload and existing identity/relationship edits. No whole-element rewrite or two cascading applications of the same map. Header/footer implicit pStyle/numId repair is F380, not this final note/comment map.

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
| Template byte fallback | same method, actual TemplateFragmentSelection::Bytes, :54152 None input | S-NONE, no assumption that Generic None alone proves this template caller |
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

- [ ] Root adopts this proposed sole plan and explicit finite provider gate after independent clean contract review.
- [ ] Recheck current Source/policies/overlapping workers and claim normally. Acknowledge current contract before Source grant.
- [ ] Freeze all32Native rows and actual Base fixture/admission/error provenance, then tests-only predecessor discriminator.
- [ ] Repair existing selected-owner discovery and final maps without new public Source/graph machinery or unrelated style/modern policy.
- [ ] Prove old first-error/allocation prefixes, Some/None context, actual owned output and unchanged reused owners.
- [ ] Execute fixed LOCAL, meaningful source-restored mutants and scoped gates under separate grants.
- [ ] Complete HLD intent and independent implementation review, integrate and record genuine provider checkpoint for F374.
- [ ] Execute actual installed Python and all final acceptance at scheduled boundary. No final completion from prefix.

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
