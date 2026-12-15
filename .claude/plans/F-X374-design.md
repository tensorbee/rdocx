# F-X374, Preserve companion ownership in Native document insertion

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: F-X378, F-X380
**Test gate**: regression

Revised draft under the explicit INT design-only grant, addressing independent contract1 D1/Q-S961-INT-116 through the concrete F378 provider. The initial preparation Base was `47e9b5af94f0f51a2b4dec88bcf95ea051f36cb2`, branch sprint/s96.1. F378 now has an actual independently clean contract1, with INT approval and actual LOCAL implementation/integration still pending at this revision. Root also adopts the concrete F380 selected H/F style/list provider edge under Q110/Q118 and will reconcile its sole provider contract/registration after its ongoing independent pass. This sole plan remains draft. No approval, Source, runtime, policy, status or completion follows. Reauthenticate actual integrated providers/current source before implementation.

## Problem

PR448 discloses Native document insertion that copies body comment markers and note references without their owning definitions. The source proof remains current: `Document::insert_document` at document.rs:51852-51881 selects native_body_only, disabling companion discovery/import at field.rs:5982-5999,6165-6168,6858-6866. `append` and `append_with_break` use append_document_content at document.rs:51926-51937, which clones body and merges styles/numbering but no companions. The ownership validator rejects the result at comments.rs:4350-4367. This is source dataflow proof, not a newly executed reproduction. F287's note comparison repair does not own these consumers.

The immutable PR intake is `.claude/scratch/S96.1-github-intake-20261116-1/PR448-mapping`, manifest `d9d154ab6a96397174868ab0d102cbef3d32dd58207dd5a1c806b22f9b2e7eeb`. HANDOVER and all72 matrix rows were read. F374 owns N1/N2/N3, not PR448's alternative comment-movement cardinalities, cell consumption, comparison output or timing. PR head is77c101edd5a8394daf9a993aaa0154285cdb7e4d. Its reported executions are historical contributor assertions, not F374 evidence.

## Spec reference

- HLD03 architecture:3295, shared fragment import, effective defaults, body authority and Native versus Python policy.
- HLD04 OPC:2174-2238, staged owned dependencies, related-part identities, preserved unknown payload and rich-merge distinctions.
- HLD10 bindings:5203, Native/Python insertion, numbering, empty insertion, infallible expect and held-view publication. Native facade stability and rich merge remain distinct.
- HLD12 testing: Composition, source/producer provenance, schema/native evidence and unchanged final installed/hash union. Self-authored reopen is structural regression, not Word qualification.
- HLD14:10104, F374/Q-S961-INT-110. WORKFLOW acceptance contracts and canonical design closure apply.

## Approach

Use the existing selected-body fragment importer for these three Native consumers after its concrete F378 and F380 providers are actually completed/integrated. Do not create another companion copier, parser, graph registry, module, public method, trait, generic or feature flag. Stop selecting the old body-only policy. Keep ordinary General/Python and rich caller policies distinct. Neither provider is assumed implemented from its clean design review, and this story does not silently repair the shared producers.

Public signatures remain exactly:

- `Document::insert_document(&mut self, index: usize, other: &Document) -> ()`.
- `Document::append(&mut self, other: &Document) -> ()`.
- `Document::append_with_break(&mut self, other: &Document, break_type: SectionBreak) -> ()`.
- `Document::import_fragment(&mut self, destination: &ContentLocation, fragment: &DocumentFragment, policy: FragmentConflictPolicy) -> Result<()>` remains unchanged.
- Python `Document.insert_document(other, *, at, policy=None) -> None` continues its current binding validation, candidate preparation and publication. No Python append or new CLI/WASM entry point is selected.

### Preserve the two existing style contracts

Native insert already uses for_insert_document's effective-font/default materialization, equivalent style reuse and distinct list instances. Enable its current full importer dependency closure while retaining that policy. Replace the private native_body_only flag/accessor and its skip branches rather than retain a switch that can publish dangling identities. No public constructor's signature or Default behavior changes.

Append has a different established style contract. merge_fragment_styles at current document.rs:54339 keeps a destination same-ID definition, adds absent source definitions and validates the combined graph. Tests at :92554-92695 require bundle exhaustion and conflicting merged graphs to panic before publication, while insert can rename and succeed. Do not replace append with a call that silently adopts insert's style renaming or effective-default materialization.

Replace that private field with one private enum `FragmentImportCaller { General, NativeInsert, NativeAppend }` in the existing document.rs module. All public constructors select General. Existing private `for_native_insert_document` selects NativeInsert while retaining for_insert_document defaults. New private `for_native_append() -> Self` selects NativeAppend, equivalent related-part reuse and numbering reuse=false, with preserve_source_effective_defaults=false. NativeAppend has the two actual append consumers, NativeInsert has the existing insertion consumer, and General has the existing generic/Python/rich consumers. This names three actual caller states instead of independent booleans whose combinations would have no consumer. Inside the shared importer, choose existing merge_fragment_styles instead of remap_fragment_style_collisions only for NativeAppend. The existing merge_fragment_styles is already pub(crate), so no wrapper or visibility change is needed. NativeAppend changes style admission/remapping. The two Native caller modes also select the explicit owned-comment admission below. Dependency discovery, supported relationship closure, external-relationship acceptance and resource limits remain the current importer mechanisms. Public policy setters preserve this private caller state but cannot select a Native caller mode. No second importer or duplicated closure loop is allowed.

Direct source run/pPr formatting stays source content. Under legacy append, a same-ID style reference in newly imported companions resolves through the same destination-wins style graph as the appended body. This is the explicit append style policy, not a promise to materialize source-effective companion fonts. Native insert retains its stronger existing body-font contract. Source comment metadata and direct opaque payload are preserved independently of style-definition selection.

### Concrete staged flow

Keep append_document_content's existing private signature `(&mut self, other: &Document) -> Result<()>`, which has two actual consumers. Replace its nonempty raw-body extension with selection and full import. It still performs reserve_fragment_dependency_bundles, invalidate_layout and merge_fragment_styles in their original order before new source/closure work. This preserves old mandatory append bundle/style refusal priority. For an empty source, retain its old numbering merge and return path, including style/numbering side effects on the unpublished candidate. Do not call DocumentFragment::from_range on an empty range.

For nonempty append, select the source's direct body start through its body end with `DocumentFragment::from_range(other, start, end, false)`. Resolve the candidate's body-end ContentLocation and call its existing import_fragment with for_native_append. The importer stages its own private candidate and reopens before its assign-back. That internal candidate assignment is not publication to the caller. The outer public append commits once after all success, retaining its `expect("document append preflight failed")`. append_with_break retains its existing one section-break paragraph construction and `expect("document append-with-break preflight failed")`, with the break and imported body in the same outer candidate. A failure must not publish the break.

Native insert retains empty early return, source preflight before destination resolution, index.min(content_count()), selected source direct body range, include_final_section_properties=false, and its existing distinct source/destination/import expect messages. Retain the existing private for_native_insert_document(None) call, whose NativeInsert mode now enables full closure and the bounded owned-graph admission below. No new common forwarding wrapper is needed. append's existing helper does selection/preflight and is not a new wrapper.

The common import stages at document.rs:40776-40826 retain destination flush, source owner/boundary proof, import_content_staged, companion preparation, owner refresh when needed, source insertion, reopen and final commit. Never append related stories as additional body paragraphs. Source terminal body sectPr stays excluded. An internal selected section-owning paragraph retains its existing graph dependencies and placement rules. append_with_break's explicit break type remains NextPage/Continuous/EvenPage/OddPage with the old section defaults.

### Exact closure and preserved boundaries

Use the existing import_document_fragment_content wrapper at field.rs:5615-5650 and import_fragment_content_with_state at :5843 onward. The wrapper allows its supported external relationships. Rich import_rich_fragment at :5596 retains allow_external_relationships=false and is not retargeted. Do not globally loosen or tighten that policy.

| Selected source state | Selected dependency and identity behavior | Unsupported or excluded state |
|---|---|---|
| One ordinary complete comment root | Selected marker/reference IDs select existing definitions and owning comments relationship. Allocate destination comment/paragraph IDs and rewrite corresponding selected references | Missing or ambiguous definition, invalid ownership or allocation exhaustion refuses before public commit |
| Root, sibling replies, transitive reply | Existing selected_fragment_comment_ids at comments.rs:2472-2517 follows parent paragraph links downward, preserving parent/resolved/author/initials/date and opaque per-comment payload through remaps | No numeric-ID parent inference, guessed ancestor, newly authored markers or blanket full-range requirement |
| Imported descendant [0,0,0], [0,0,1], [1,1,0], [1,1,1] | Keep F292's accepted cardinalities. Selection of the thread brings its markerless descendants and definitions, without inventing physical atoms. Keep root/reply graph after remap | Duplicate, mismatched, reversed, cyclic, cross-owner or otherwise unproved selected ownership stays an atomic refusal under actual existing ownership rules |
| Normal footnote/endnote referenced from selected body, cell, textbox or selected H/F | Consume F378's actual selected-owner roster and repaired discovery/final-note maps at the existing field.rs:8164/:6165-6348 seams. Preserve actual source StoryId/part/context, kind-specific allocated IDs and every transported selected occurrence | Missing note owner, invalid note ID or unresolved owned relationship refuses. No remapping by source physical index or assumed fixed part name. The current unrepaired main-only discovery is not credited |
| Repeated note use, note-to-note and comment-to-note dependencies | Existing seen sets terminate discovery by owned kind/ID, one copy per selected owner and deterministic maps. Note/reference IDs follow the same map through copied companions | No fabricated empty note, no copying every definition merely because its part exists |
| Referenced picture/chart/hyperlink, internal section header/footer, nested relationship descendants or supported binding store | Consume existing authenticated closure/F318/F319 plus F378's actual final note/comment maps on copied selected H/F. F380 supplies selected H/F-only style/list selection and final maps. Keep actual part-local relationship authority and final-map-aware reuse/fresh-copy decisions | No second closure, implicit provider repair, new relationship type, content-control grammar, root-metadata interpretation, custom XML parser or external policy |
| Optional modern comment companions | The current graph reader owns commentsIds/commentsExtensible at comments.rs:4242-4333, while current transport installs only comments/commentsExtended. F381 separately proposes General modern preservation, still unimplemented. NativeInsert/NativeAppend intentionally refuse selected modern entries even after that General provider later exists. Existing destination entries and unrelated source entries remain untouched | This is a chosen bounded Native transport policy, not a claim that modern General inputs already refuse or survive. No F381 dependency or Native modern Source/transport promise is selected. Actual selected-present negative, unrelated-present positive and absent positive controls remain required |
| Foreign XML and namespace aliases inside supported selected owners | Retain payload and only existing namespace/identity/relationship edits. Verify lexical payload outside explicitly changed attributes and required namespace closure | If current importer cannot preserve selected opaque ownership, refuse before public commit. Do not drop unknown payload or claim all arbitrary OOXML is supported |
| Unselected comments, notes, headers, footers or other stories | Do not add unrelated body text or copy unreferenced story definitions. Existing destination owners remain exact | A source package containing a part is not authority to copy all of it. Unknown unselected part-root payload is not selected content |

### Native comment admission is a deliberate caller distinction

Current shared `validate_fragment_identity_ownership` at field.rs:15964-15997 requires each present comment's three counts to equal[1,1,1]. Calls at :5996 and :6777 therefore reject imported point/pair descendants even though F292's graph reader accepts them. Enabling closure alone does not satisfy A374-3. Keep that strict General policy for generic/Python/rich consumers. Do not claim the unchanged Python route accepts partial imported anchors.

For NativeInsert/NativeAppend only, add one substantive bounded private method in existing comments.rs, `pub(crate) fn validate_native_document_fragment_comments(&self, selected_sources: &[(StoryId, Vec<u8>)]) -> Result<()>`. Its self is the prepared unpublished source fragment. Both Native modes call it in the existing shared importer after complete selected closure discovery and before public commit or any prospective F381 modern transport. Build the argument as a bounded projection of F378's actual returned owner roster, retaining its source StoryId/part/XML/context in the importer rather than rediscovering stories. The method's tuple slice is selected content input, not proof of Source read credit. Use existing CommentAnchorRead/owned graph/project machinery, not a new parser or numeric-ID graph. The union contains selected body, notes/comments and every actually selected H/F, including an owner provisionally considered for equivalent reuse. Never infer it from copied_stories, which currently contains fresh destination names only. Do not copy another story to make proof succeed. Seed IDs from actual qualified atoms, select complete descendant definitions, require needed parents inside the selected closure and prove the actual source graph. Reject selected commentsIds/commentsExtensible entries or untransportable selected root opaque ownership with `Error::Other("native document fragment selected comment companion is unsupported: {relationship}")` naming the actual relationship. Namespace declarations, unrelated unselected entries and an unchanged destination modern graph alone are not that refusal. Keep all four accepted descendant cardinalities and metadata. A markerless descendant contributes definitions only, never invented atoms or durable IDs.

Also compare the complete physical qualified marker inventory of each selected thread against selected body plus the actual copied companion union. Every physical selected-thread atom must travel. A reply anchored in an unrelated unselected header cannot silently become markerless: refuse, unless that header is already a supported selected section dependency and its exact atoms join the existing copied closure. A selected descendant whose required parent lies outside the selection likewise refuses. A source graph accepted for F292 movement can therefore be unsupported for Native transport when its selected modern metadata cannot be preserved by this importer. This limitation is explicit, operation-specific and an atomic refusal, not a narrowing of F292 reading/movement. Count/ID equality alone does not prove physical owner or projection. No newly accepted malformed, duplicate, reversed, cyclic, cross-owner or unprojectable source is selected.

Keep bookmark validation and malformed physical-count rejection at their existing positions. Extend the current private identity validator with `allow_imported_comment_atoms: bool`, false at all three integrated General call sites, including the late selected-owner reader. Native modes use true only to admit the finite present-count set[0,0,1],[1,1,0],[1,1,1], with markerless descendants having no event row. Every other count still refuses at the original point, so a duplicate or lone start does not get deferred behind later dependency errors. This finite count admission is not a graph or ownership proof. The mandatory Native graph check must succeed on the complete F378 source roster before public commit, including the note-copy checks at the current :6777 seam. Caller mode never supplies that success. Existing strict bookmark checks stay exact. Then consume the actual provider-produced note/comment maps, F380's applicable style/list maps, existing namespace/relationship/identity maps and final reopen. Require owned graph/reference postconditions on the actual mapped body AND each selected transported companion before the outer commit. A failed proof cannot fall back to raw append.

This specializes admission for the three newly repaired Native consumers to preserve the graph states they are now required to transport. It does not widen generic/Python/rich acceptance or invent a graph shape. Full-shape inputs must agree across those consumers, while partial imported inputs explicitly distinguish Native preservation from General atomic refusal. Required selected metadata and opaque inner payload must survive both selection and remap. If a required selected state cannot be preserved at the actual existing seam, stop for a same-owner contract revision rather than substitute a passing shape.

### Concrete selected-owner and map provider consumption

The integrated provider retains already loaded original handles before pruning through retain_fragment_original_inputs at field.rs:6422. Its actual complete physical roster is returned later by fragment_selected_dependency_owners at :7598-7609, after old mandatory work and immediately before appended-owner dependency processing. FragmentSelectedOwner at :5893 retains source StoryId, owning part, selected XML, range, scope, storage and actual Source parent. Its finite queue includes actually selected internal H/F and transitive ordinary notes/comments, deduplicates actual owned identities and excludes unrelated stories/final sectPr dependencies. F374 consumes that returned roster for its Native source-union proof at the existing after-complete-discovery/before-public-commit boundary. Retaining input handles is not an early complete roster. It does not run a second header discovery or reconstruct source ownership from final part names. F378 retains its General full111 admission as its provider qualification. F374 separately supplies the Native finite-count and whole-graph admission at the actual initial, note and late-owner reader callsites.

Keep F378's actual single allocator result FragmentCommentImport in existing comments.rs: source_owner: Option<String> is the real comments-definition part, selected_comment_ids: Vec<i32> follows source definition order, comment_ids: BTreeMap<String,String> and paragraph_ids: HashMap<String,String> retain exact existing map content/spelling/allocation. Empty selection remains None/empty without a new owner lookup. The source MAIN owner for implicit modern relationships is a separately retained physical fact. F374 uses actual comment/paragraph and kind-specific note maps, never replays allocation, guesses destination IDs or grants a new Source read credit.

At the provider's existing copied-owner staging seam, keep every transported H/F until final note/comment maps exist. Consume the provider's actual final mapping on body, notes, comments AND selected copied H/F, preserving each owner's own bookmark/relationship precedence and raw payload. Reused destination parts must stay immutable behind existing users. A required final-map edit forces an existing-policy fresh copy, including the provider's actual part-map/relationship publication. Do not patch an equivalent old header in place or count final validation as the missing remap.

F380 adds the separate H/F-only pStyle/rStyle/tblStyle/numId dependency fixed point and actual final style/list maps. NativeInsert consumes that completed existing shared selection/map machinery under its insertion policy. NativeAppend consumes the same selected closure while choosing its own legacy destination-wins style branch and numbering reuse=false. It must not accidentally run General style-renaming on append or use the destination graph to authorize omitted source dependencies. Keep old reserve_fragment_dependency_bundles/merge_fragment_styles mandatory prefix and actual completed allocation results. Provider reconciliation must prove this caller branch against actual integrated Source before claim, without asking F374 to repair an unfinished shared producer.

F381 is independent and has no edge here. Its proposed General modern preservation is not current execution or completed support. The intentional Native selected-modern refusal remains a caller guard before any eventual modern-transport stage. Future integration must preserve that distinction: a full111 modern source may succeed through completed General F381 while all three Native methods still panic atomically at their existing staged expect boundary with the chosen unsupported cause. Do not weaken General by installing Native refusal globally, or silently remove Native refusal because modern copying later exists.

The selection is body content with its transitive dependencies, not an entire source package merge. Enabling supported source-media dependencies for Native insertion is an intentional correction to the old HLD body-only limitation. Legacy shared-media control must still pass. For nonempty append, dependency-pruned numbering may omit unused source definitions that old raw append incidentally copied. Required visible list values, distinct inserted instances and existing destination definitions must remain unchanged. This declared difference needs an explicit unused-numbering discriminator and reviewed output statement. It does not authorize a hash49 baseline update.

## Consumer map

| Rule | Existing entry points | Provider and caller policy | Compared stages |
|---|---|---|---|
| Native insertion | document.rs:51852 insert_document | Completed F378/F380 shared closure/maps, Native mode admission/refusal, effective body defaults, source-first preflight, clamped index | Actual selected source roster, final body/H/F/companion maps, target boundary, reopen, one public commit |
| Native append | :51802 append, :51926 append_document_content | Completed providers plus legacy append bundle/style prefix, destination-wins mode, distinct numbering | Existing prefix, real source/owner selection, final closure/maps, body-end insertion, public commit |
| Native break append | :51811 append_with_break, same helper | Same append policy, break belongs to outer candidate | Break plus closure succeeds together or neither publishes |
| Generic fragment | :40776 import_fragment | Existing public reuse/rename/default policies and strict counts, completed F378/F380 producers. F381 modern preservation is separately pending | Same full111 input where supported, real graph/source edit, save/reopen and exact unrelated owners |
| Python insertion | Py document.rs:14491-14520 | Reject bool at, usize extraction and body_location, empty handling, for_insert_document optional policy, publish_api_candidate | Held/fresh binding state, Native closure output and saved package |
| Rich merge | field.rs:5596 import_rich_fragment, existing flat/section/region consumers | Current F316/F318/F319 shared maps, external targets refused, source-owned/template semantics unchanged | One/many records, copied companions, REF/anchor maps and held parts |

Native Rust borrow rules prohibit retaining a borrowed paragraph reference across a mutable document call. Do not invent a new Native live-handle API. Retain owned source clones, returned StoryId/ContentLocation descriptors, saved bytes and private candidate revision/layout/identifier state for Native atomicity controls. Actual binding-held object staleness is tested through unchanged Python insertion, not simulated by a Rust borrow that cannot compile.

## Behavior contracts and evidence

| Surface | Exact rule | Source proof and discriminator |
|---|---|---|
| Empty/index | Empty insert returns without source selection or publication. Nonempty out-of-range usize index clamps. Empty append retains old style/numbering handling. Empty break-append still adds its requested break | document.rs:51802-51881,51926-51937, tests92526 onward. Zero/one/many body items and usize::MAX index |
| Errors | All three Native signatures remain infallible. Existing expect prefixes stay fixed. New selected-closure errors panic at the corresponding staged preflight, with no public partial publication | Current expect boundaries and append mandatory bundle/style controls92554-92695. catch_unwind checks exact prefix/cause and all source/destination state |
| Error priority | Append old bundle reservation precedes old combined-style validation, both precede new source/closure work. Insert preserves source selection before destination boundary and importer order. Inside closure retain current mandatory malformed-count/bookmark and dependency refusal order, with the new complete Native graph proof after planned closure discovery | Combined old mandatory failure plus missing note/comment, competing missing relationship/note, malformed source plus bad destination. Compare current old mandatory first cause |
| Numbering | Native insert still allocates distinct list instances, may reuse equivalent abstracts as current policy permits. Append retains numbering reuse=false and list appearance. No reuse of a source ID merely because its number matches | Existing remap_merged_numbering and importer final map to body/notes/comments, two successive inserts/appends with overlapping IDs |
| Metadata/schema | Preserve parent/resolved and absent-versus-empty metadata, reference run attributes, unknown inner payload, namespace-expanded ownership and schema sequence | Qualified complete package inspection, owned graph validation, source/destination collision and save/reopen. Reopen is not schema proof |
| Refusal and publication | Source other is unchanged. Any refusal retains destination serialized package, identifiers, layout and revision state. Success is one public staged commit. No relationship/note/comment change leaks on late failure | Existing commit_staged_mutation29889 and import_fragment40776, source snapshots, private state snapshots, actual binding held/fresh control |

## Dependency readiness and input pins

Formal dependencies are F-X378 and F-X380. Q116 supplies actual selected-owner discovery/final note/comment maps, and Root adopts the concrete F380 H/F-only style/list edge under Q110/Q118. This is semantic provider consumption, not a scheduling-only edge. F378's complete provider contract including physical roster and single allocator result has an actual clean independent pass1 at `.claude/reviews/F-X378-contract-pass-1.md`, reviewing sole-plan SHA5c72764ef54cae69baba43b2830e9b63d845bb20c5cb5e889266e4f1b21f79d3. Its INT approval and all implementation/LOCAL/integration remain pending at this revision. F380's corresponding genuine LOCAL provider amendment/independent review and registration reconciliation remain pending. Approve providers before this dependent plan. Before claim, both must be actually completed/integrated ancestors, not just approved/reviewed descriptions.

For F378 require its exact32row Native LOCAL, including the G/N/S conjunctive actual StoryId/part/XML roster and map-to-definition/paraId coherence, applicable scoped/HLD and clean independent implementation microscope, then normal prepare/integrate and Root provider checkpoint. Do not claim that this ordinary full111 provider qualified F374's partial Native admission.

For F380 require an explicitly approved genuine LOCAL conjunction in its sole provider contract before dependent approval: its actual24row `document::tests::f380_selected_story_style_numbering_closure` aggregate, actual same-input installed `test_fragment_selected_story_styles_and_numbering`, all named dependency/map/reuse/first-error controls, meaningful compiled/restored mutants, scoped checks and every HLD impact item, independent implementation microscope0D0S0N, normal prepare/integration and completed provider ancestor. The provider must qualify actual selected H/F dependencies and final maps, not merely a returned vector. All final riders/ledgers stay pending under WORKFLOW's narrow checkpoint. Root will amend the sole F380 contract after its current independent pass and obtain substantive independent review of that amendment. This consumer cannot manufacture that approval or completion.

F316/F318/F319 completed implementations remain source premises, not additional pending edges. F292's reviewed/in-progress integrated graph source remains its accepted imported-state premise, not permission to narrow shapes or declare F292 complete. F287 comparison custody and F375/F376 table work remain separate. F381 is not a provider for the intentional Native modern refusal. No worker changes these shared importer/source files concurrently with F374. Reconcile actual claimed Base/provider interfaces and acknowledge latest approved contracts before Source.

| Actual input | SHA256 |
|---|---|
| crates/rdocx/src/document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| crates/rdocx/src/field.rs | a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3 |
| crates/rdocx/src/comments.rs | 793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf |
| crates/rdocx-py/src/document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |
| crates/rdocx/tests/regression_test.rs | 4cf93e2bbce4829efc77698106565b8aea47b28d34f3ab729738b6c9f9590978 |
| F292 sole plan | 13e285ee6837f013b74ef65f5abe829b22de6b040274d5689a309ef451ae5d85 |
| F316 sole plan | 29304ea278b75ad9754d7fc3576ea45e41196a9441ebdd638ab32d717a5929dd |
| F318 sole plan | 29fb20db3eb3e0669d1314c752c401fc178273383d43adf3bddea5400f574fb6 |
| F319 sole plan | e90400cb6482c2061a4e563286d2fb3fd1c78acd899f58d835a3a66214e354c4 |
| HLD14 at preparation | 37bbb298f64f653c6497c1e0637684a4fc61c6c97d6e60ccf029f4b6fe109aee |

## Acceptance criteria

| ID | Input/setup | Expected | Consumers and local proof | Final debt |
|---|---|---|---|---|
| A374-1 | Source one root, root+reply+sibling+nested reply, one footnote and endnote, empty destination | All selected refs resolve to copied definitions, graph/metadata/text preserved, source exact | Existing Native document cfg(test) aggregate exercises all three public functions, actual old RED/new GREEN | Full schema/native union |
| A374-2 | Existing destination comments/notes/para IDs/bookmarks/drawings/part names overlap source, two successive imports | Collision-free owned maps, existing destination content exact, selected cross-companion refs follow same maps | Same Native aggregate plus existing regression fragment-import carrier | Actual saved graph/SDK and applicable Word |
| A374-3 | Imported descendant markerless/point/pair/full states, aliases/foreign decoy/reference formatting, direct cell/textbox owners and fully selected internal H/F reply | Preserve accepted shapes and exact physical atoms without re-authoring. H/F marker IDs join actual copied definitions/parents under collisions, not old source IDs | Native three-consumer aggregates, actual F378 roster/final-map input and current F292 graph discriminator | F292 native rider remains separate |
| A374-4 | Missing note/comment/relationship, invalid selected graph, selected commentsIds or commentsExtensible metadata, malformed/unpreservable selected payload and late allocation failure. Unrelated modern entries and absent modern parts as positives | Named actual first refusal at existing expect boundary, source/destination bytes/state unchanged and no break leaks. Native modern refusal is intentional and never installed as General policy | Actual catch_unwind on all3public calls, private state snapshots, real selected/unselected owner fixtures | Prospective F381 General success remains separate and unperformed |
| A374-5 | Plain body, style/default conflict, linked graph conflict, list instances, empty source and usize::MAX insert, all break variants | Existing operation-specific style/refusal/index/empty contracts retained. Declared unused-numbering pruning is explicit | Existing append/style/numbering tests plus bounded new matrix | Hash49 remains exact |
| A374-6 | Selected note image/related graph, comment-to-note, repeated reference, selected H/F-only note and colliding full reply, H/F-only style/list dependency, and unrelated source/destination story sentinels | Actual completed F378/F380 closure/maps reach each physical transported owner. Same literal rIds resolve through their own .rels, equivalent old owners stay immutable and changed maps force fresh copies. No unrelated definition import, source-final sectPr excluded | All3Native public calls, exact selected definitions/marker/parent/note/style/list maps and saved/reopened owners, bounded existing binding controls | Final OPC/schema/Word checks |
| A374-7 | Same source to Native insert, default Python insertion and generic for_insert_document, rich merge supported internal control and external-refusal control | Same selected full-shape semantic graph where policy agrees. Partial shapes remain General refusals. Explicit append style and rich external-policy differences. Binding failure keeps held objects usable and success stales as currently promised | Existing Python test_core carrier and existing Native rich/fragment regression carriers | Installed supported Python versions/typing union |
| A374-8 | Real prior failure controls and targeted wrong implementations | Old body-only/raw append, skipped transitive copy/remap, relaxed legacy style refusal and premature public commit are detected | Actual scoped RED/GREEN and bounded sensitivity mutations in isolated owned source, exact restoration | Independent0D0S0N, final resource/performance/CI/SemVer union |

## Test matrix

| Case | Bounded combination | Observable discriminator |
|---|---|---|
| C1 | All3 Native calls x root/reply+footnote reporter, empty host, then save/reopen | Six physical markers resolve and note text is owned. Old three paths fail the actual graph predicate |
| C2 | All3 x one comment/no replies and footnote+endnote with colliding IDs in populated host | Not merely a threading repair, kind-specific note maps and old destination definitions remain exact |
| C3 | All3 x markerless/point/pair/full descendant graph in cell or textbox, nested reply foreign payload | No donor blanket partial-anchor refusal, sibling numeric reorder or copied opaque reference loss |
| C4 | All3 x selected comment->note->note, duplicate reference, note image and bookmark REF target | Closure terminates, selected owner copied once, transitive identities and relationship scopes correct |
| C5 | All3 x real missing selected owner, selected Ids-only and selected Ids+Extensible, unrelated modern rows with selected legacy thread, and late failure after successful candidate allocation | Selected modern Native refusal and unrelated/absent modern positives are distinct. Real late refusal proves full atomicity, not a mock early Err. General modern outcome remains actual separate F381 work |
| C6 | Append variants old exhausted bundle or combined style graph conflict together with bad companion | Old mandatory first error still wins and break is absent on refusal |
| C7 | Insert source failure versus destination failure, zero source, clamp/max usize, source-final sectPr and each break | Exact existing ordering, terminal section exclusion and empty distinctions |
| C8 | Append same-ID different ordinary style values, absent style, source defaults, two list insertions and unused numbering | Destination-wins legacy style remains, lists distinct and declared closure pruning visible |
| C9 | All3 x body root plus full reply in selected header AND separately footer, IDs colliding with populated host, H/F-only note and p/r/table style/list use, own relationship targets and unrelated old/source H/F sentinel | Actual F378/F380 selected roster and final maps reach each physical marker/reference/definition and parent. Exact source StoryId/part, copied targets and saved/reopened owner graph. The old equivalent owner remains unchanged or fresh copy is made when mapping changes. An unselected anchored reply refuses rather than becoming markerless |
| C10 | Same input Native insert/Python/default generic, held Python objects, rich internal/external control | Agreement only where caller policies agree, no weakening rich external refusal or binding lifecycle |

Use existing document.rs cfg(test), regression_test.rs entrypoint and Python test_core.py. Do not add a tests directory binary, new test module or public debug hook. New aggregate names proposed: `native_document_import_preserves_selected_companion_ownership`, `native_document_import_refusals_preserve_existing_priority_and_state`, and `test_native_compatible_insert_document_companion_graph`. A Python test proves its own public insert route, not Native append exposure. Its partial-shape negative controls must retain the General strict refusal, rather than presume all caller modes agree. The existing F316/F318/F319 named tests are selected by actual current source/list membership before a bounded affected run, rather than inferred from old counts. No product call or fixture build has run in this design.

### Finite local execution contract

Freeze exactly30Native row cards before Source: C1-I/C1-A/C1-B through C10-I/C10-A/C10-B. I calls actual insert_document, A calls actual append, B calls actual append_with_break. Each calls the real public method once per frozen independent setup, not only the importer/helper. Split these cards between the two existing-module aggregates above and retain positive selector/card membership. Cards may contain the explicitly listed bounded shape/owner/error subcases, but do not relabel30cards as30single process tests or native Word observations.

C1-C4 freeze the basic/transitive and four descendant shapes, C5 freezes selected-present/unrelated-present/absent modern and actual late failure, C6 compares each mode's established bundle/style first cause, C7 freezes each mode's empty/index/break consequences, C8 freezes its actual insert versus append style/default/list policy, C9 independently executes selected header and footer collision schedules and the unselected-atom refusal, and C10 compares applicable full111 General/Python/rich policy partners. Insert may rename where append's combined graph refuses. A public Native panic is an expected refusal only when its exact outer expect prefix and actual inner cause match the frozen case and full state remains unchanged.

Actual predecessor RED must be observed on the completed integrated provider Base before changing Native caller routing. Those providers can already repair General H/F closure while old Native body-only/raw append still fails the intended graph assertion. Preserve that distinction rather than rerunning a pre-provider setup failure and calling it F374 RED. Qualify all necessary fixtures/types/public admission first. Partial Native expected failures after routing, modern refusal and ordinary success are separate assertions, never all described as old semantic RED.

The local feature gate requires both fixed aggregates and all30card memberships, exact physical saved/reopened graph/source/identifier/part state, actual same-input installed Python function, affected provider/F292/F316/F318/F319/plain-style controls, meaningful compiled/restored mutants, scoped checks, every HLD item and independent implementation microscope0D0S0N. This is F374 local evidence, not another provider completion, whole-suite pass or final schema/Word result. Full original final riders remain pending.

## Rejected alternatives

- Drop comment/note references to match body-only imports: destroys selected content and does not preserve note text or graphs.
- Copy every related part/story: over-imports unrelated ownership and bypasses selected-body dependencies.
- Toggle body-only off then blindly route append through for_insert_document: changes legacy style/default conflict behavior and priority.
- Duplicate a Native-only note/comment copier: introduces a second closure, remap and allocation policy.
- Broaden imported cardinality or raw XML/schema acceptance: F292 and the existing shared importer remain authoritative.
- Change Native methods to Result or add try_ APIs: unnecessary public change. Current staged expect contract is preserved and new failure consequences are explicit.
- Reuse contributor gate totals or old rich-merge outcomes as F374 GREEN: wrong source/consumer and no current identity join.

## Test plan

**Test gate**: regression. Before product edits, write and freeze bounded actual Native reporter and failure aggregates in existing carriers. Run genuine predecessor cases against the claimed source and archive actual outputs, distinguishing setup/compile failure from semantic RED. Preserve exact source/config/artifact/log identity. After repair, execute the affected aggregates plus existing plain append, bundle/style graph, numbering/effective-font, generic companion and F316/F318/F319 controls in one bounded group where practical. Use canonical Rust1.97.1, locked/offline/jobs2 and8MiB stack, exclusive per-tree targets and separate execution grants. No whole-suite or per-story Word/render campaign.

Run bounded mutations that separately restore body-only skipping, restore raw append, omit a note/comment ID patch, lose a related-part owner map, adopt renaming in legacy append, or commit the break early. Each must fail a named discriminator and restore exact source before normal gates. Do not count an intentionally malformed fixture's setup failure as a semantic RED. Scoped check/clippy/format/prose/adapters and independent microscope apply after actual implementation. Required policy256tests/2skips runs on status changes by INT under canonical ownership, not this author.

Final integrated verification retains schema/SDK, the applicable user's Word16.115 package session, installed Python3.9/3.12 and typing/stub checks, hash49/pixels/archive, WASM, security, three-host SemVer, hosted final CI and F286 Native/Python/RSS/timing. Adding a selected reference does not waive any native evidence or permit source-credit/provider completion. No numerical performance claim is introduced.

## HLD impact

- docs/hld/03-architecture.md: replace Native body-only limitation with selected companion closure and operation-specific style policy.
- docs/hld/04-opc-and-packaging.md: selected related-story identity/unknown payload/refusal and no unrelated story publication.
- docs/hld/10-bindings-spec.md: unchanged signatures, staged panic/atomicity, Native append style/empty/numbering distinctions and Python comparison.
- docs/hld/12-testing-strategy.md: actual three-consumer closure, refusal/held state, source/custody and final native/schema debt.
- docs/hld/14-development-backlog.md: F374 current F378/F380 provider consumption, Native-only modern/cardinality and caller-style policy, without rewriting historical failures or claiming completed gates.

## Risk routing

- Shared semantic behavior, compatibility/ordering and cached/held projections: canonical design closure and differential-testing composition. Compare same inputs across all three Native publishers and actual binding route, preserving explicit caller differences and exact first errors.
- Parser/serializer and XML relocation: HLD04 schema sequence, namespace-qualified ownership and unknown payload preservation. Existing block admission is not new schema certification. Final SDK/Word remain due.
- Published API behavior and bindings: HLD10 unchanged signatures and panic boundaries, explicit semver bug-fix intent, final installed typing/stub/archive/size and both WASM graphs. No new API or feature flag.
- Contributed acceptance and capability/evidence adoption: pinned PR body/head mapping, real source-bound RED/GREEN, canonical status policy after changes and no historical gate laundering.
- No crate/dependency/font/layout/unit-conversion or performance-budget change is selected. No new module/file requires structural permission beyond this required plan artifact.

## Hash harness

Expected unchanged. All49 baselines remain fixed and must never be re-recorded. Any unexpected delta blocks completion and requires explaining/fixing source compatibility. Intentional selected-closure output changes belong to this F-ID's separately labelled reviewed behavior commit, with exact expected graph delta. An unrelated baseline or archive update cannot conceal it.

## Implementation checklist

- [ ] Independent contract review resolves every finding and INT explicitly approves this sole plan.
- [ ] F378/F380 sole provider contracts approved and actual genuine LOCAL checkpoints completed/integrated ancestors, then reauthenticate Base/active owners and claim normally with current contract acknowledgment.
- [ ] Freeze real predecessor fixtures, three Native consumers, old mandatory priority and actual outcome bindings.
- [ ] Enable existing full closure and retain bounded private NativeAppend style mode and empty behavior.
- [ ] Preserve accepted graphs, selected ownership, unknown payload, existing styles/numbering and atomic publication.
- [ ] Execute bounded affected/sensitivity groups, retain failures and exact source restoration.
- [ ] Update every HLD impact file, complete scoped gates and independent0D0S0N review, then prepare for INT.
- [ ] Keep all final/native/resource/provider acceptance pending until actually earned.

## Open questions

| ID | Affected criteria | Recommendation | Status/source |
|---|---|---|---|
| Q-S961-INT-110 | A374-1 through A374-8 | Adopt existing supported selected-body transitive importer closure for all3 Native methods, unchanged infallible signatures and staged expects. Preserve legacy append style/first-refusal semantics through its private mode, existing insert effective defaults, and explicit empty behavior. Do not copy unrelated stories or widen accepted graph/schema shapes | Registration prospectively adopts INT recommendation under the standing user ruling. Independent contract2 is clean and INT approves this contract after provider contract approval. No Source or execution grant follows |
| Q-S961-INT-116 | A374-3/A374-6 and contract1 D1 | Consume F378's actual selected owner roster, single actual comment/paragraph and note allocation results, and final maps into all selected copied H/F. No implicit shared-producer repair | Root adopted same finding as F378 provider after actual source analysis. Its contract is approved after actual clean contract1 and required policy. This revised consumer has clean actual contract2. Both providers' actual LOCAL/integration remain pending |
| Q-S961-INT-118 | A374-2/A374-5/A374-6, F380 edge | Consume actual F380 selected H/F-only style/list closure/maps while keeping NativeAppend destination-wins and original prefix. Require its explicit genuine LOCAL provider contract/checkpoint | Root adopts the additional concrete F374->F380 edge under Q110/Q118. Shared records and the genuine LOCAL provider amendment are reconciled. Actual revised F380 contract2 is clean and INT has approved it, with implementation/LOCAL pending |
| Q-S961-INT-120 | A374-4/A374-7, F381 separation | Preserve chosen Native selected-modern unsupported refusal independently of prospective General F381 preservation. No F381 edge or blanket General refusal | Intentional bounded Native policy from original draft retained. F381 remains unimplemented, with its separate design/qualification and actual General outcomes pending |

Contract closure is concrete at draft level. Native closure expansion, finite owned-graph admission and nonempty append unused-numbering pruning remain disclosed. Selected modern companions remain an intentional bounded Native refusal, even if General later gains completed F381 support. Public numeric units, Python conversions, new OOXML placement grammars and new APIs are inapplicable. Actual compatibility, Source lineage, types,30card outcomes, mutations and native/schema evidence remain unperformed. Current shared producer omissions are assigned to actual provider checkpoints, not credited from plan text.


## Contract1 D1 remediation and provider reconciliation

This normal author revision reads the whole independent `.claude/reviews/F-X374-contract-pass-1.md`, SHAde7d0bf2482c6cd78c98312cb6db112c317aaa548766ed8227d36ff4db3b2e16,1D0S0N. It accepts D1's actual current copied-owner omission. F378's sole contract now supplies explicit real roster/discovery and final note/comment maps, with actual clean independent contract1. The stale unchanged-remap premise is replaced by concrete provider consumption, colliding header/footer/public30card observations and required actual integrated LOCAL readiness. F380 separately supplies H/F-only style/list maps under a Root-adopted genuine provider edge. F381 future modern transport remains separate from intentional Native refusal. Neither provider is self-approved or called complete by this revision. Native-only graph admission, infallible staged panic signatures and append/insert style/first-error decisions remain F374. Return frozen for actual independent contract2. No Source or runtime followed.


## INT approval after independent contract2

INT approves this exact three-caller contract after actual independent contract2 reports0defects/0smells/0nitpicks on reviewed plan2376df2e. Report .claude/reviews/F-X374-contract-pass-2.md SHA9797bb887f5c4b095a70a146403c7e93682d86166a032c3a45f0816d4f50b6cf. Both F378 and F380 provider contracts are now approved and their required postapproval policy suites passed. Earlier preparation-time pending statements above describe historical design readiness, not completed implementation. The30card acceptance, intentional Native modern refusal, NativeInsert and NativeAppend policy distinctions and genuine completed/integrated provider barriers remain unchanged. Q110/Q116/Q118/Q120 recommendations are adopted under the standing user ruling. No Source, fixture/public admission, runtime/panic/type result, LOCAL pass, provider completion or final acceptance follows approval. Claim waits for actual completed providers and current Base reauthentication. All final riders and delivery remain due.


## Current integrated provider callable reconciliation

This appendix reconciles the approved contract with actual current integrated provider source. It is not an implementation, runtime result, status transition or acceptance reduction. The earlier source pins and preparation-time provider-pending prose retain their historical identities. Actual F378 integration is0b79dc04480bf7919bfd0290cc531d7f16d4796a and actual F380 integration is3f68df3e. F380's post-reviewed policy/formal completion and a normal F374 claim remain Root-owned prerequisites at this preparation boundary. Reauthenticate both completed provider ancestors against the eventual claimed Base before any implementation. All30cards, A374-1 through A374-8, current default/first-error behavior, Source limits, opaque custody and the Native-only modern refusal remain binding.

### Current style and numbering seams

The existing document.rs:54339 merge_fragment_styles(&mut self, styles: &CT_Styles) -> Result<()> is already pub(crate). It adds only absent source style IDs and validates the combined graph relative to the destination's prior defect set. Use that actual substantive operation, not a new merge_styles wrapper. The actual old append prefix at :54267-54271 is reserve_fragment_dependency_bundles, invalidate_layout and merge_fragment_styles, in that order. Keep this complete mandatory prefix before new source/closure work and keep the empty-source numbering path. NativeInsert's current effective-default handling and distinct list policy remain separate.

NativeAppend destination-wins must cover all three actual shared style decisions: initial remap_fragment_style_collisions at field.rs:6450, merge_selected_fragment_dependency_definitions at :7633/:11825 with its direct planner at :11864, and the selected H/F suffix planner at :8783. Select the already approved caller branch at each, rather than fixing only the first wrapper. Retain actual original-key identity style results in the existing FragmentDependencyMaps for selected original IDs, including same-ID destination winners. No duplicate map type, allocator replay, whole-owner restoration or renaming planner is substituted for NativeAppend's identity style choice. Keep the existing selected-definition validation, numeric reserve/install, typed numbering reference rewriting and ordering. NativeAppend retains numbering reuse=false through initial, appended-owner and suffix processing. General and NativeInsert preserve their own current choices at those same seams.

### Current physical roster and Native proof seam

The source reader at field.rs:6284 first constructs the prepared unpublished fragment. Existing retain_fragment_original_inputs at :6422 retains its real loaded storage/models and Source handles before pruning. Discovery still occurs only once, at the existing late fragment_selected_dependency_owners call at :7598, and is complete when that call returns. The returned Body/Header/Footer/Footnote/Endnote/Comment owners carry original physical identities and qualified closed owner XML. Existing source relationships select H/F and the same queue closes actual notes/comments. An equivalent reused destination leaf is not removed from this source proof union.

At that returned-roster boundary, before :7633 appended-owner processing and before any public commit, Native modes project the actual ordered owners into the approved selected_sources slice of (StoryId, Vec<u8>) and call the approved substantive comments.rs validator. Retain the already prepared original source receiver before P changes through the existing Document::clone_for_staging at document.rs:29911, only for the two Native modes, so its models/physical package can supply original graph and modern-metadata facts when the late roster is available. This is retention of the real prepared input, not another parse, early discovery, Source mint, cache injection or replay. Charge its actual model/package metadata clone, selected XML projection and overlapping lifetime under existing work/resource rules. Drop these temporary proof operands after use. No new allowance or counter constant is introduced.

The real shared identity-validator calls are now field.rs:6440, :7210 and :11998. Thread the already approved finite Native admission operand through the existing late selected-owner helper as needed, while every General/Python/rich call remains strict. Keep bookmark and malformed-count rejection at each actual position. The late reader must not reject an approved Native point/pair before the complete source-union proof can run, or turn finite-count admission into proof of ownership. Preserve actual old mandatory failures before this later Native proof. The proof still checks complete selected physical atoms, required parents, selected metadata and the unselected-anchored-reply negative. No fresh destination part name or copy result supplies source authority.

The subsequent shared import remains the existing staged pipeline. Actual document.rs:43082-43130 prepares the candidate, imports, refreshes companion owners, inserts, reopens and commits once. Keep the provider's single comment/paragraph/note allocations and final related-owner maps. Do not copy again or repair a graph by inventing atoms. Actual Source versus ordinary Bytes and all existing relationship/refusal policies remain unchanged.

### Qualification and decision boundary

This reconciliation selects no new public behavior or accepted shape beyond the already approved caller distinction. The concrete prepared-input retention and three real admission/style seams close actual operand timing, rather than promise an unavailable early provider vector. Different affected assessment and Root adoption are required before claim/implementation. If the approved original physical graph cannot be proved with those real operands, stop for the existing same-owner contract revision instead of weakening a card or inventing authority.

C1-I/A/B and C8 retain elementary companion and style/default discriminators. Within the existing C9-I/A/B cards, qualify header and footer collision schedules, markerless/point/pair/full descendants, the unselected physical-atom refusal and late-reader malformed-count priority. Freeze those actual predecessor premises before routing changes. Do not add a new matrix or relabel setup failures as OLD semantic RED. Both existing aggregates, all30memberships, same-input installed Python, affected controls, meaningful restored mutants, scoped/HLD/microscope and every original final rider remain unchanged.


## Q-S961-INT-1481, adopted current-provider reconciliation before claim

Different affected contract pass7e042a85 closes the exact candidate5d311a1e at zero defects, smells and nitpicks. Root adopts its existing callable names, P/delta/S caller policy seams, actual late roster and three admission checks, with concrete original prepared-source retention/projection and charged lifetime/work. The full thirty cards and every approved observable policy/final rider remain unchanged. No new public API, copier, allocator or Source credit is selected.

Actual completed provider integrations are F378 at0b79dc04 and F380 at3f68df3e. F380's accepted approved LOCAL prefix and post-status256-test policy pass are recorded in the existing run state. The eventual F374 claim must prove both commits are ancestors of its actual Base. This approves the narrow current-provider amendment, with F374 implementation, predecessor qualification and every named final gate still pending.


## Q-S961-INT-1488, ordinary Python selection must distinguish supplied Native parity inputs

INT independent OLD test-source preflight finds the new unmarked F374 supplied-input gate requires environment fixtures not provided by the ordinary hosted binding command. The same existing selection gap affects the two source-bound F379 and three source-bound F380 functions. Root adopts an explicit named same-input marker in the existing rdocx-py pytest configuration, decorating exactly these six external-evidence functions and excluding that marker alongside f295_final_growth in the actual ordinary binding command. Missing inputs must remain an error whenever a LOCAL node is explicitly selected. Preserve every existing test body, all ordinary self-contained tests, actual paired Native gates and their mandatory final union execution. Ordinary deselection supplies no parity or LOCAL credit.

This is a proposed additive selection amendment to existing test_core.py, pyproject.toml and .github/workflows/ci.yml, with no new file, module, API or shipping source. Different contract assessment must precede those affected edits. The completed F380 local provider prefix and prior F379 observations retain their exact historical source. Their supplied-input gates still require the consolidated final union. The existing S96.1 F374 story owns this shared selection finding. The immutable Native OLD test checkpoint may qualify its unchanged public routes separately while these Python findings remain explicit.

## Q-S961-INT-1489, Python comment graph must retain physical uniqueness

INT source preflight identifies dictionary construction silently collapsing duplicate comment ids and extended paragraph owners before graph membership checks. Root adopts checking the actual qualified physical entry roster and unique normal comment/extended owner identities before projection, retaining the fixed ids, payloads, parents, metadata, Native comparands and all refusal expectations. No observed output supplies new literals. The new Python function is unrun, and this is an oracle gap rather than a proven product duplication. Preserve the entire first checkpoint and obtain different affected source review before installed execution. The existing S96.1 F374 story owns this finding.


## Q-S961-INT-1490, Native bookmark fixture calls methods on the wrong carrier

The first actual OLD all-features library build ends101 with two E0599 errors at document.rs62601 and62603. The new fixture calls insert_bookmark_start and insert_bookmark_end on Paragraph, whose actual existing carrier exposes neither method. Root adopts calling the substantive CT_P methods through its existing crate-visible inner field at paragraph.rs887, preserving the literal run positions0/1, id9, name F374Target and both bool assertions. This is test-fixture construction before the unchanged public Native operation, not a new public API or invented Source. No test executable, catalogue, body or card ran, and no semantic RED exists. Preserve the failed epoch and obtain affected source assessment before a fresh build.

## Q-S961-INT-1491, unused test template mutability

The same actual compiler reports unused_mut at document.rs63857 on the new template fixture. Root adopts removing only mut from that local binding. The existing mail_merge_rich receiver is shared and no mutation requires this annotation. Preserve the template input, held snapshots, all assertions and actual companion behavior. This is a compile-lint fixture issue, not product behavior or runtime coverage.

## Q-S961-INT-1492, selection amendment must migrate existing policy operands

Different Q1488 contract pass1 identifies omitted existing CI command consumers at scripts/test_sprint_workflow.py2997,13147 and13198. Root adopts adding this fourth existing file to the precise selection amendment, updating only its exact argv expectation, exact marker expectation and negative mutation operand. Keep the literal conjunction not f295_final_growth and not s961_same_input. The negative control must invert F295 while retaining the same-input exclusion and every old failure assertion. Do not weaken exact checks, remove a control, add a skip or alter the required256 tests with2 skipped. Different affected contract closure precedes implementation. This extends the disclosed existing-file list without adding a file, module, API or shipping behavior.


### Q1488 and Q1492 selection amendment adopted

Root adopts the complete four-file amendment after different affected contract pass2 reaches zero defects, smells and nitpicks. Use exactly the s961_same_input marker on the six supplied-input functions named in pass1, declare it in the existing rdocx-py pytest marker list, and add its negative conjunction to the ordinary CI command. Update the three existing policy literals, including the negative F295-inversion replacement, without changing the required256 tests and2 skips. Preserve all six substantive bodies except the separately adopted new F374 uniqueness checks, all self-contained tests and mandatory explicit LOCAL/final outcomes. Different affected source assessment and actual policy/selection qualification remain due. No gate or status is closed by this adoption.


## Q-S961-INT-1493, Python extended-owner membership needs its missing converse

Different Source2 preflight finds unique extra commentEx owners remain invisible because the graph checks only that each actual comment paragraph has an extended entry. Root adopts requiring the complete qualified extended-entry keys to equal the actual valid comment paragraph-owner keys for these fixed complete-thread graphs, while preserving uniqueness, fixed payloads, parents, metadata, healthy inputs and all Native comparands. No output supplies new owner literals or changes product admission. The immutable Native Source2 may qualify separately because this unexecuted Python oracle gap does not affect its artifact. Preserve Source2 and obtain different affected source assessment before Python qualification.


## Q-S961-INT-1494, C8 style lookup must select its actual direct body paragraph

Actual Source2 OLD preservation C8-I reaches the style assertion after successful public insertion, but the whole-document pStyle vector last operand selects the imported table-cell paragraph's materialized NormalMerge1 rather than the explicitly styled direct body paragraph. Root adopts primary-source reconciliation and selecting that actual direct body paragraph through its supported structural location, retaining the expected SharedMerge1 policy and all source/host style literals. The corresponding Python whole-document last lookup needs the same fixed-role correction. Do not change the expected style to the measured Normal value, relax to membership or infer Source from text equality. Preserve this first frontier as an oracle-location issue, with later C8-I predicates unvisited, distinct from C1 companion-loss semantic RED and C8 append unused-numbering RED. Different affected material assessment precedes corrected execution.


## Q-S961-INT-1496, C7 malformed package bytes do not fail the actual main-source reader

Actual Source2 OLD C7-I reaches document.rs63266 and fails its source precondition because replacing package main bytes leaves the actual retained/model main-source path usable. The intended public Native source-before-destination branch is never reached. Root adopts reconciling direct_body_item_location through main_part_with_body_spans and serialized_main_part, then using a genuine existing canonical writer/read failure operand for both independently proved competitors. Preserve the exact source-first Native boundary and unchanged immediate-input assertions. Do not delete the branch, count the setup failure as semantic RED, fake Source/cache authority, add a product hook or modify old error order. Freeze corrected material for different assessment before execution. The old malformed-package attempt remains immutable and unqualified.


## Q-S961-INT-1497, Native aggregate stage summary overwrites its child receipt

Root's Native runner uses BODY2 both as the child label and stage phase. Its final phase summary overwrites BODY2-END.json, removing that first invocation's argv, timing and child pid record. Actual stdout/stderr, source guards, aggregate outcomes and the waited outer101 remain preserved, but complete child metadata cannot be reconstructed or invented. Root adopts distinct immutable stage-summary paths and one fresh exact positive catalogue plus replay of only the second aggregate on the same authenticated executable and unchanged source. Preserve the first incomplete epoch, record the evidence limitation and obtain different runner source assessment before replay. This is a capture defect, not product RED or permission to alter inputs or expected results.


## Q-S961-INT-1498, replay stage scope must match its sole granted body

Different replay controller source pass1 confirms separated child/stage receipt paths but finds its inherited other_body_not_granted flag evaluates false despite BODY2-only scope. Root adopts setting that field true in a preserved successor, with prior BODY1 remaining copied context and no new grant. All source, artifact, catalogue, body and child metadata remain unchanged. This is a pre-execution factual receipt correction, not a product finding or new runtime result. Different affected closure precedes replay.


## Q-S961-INT-1502, successive insertion styles follow the existing same-original-id allocator

Actual Source3 OLD C8-I passes the corrected first structural style assertion, then the second import reaches SharedMerge2 against the repeated SharedMerge1 literal. Primary source plan_fragment_style_collisions at field.rs10700-10772 looks up only the source's original style id in the destination, compares that actual same-id style and allocates the first unused Merge ordinal. It does not search prior renamed aliases for cross-operation reuse. With the fixed unequal Shared, RunShared and TableShared definitions, first and second insertions therefore independently require Merge1 and Merge2.

Root adopts correcting only this frozen two-copy style schedule in Native and Python, preserving every host/source style value and the append destination-wins Shared/RunShared/TableShared policy. Select each actual structural paragraph/run/table role and require both exact copied-definition values. Do not change the shipping allocator to satisfy an incorrect reuse expectation, relax to membership or replace an expected value solely from measured output. Freeze the source-derived schedule and obtain different affected material assessment before execution. All other inputs, collision maps, defaults, numbering, held/source and lifecycle assertions remain mandatory.


## Q-S961-INT-1503, selected comment publication loses inherited root compatibility context

Primary reader/producer evidence in root-context material1 shows CT_Comments.root_attributes retains mc:Ignorable separately from each entry's extra_attributes. The selected source retains its root data through dependency extraction and remapping, but publish_fragment_comment_delta copies entries with namespace declarations only. An empty destination therefore loses the inherited directive for the fixed C1 opaque x:keep payload. The same actual publisher serves General full111, so a Native-only repair would leave required same-input parity unresolved. This is a source-established shared transport defect, not an executed output or permission to refuse C1.

Root adopts a bounded shared preservation correction for actual selected comment and commentEx entries across General and Native, while keeping General strict count/shape admission, existing public policy and all old reached errors unchanged. Close source-derived effective namespace/compatibility context on new entries only, preserving destination roots and old users, real own overrides, colliding lexical bindings and opaque payload. Use actual loaded root/entry operands and completed maps, not a new Source, registry, public API, module, model/XML clone or second closure. Retain unsupported unknown-root policy separately and never generalize namespace-only context into a blanket refusal.

The Native-only material checkpoint remains immutable. A revised precise shared creator/consumer, override/collision/error-order/work and discriminator contract needs different assessment before the root-context extension is applied. Preserve C1 as a supported positive, add actual effective-context checks beside payload/identity, and retain full111 General/Python plus strict point/pair controls. Any genuinely new required refusal or unresolved root directive must be explicitly disclosed and source-qualified rather than hidden by weaker equivalence.

## Root adoption of shared selected-entry compatibility context

Different affected context contract pass1 reports zero defects, smells and nitpicks. Root adopts ROOT-CONTEXT-MATERIAL2 manifest9772480bfed041dcc902d08cc693c87ed028e0f46a347e137c868761a9a9b75e for Q1503 and grants implementation under the existing worker lease. One substantive private attribute helper serves actual new normal and extended entries at the shared General and Native publisher. Accumulate actual resolved URI grants before own lexical overrides, preserve own attributes and opaque payloads, use fresh aliases without rebinding, and keep old destination roots/users unchanged. Install local vectors only after all old fallible remap/parent work. No new General admission, refusal, Source, clone, quota, framework or public API is introduced.

The bounded extension preserves namespace declarations and resolved qualified Ignorable only. Unresolved inherited tokens and other MC directives retain disclosed legacy unqualified behavior, with no new error or preservation credit. Actual finite effective-context controls, same-input Python, meaningful omission sensitivity, complete source/caller freeze and independent applied-source review remain required before qualification. This contract decision does not supply runtime evidence or feature completion.

## Q-S961-INT-1507, applied-source request must describe its actual source epoch

The frozen Source1 REQUEST retains inherited predecessor-only production and source-manifest wording, two catalogue objects and a five-child order despite its actual three bodies and three catalogue selectors. Root preserves the original packet and adopts a separate corrected runtime request with the actual applied355-source digest, three exact catalogues and three exact bodies. No product or test expectation changes. One separately granted pinned cargo check is compile-only and supplies no semantic result. Full independent applied-source assessment and explicit Native execution grants remain required.

## Q-S961-INT-1508, public extended-comment context needs its own discriminator

Independent applied-source pass1 reports one defect and zero smells or nitpicks atccffcdbed34413e29ca3559e3f5b49882d95c52256013e860c8f783b9953c062. Public Native/General and same-input Python context checks seed and inspect only the normal comments part. The direct shared-publisher unit exercises both normal and extended operands but bypasses public selection and transport. Root adopts adding fixed extended-part namespace, inherited Ignorable grant and opaque entry payload to the existing affected full111 public fixture, then checking the actual mapped paraId entry's resolved contribution and exact payload immediately and after reopen in Native and the same-input Python route. Preserve all30 card memberships, normal-channel controls and old literal semantics. This specifically grants the necessary bounded fixture/context-reader assertion changes, superseding original wire-builder byte preservation only for this missing discriminator. No shipping production change, new test binary or output-derived oracle is allowed. Different affected source assessment precedes Native bodies.

## Q-S961-INT-1509, style witness loop must enumerate its fixed identities

Actual scoped strict Clippy on frozen product Source2 refuses needless_range_loop at document.rs62981, where copy indexes the fixed insert_style_ids array. Adopt iterating that exact array with enumerate while preserving the same two copy ordinals, exact Merge1/Merge2 expectations, public operations and every lifecycle assertion. No lint suppression, shipping allocator or expected-value change is allowed.

## Q-S961-INT-1510, modern fixture replacement must use its literal directly

The same actual strict Clippy run refuses useless_format at document.rs63074. The replacement string contains no interpolation. Adopt borrowing the exact same literal directly at the existing replace call, preserving its wire bytes, modern fixture scope and every assertion. No product source or expected refusal changes. Both findings require an exact test-only source successor, affected assessment and the actual strict gate rerun.

## Q-S961-INT-1511, source-body namespace context is lost before comment discovery

Actual product Source3 C3-I/A/B first proves reference991 is foreign under urn:F374-decoy in the prepared source, then each public Native call refuses document fragment comment id991 has no definition. The first nested shape's later checks are unvisited. Source analysis identifies whole-body/root frame retention in DocumentFragment::from_range, followed by importer model regeneration before dependency discovery. Canonical body/root output can drop the body-local foreign binding while retaining opaque w-prefixed bytes. The qualified comment selector then correctly refuses the newly promoted identity.

Adopt preserving the actual source namespace and compatibility frame at its substantive regeneration/publication seam. Do not remove the foreign bytes, add a fake comment991, relax qualified discovery, infer provenance from equal XML or blindly use a save path that already rejects shadowed prefixes. Freeze the concrete old operands, complete caller and error order, existing accessible writer/frame handoff, source/work and MC behavior in a bounded amendment for different contract assessment before a material production extension. Current input proof and refusal are actual evidence, while the exact intermediate XML remains source-derived, not a fabricated executed probe.

## Q-S961-INT-1512, selected-story context checks require corresponding source facts

Actual C9-I/A/B first fails the fixed urn:F374-opaque metadata assertion. Its owned F374 selected-story builder derives plain comments and commentsEx from F378, with neither the normal nor extended context/payload seeded by the elementary F374 builder. Adopt adding independently fixed normal and extended namespaces, grants and role payloads in the owned F374 C9 fixture only. Preserve the provider F378 fixture, old IDs, authors, metadata, selected H/F graphs, all card memberships and every original meaning. Never learn a replacement expectation from failing output.

## Q-S961-INT-1513, rich refusal oracle must match its established primary cause

Actual C10-I/A/B reaches rich mail merge fragment has a non-internal relationship, while the test requires the substring external. Adopt the exact established primary Error::Other payload at the unchanged rich guard rather than changing product policy. Preserve the failing input, template/donor state checks and all control operations. These two oracle fixes are test-only and distinct from the C3 source-frame defect.

## Q-S961-INT-1518, RAW-only facts need a reader handoff independent of Field transport

Independent Q1511 contract pass1 reports one defect and zero smells or nitpicks at12784610327a8b65928707d6bef0eb189b3f9d3c2090b6d23cc167ddbe48195d. The new third capture member cannot reach parse_run_raw_with_observation or required wrapper/revision/control readers when their optional WordFieldInput is None. This includes the C3 textbox literal run RAW path. Adopt concrete private operands and cursor binding through those actual readers independently of the Field registry, preserving old results, map/constructor/error/typed dispatch and no extra parser or Source. A genuine Bytes/no-Field Run capture must reach its RAW writer and current MC assertions. Freeze every affected signature/caller in a preserved successor and obtain different zero-finding assessment before production.

## Q-S961-INT-1522, table-control adapters belong to the RAW context union

Independent affected contract pass2 reports one defect and zero smells or nitpicks atd9442d0ec23d545015cf6545cc11533ec44b988c9964a69a166d015a13ed32b9. Include existing table.rs and its three actual control captures in the declared source and F387 coordination union. Each actual capture must transport its independent RAW fact through its executing namespace-closure insertion into the control reader, even when Field transport is absent. Preserve old typed/property fallback and errors. Require an ordinary Bytes/no-Field nested table-control discriminator and its real Source/old-error partner. The complete seven-file successor still needs a different clean assessment before source application.

## Q-S961-INT-1525, drawing capture callers complete the declared union

Independent contract pass3 closes the table adapters but finds existing drawing.rs calls at2436 and2482 absent from the declared union and pins. Adopt the eighth existing lower file, both true-mode and tuple migrations, and an explicit actual RAW handoff or correctly bounded legacy disposition. Reconcile every repeated union and the complete caller census before the next different assessment. Preserve all prior clean table/reader/namespace clauses, old Field/read/map behavior and F387 provenance. No source application is authorized until the affected contract reaches zero findings and the actual source-owner union is acknowledged.

## Q1511 approved complete RAW context contract

Root adopts the following complete contract6 clauses after independent affected pass4 reaches zero defects, zero smells and zero nitpicks atf73f86716c1e8f6c9de84fb591cbcd0147c9233579fb25f9777c9a9e74bd36aa. Immutable successor manifesteafa1ab90ec5200af28acade761526c6ace05926911ed5da42e410adf8890b40 and all earlier nonzero reviews remain evidence. The proposal and review-required wording reproduced below describes the historical author boundary. This adoption supplies the now completed contract assessment, not runtime or an automatic worker write grant. The eight existing lower files and both existing test carriers are approved implementation scope. Actual F387 source-owner acknowledgment and the two-writer limit still govern application. No pending Native, Python, sensitivity, HLD, microscope, LOCAL or final rider is waived.

### Q1511 private RAW context transport candidate

Nonauthoritative normal design successor6 candidate. Root owns registration, the sole F374 plan and adoption. This packet writes no product source and grants no implementation. It preserves contract4's clean material and closes independent pass3 D1 under Root Q1525. Contract3, its review and Source3/Source4 evidence remain immutable. All thirty cards, eight same-input roles, General policy, exact source/held state and final riders remain required.

#### Actual defect and scope

Source3 independently proves foreign reference991 before the public C3 call, then all three Native modes fail the missing-definition guard after that atom acquires Word meaning. The source diagnosis identifies model serialization after actual fragment preparation as the context-losing producer. The dependency scanner's qualified interpretation is correct. Preserve the original foreign991 input, every missing-definition guard and actual failed receipts. C9 and C10 are separate Source4 test fixes. Source3 Native21PASS9FAIL is not GREEN.

Read-only source-owner coordination confirms F387 changes no WordFieldInput or ControlSourceCursor fields. Its lower Source22 remains frozen. Its new FieldProducerRead and actual same-reader route must survive the eventual union. F387 has no MC grant operand today. No implementation is authorized until Root owns that source union and a different reviewer assesses this contract.

Shipping scope is existing lower document.rs and text.rs, plus the actual capture/rebind adapters in content_control.rs, revision.rs, placeholder.rs, lower comments.rs, table.rs and drawing.rs. The latter has two actual capture tuple destructurings at114 and331. The three table.rs Cell/Row/Table capture/namespace/control adapters and two drawing.rs Inline/Anchor capture adapters are shipping changes, as frozen in TABLE-ADAPTERS.md and DRAWING-ADAPTERS.md. Existing numbering.rs, footnotes.rs and header_footer.rs are providers/caller checks and need no new context argument because their current cursor carries it. Existing Native document.rs and Python test_core.py carry tests. No new module/file/crate, public method or struct field, Source kind, quota, trait, registry or generic is selected. In particular do not add a private field to the public CT_P or CT_R structs and thereby break their existing struct-literal API.

#### Current-input representation

Add these private concrete facts in lower document.rs, separate from WordSourceMap, ConstructorFailures, Field origins, FieldProducerRead and original Source caches:

```rust
struct RawMcPool {
    uris: Vec<String>,
    links: Vec<(Option<usize>, usize)>,
}
struct RawMcRegion {
    span: Range<usize>,
    scope: Option<usize>,
    complete: bool,
}
struct RawMcInput {
    pool: Arc<RawMcPool>,
    regions: Vec<RawMcRegion>,
    length: usize,
    inherited: Option<(Option<usize>, bool)>,
}
```

A link means one resolved URI contribution plus its previous immutable chain. None scope with complete=true means a known empty contribution, not missing information. None inherited means an unavailable external ancestor context. Unknown is distinct from known empty. URI strings are interned once per current admission. Regions are source-coordinate element intervals from the actual existing admission events. No XML is retained by this metadata. Regions share parent chains rather than cloning a complete grant vector at every depth. Each actual Start creates a region whose eventual complete span is filled only by its matching old End event. Empty regions finish at the actual Empty event. Scope at a cut before an opening excludes that element's own declaration, while the owner snapshot after its opening includes its own contribution because it is inherited by its RAW children. Use the real admission nesting/parent stack to distinguish these two queries, never interval length or QName guesses. Incomplete/crossing bounds cannot produce a complete result. A scoped query returns owned resolved URIs only when a RAW owner actually needs a retained record. This type has two substantive consumers: the existing paragraph RAW capture and run RAW capture, followed by their two literal writers.

Build this pool during admit_word_input_classified's already executing Reader/namespace-depth loop at document.rs9573 onward. Its actual namespace declarations establish lexical bindings before resolving a qualified MC Ignorable attribute. Resolve token prefixes at that declaration's physical scope and append their URI contributions to the parent chain. A blank list adds none. Prefix rebinding does not alter earlier URI links. End/Empty events restore the actual parent chain. Synthetic admission envelope declarations do not create MC grants. Track current-input coordinates with the already known source_start, excluding envelope bytes. Keep this fact on AdmittedWordSource as raw_mc: Option<Arc<RawMcInput>> after the entire old admission Result succeeds. Reused ConstructorFailures do not reuse old current-input MC authority.

Existing malformed-attribute/namespace/input errors retain their old Result and order. New optional MC decoding never turns previously accepted unresolved/malformed context into a new input refusal. An unresolved token or unsupported directive marks that contribution incomplete, retains already established resolved ancestors, and keeps the unresolved part explicitly legacy/unqualified. Decode values once. Do not interpret arbitrary QName-valued opaque attributes or grant unknown Word children permission. ProcessContent, PreserveElements, PreserveAttributes, MustUnderstand and other compatibility constructs are not added to this helper's domain.

#### Private carriers and exact transforms

Add raw_mc: Option<Arc<RawMcInput>> to WordFieldInput and ControlSourceCursor. AdmittedWordSource also owns the current admission fact. These are private types. WordSourceMap is unchanged and never supplies MC authority. field_origins=None is independent of raw_mc=Some.

The private signatures selected for implementation are:

```rust
fn WordFieldInput::produced(
    map: WordSourceMap,
    registry: Arc<Mutex<FieldOriginRegistry>>,
    raw_mc: Option<Arc<RawMcInput>>,
) -> Self;
fn ControlSourceCursor::bind_capture<'b>(
    self, input: &'b [u8], map: Option<Arc<WordSourceMap>>,
    raw_mc: Option<Arc<RawMcInput>>,
) -> ControlSourceCursor<'b> where 'a: 'b;
fn ControlSourceCursor::capture_element(
    &self, reader: &mut Reader<&[u8]>, start: &BytesStart<'_>, opening_start: u64,
    capture_field_input: bool,
) -> Result<(Vec<u8>, Option<WordFieldInput>, Option<Arc<RawMcInput>>)>;
```

Capture's third member is independent RAW context. The only additional cursor representation change selected in successor4 is source_map: Option<Arc<WordSourceMap>>. All old constructors wrap their exact existing map in Some. New RAW-only cursors alone use None, with no manufactured Generated map or Field registry. Every old map-consuming method retains its old behavior for Some and returns its original unavailable observation for None. The exact new reader handoff below is mandatory, not an unqualified produced-map exception. Only capture's third member is new RAW context. It exists independently of the second member and cannot create a Field registry. All destructuring callers explicitly forward or discard the third member according to the matrix below. Retain existing method names and substantive bodies. No forwarding-only adapter is introduced.

- controls retains the pool but input=None means no physical query authority. controls_for binds the exact current admitted input at its existing call site. Same-reader origin and actual consumed event boundaries establish each query. Length equality alone cannot join unrelated input or renew an arena.
- empty clears physical input and RAW query authority. take retains the parent fact only as latent context for the selected actual capture, with input=None until the real capture is bound. It does not turn the old control occurrence's original span into a new current coordinate.
- capture_element enters its already existing source-range capture body whenever either the old Field transport or RAW MC transport is available. In the RAW-only case field_origins stays None and the returned WordFieldInput stays None. The existing raw capture executes once. Its actual opening, consumed physical window and successful source/output transcript produce the third member. Source-range failure leaves RAW context unavailable, without a second capture or new Result. Do not call captured_map to fabricate MC from SourceMap.
- The captured root inherits the actual original parent's resolved URI chain. Its own/internal declaration regions are clipped and translated through the executing capture's source/output transcript. Generated punctuation is not an original element. The actual captured root opening supplies its explicit root context even when punctuation is emitted separately. All descendant regions need a unique proved translation. Any unproved region is incomplete, not a guessed affine relation. No extra XML parse is selected.
- field_input and captured_map keep their old source roles. When their exact unchanged-capture predicate succeeds, RAW context uses that already established physical interval in parallel. Equality is only the old verification of a known capture, never a search for MC origin.
- slice uses the actual selected current interval. Its root inherited contribution is the actual containing parent chain at that cut. Contained regions translate by checked subtraction. Boundary-crossing/cut declarations retain only proved enclosing contributions and mark the rest incomplete. It must not turn a partial declaration into an independently qualified MC attribute.
- with_shell keeps the actual payload facts, shifts their current regions by the known generated prefix and supplies the generated owner with the payload's real inherited contribution only for the existing known paragraph/revision wrapper role. The wrapper does not manufacture a grant or an Initial input. Old prefixes/suffixes and errors remain. No invented root declaration or original-part offset is used.
- close_namespaces preserves this independent MC fact through its existing insertion transcript. Added namespace bytes are generated and confer no grant. Its map and registry behavior remain unchanged.
- record_publication retains the same current RAW fact alongside its old map/coverage operation. No numeric receipt or collector produces a grant.
- bind_capture installs only the third member from that exact successful capture or an explicitly preserved same-input slice/shell. Existing Some-map validation retains its old order and outcome. Map=None is the new explicit RAW-only state, never a fabricated map. RAW context is independently bound only to the actual captured bytes. Wrong length/range invalidates optional RAW context after the old checks, not an old map or Result. It never borrows an unrelated prior fact by equal XML.
- WordFieldInput::produced receives an explicit third operand at every current call. Existing synthetic/manual tests pass None unless they separately exercise a genuine current MC capture. Map-only revision refresh, field normalization and placeholder output remain explicitly None/legacy unless their actual current producer also retained a MC fact. No full MC preservation is claimed for those origins. Their original grammar/errors/writes remain unchanged. A later requirement to qualify them is a separate material handoff, not permission to infer MC from source_map or old constructor classification.

The 49 textual transform rows and all 21 CT_P production textual callers are frozen in the two caller JSON files. Counts are textual source inventories, not runtime counts. The adapter chain in text.rs21990-22032 is also an explicit consumer, including from_xml_with_word_input's consumed-root None mode.

#### Necessary C3 routes and caller migration

The supported Q1511 repair must reach these actual current routes before any qualification claim:

| Route | Required RAW operand |
|---|---|
| Ordinary full CT_Document and body/table/cell p | Actual AdmittedWordSource.controls_for current XML, including field_origins=None. The old full MC declaring document/body is in the same admission pass |
| Header/footer, footnote/endnote and comment constructors | Their existing actual admitted cursor plus exact full rich prefixes. No assumption that a part name or normal note grants MC |
| C3 table and nested table paragraphs | Same current cursor propagated through existing table/row/cell/control dispatch. No fresh context at the paragraph |
| C3 textbox and inline/raw captured controls | Exact capture third member through content_control's bind_capture and placeholder's real captured/rebound readers. Cursor input=None is never treated as a physical root until this bind |
| Actual revision/Field-result slice and generated p shell | Carry the independent fact through the existing known slice/shell path when present. Preserve F387's produced mode, opening override, route, bitmap and reader relation. None stays legacy |
| Standalone full-root CT_P/CT_R input | Current admission can record directives physically present in its own input. External prefixes alone supply namespaces, not unobserved ancestor grants |
| Consumed-root/ruby/wrapper/default/analysis probes without actual context | No inherited MC invention. Local declarations may remain self-contained. Preserve existing old behavior and mark inherited-context preservation unqualified |
| Produced map-only revision, normalization and placeholder callers | Explicit None unless an exact current fact is already being forwarded. Do not silently extend Q1511 into another producer framework |

Every listed CT_P caller retains its old public/private signature unless it actually destructures the changed capture tuple or participates in the concrete private reader handoff below. Existing cursor arguments transport this new private fact. Run raw capture must take the already available event_start when either ordinary facts or the actual RAW cursor needs it, rather than requiring ordinary/Field origins. It performs no extra reader call. Root context joins use actual owner opening/read boundaries, including BOM displacement through reader_input_origin. A consumed opening without that operand stays unqualified.

#### RAW-only retained record

Use the existing private rdocxRootAttributes record vocabulary with a distinct reserved RAW-only carrier position. For CT_P reserve RAW_CONTEXT_POSITION=usize::MAX-1, separate from ROOT_ATTRIBUTES_POSITION. For CT_R encode RAW_ROOT_ATTRIBUTES_FLAG | RAW_CHILD_POSITION_MASK, reserving that impossible-under-existing-resource-limits child ordinal only for this metadata. Do not change the flag mask or add a public helper. Source root-attribute capture continues using its existing old metadata position and can never create the new reserved RAW context position. Its attributes encode actual inherited namespace pairs and ordered distinct resolved Ignorable URIs, plus whether inherited MC is complete. The exact version1 format is a single Empty element with attributes v="1", mc="known|partial|absent", n="N", g="G", followed by p0/u0 through p(N-1)/u(N-1) namespace pairs and g0 through g(G-1) resolved URI values. N and G are checked decimal usize counts bounded by the actual attribute roster, with no speculative preallocation. The existing XML Writer escapes each string once. Namespace pairs and URI grants retain their captured order with duplicate URI contributions removed at the snapshot, not by rewriting source payload. Decode exactly this schema after reserved-position recognition, reject duplicate/missing/private-schema attributes through the existing metadata InvalidValue path, and charge actual record bytes/capacity. This is a private format revision, not an XML vocabulary recognized from document payload. One record describes the actual paragraph/run owner's inherited external RAW context, not typed root attributes or arbitrary descendant context. Own raw-root declarations and directives remain in the payload and are interpreted at that actual root.

The record is not a complete paragraph namespace frame. It does not set paragraph_namespace_records.complete, paragraph_frame, generated Word-name qualification or ordinary modified-save admission. No root/source property is replayed onto the modeled p or r. Only the final literal RAW consumers can use it. Install it after old constructor/projection success when a literal RAW slot exists. A typed equation, revision or hyperlink placeholder alone is not a reason to install a complete frame. Preserve their original branch precedence.

Extend existing metadata recognition without changing public signatures: CT_P::raw_is_root_attributes and CT_R::raw_child_is_root_attributes continue identifying non-content metadata at their reserved positions. is_root_attribute_record keeps its existing vocabulary and behavior. The new reserved positions are recognized by the existing position-aware public predicates without new signatures, before private RAW schema decoding. paragraph_namespace_records, push_root_attribute_record, merge/replay helpers and ordinary source equality readers must distinguish the two tag kinds and skip RAW-only records rather than replaying their attributes. An input element or owner attribute with the same private spelling cannot create the new reserved position. Keep the existing is_root_attribute_record lexical vocabulary unchanged, so no newly reserved document tag is filtered by value alone. Recognize the RAW context schema only after the exact new reserved position check. Ordinary payload handling remains the old behavior.

Existing model clone/shift/filter/accepted-view helpers preserve the owner record as metadata. Replace existing single-position comparisons at text.rs17508/20430 and all remaining such CT_P paths with the existing position-aware metadata predicate, so neither reserved metadata position is shifted or counted as a boundary child. Audit CT_R raw_child_position consumers to ensure metadata is filtered before position arithmetic. Existing Native run/comparison fallback filters already use is_root_attribute_record and retain their old lexical behavior. No new public metadata accessor is necessary. It contains no raw-slot indices, XML copies, object IDs, registry or mutable reader, so ordinary raw-slot insertion/removal cannot reassign context to a different ordinal. When a model transformation moves a raw fragment to a different physical owner, its existing extraction/emission must close the fragment under its actual source owner before losing that owner context. A synthetic owner assembled from distinct unproved ambient contexts gets no complete owner record. Those map-only paths retain explicit legacy status rather than borrowing one constituent's context for all RAW siblings. This is not a full-F387 provenance claim.

#### Literal emission and destination context

The actual two consumers are write_paragraph_boundary's final literal branch at text.rs30647 and write_run_raw_source at11657, after their old typed/special branches and existing modified-save checks. Extend their concrete context operands with a borrowed optional RAW record. Reuse the current raw root materializer and source map handback. Namespace closure compares actual used bindings, including default namespace and own local shadows, to the actual emitted destination. No change to the rich/General dependency scanners is allowed.

Known source grants can always be represented locally on the actual RAW root. Resolve the RAW root's own qualified Ignorable attribute and own namespace declarations at that root. Source inherited URI grants remain cumulative, including when an own list is blank or a prefix is rebound. Retain own token order and add only missing grants, using an existing correctly bound nonempty alias or a fresh unused alias. Preserve a foreign occupied mc and all own bindings. Add no duplicate expanded Ignorable attribute. Never rewrite an opaque QName-valued attribute or child bytes. Only required opening declarations/directive tokens change. The selected same-call namespace/MC insertion transcript supplies Generated header bytes and unchanged retained body/source-map pieces to the existing emitter. It is not new input authority.

For byte-stable compatible cases, extend only existing EmittedBindings/RootBindingScope with optional resolved Ignorable URI contributions obtained from actual emitted start attributes and its existing parent frame. Real emitted starts resolve their own tokens after local namespace bindings, union with known parents and restore on RAII exit. An actual part replacement drops unrelated parent facts. root_binding_scope bit guarantees and emitted_ancestor_scope(namespace pairs) do not mint MC grants. No new global state, source snapshot or producer recorder is introduced. Absent/unknown destination MC facts are not a grant. They permit conservative local source-grant closure, never a false no-change decision.

If actual namespace meaning is already compatible and known destination URI contributions cover the source contribution, retain exact raw bytes and old map. Empty known source MC adds no directive. Missing source MC preserves the old namespace-only behavior and remains explicitly unqualified for inherited MC, with no new refusal. All unrelated typed/canonical/no-context paths retain old bytes. If destination MC is unknown, local closure may add redundant but semantically required-safe source directives only to the affected known-context RAW root. Do not claim byte identity for that affected header. Existing complete-frame modified-save shadow refusals remain first and unchanged.

No global MC processor or new admission rule is introduced. Unresolved inherited tokens/other MC constructs remain legacy and are not claimed preserved. Known C3 source grants must not use this fallback. An explicit unavailable-origin case cannot be labeled a positive Q1511 preservation result.

#### Error, storage and work

Retain all existing parsing, typed dispatch, map, field/control/source resource, selected-child and modified-save errors at their original positions. New RAW metadata installation follows old complete constructor success. Metadata inability does not mask an older error or create a new valid-input MC refusal. Existing malformed synthetic metadata retains its owning metadata error, not a panic or arbitrary acceptance. No quota increase, Source allowance, reset, default-limit override or new Source read is authorized.

Count actual admission attribute/token visits, URI interning and link/region capacity, scope queries and depth, Arc clones, clipped/translated region vectors, metadata serialization and model clone bytes, root alias searches, header planning, map/payload copies and overlap. Retain namespaces and MC in separate arithmetic. Add real planned metadata/header sizes to existing source-copy planning and output reservations before allocation using existing owning resource paths. No whole-input XML clone, duplicated parser, per-byte map or fixed fake counter is selected. Do not call field_origins=None zero total work. Bytes never receives Source credit.

#### Fixed deciding evidence

Keep actual Source3 foreign991 admission and missing-definition failures immutable. On repaired source require all C3 shapes0/1/2/3 separately through NativeInsert, NativeAppend and NativeAppendBreak: foreign expanded URI/value991, source inherited Ignorable URI, unchanged Word-qualified companion markers, no invented comment991 owner, same raw QName/payload and no dependency widening. Exercise immediate, saved/reopened, subsequent operation and held source/host state. General full111 and the same-input installed Python use the same fixed operands and independently check effective URI contributions. Strict General point/pair and Native modern refusals remain.

Add focused existing lower controls for ordinary Bytes with no Field registry, genuine current Source, standalone/default/consumed-None, capture/slice/shell and BOM, inherited grants plus own blank/additional/rebound prefix, foreign occupied mc, alternative MC alias, sibling restoration, escaped URI/value spelling and opaque QName-valued payload. Include real emitted-parent compatible grants for byte-exact raw/map and a different/missing emitted context requiring only a local opening fix. Preserve typed math/revision/hyperlink precedence, complete-frame refusal, no-raw/empty cases and other MC/unresolved legacy controls. Source scope alone cannot qualify a new typed child.

Meaningful omissions independently remove namespace transport, current MC transport at capture/rebind, or local MC closure. Namespace omission must fail public C3 after actual foreign991 setup. MC omission must retain public success/foreign namespace and then fail the exact effective URI assertion, not a private-record parse or arbitrary error. Bypass of real-source capture checks must fail a genuine mismatched/current-input negative. Restore exact reviewed source and affected GREEN after every compiled mutation. No runtime, broad rerun, controller, fixture generation or harness baseline update occurs in this design phase.

#### Adoption boundary

This is the concrete minimum RAW-only direction and private operand revision proposed for different assessment. It deliberately leaves map-only/unproved MC origins legacy and does not claim to close F387 producer origins. The required captured Run, control, wrapper, hyperlink and revision routes in the successor4 handoff below are qualified paths, not the map-only legacy exception. Root must reconcile this finite scope with F374's actual required supported cases, adopt this exact record encoding and caller signatures and coordinate the eight-file union with F387 before source changes. A different reviewer must challenge complete C3 route coverage and every None/legacy boundary. Source4 remains frozen, no complete Native8 manifest or installed outcome exists, and all LOCAL/HLD/full microscope/final gates remain due. END.

### Q1518 independent RAW reader handoff

This preserves the contract4 reader handoff and adds TABLE-ADAPTERS.md to close review d9442d0e. It is not a new product implementation or test result. CONTRACT.md retains all prior clean pool/region, RAW record, local MC/namespace closure, error/work and Source bounds. This file owns the needed private signature and carrier replacements where contract3 stopped one consumer too early.

#### Concrete cursor representation and construction

ControlSourceCursor.source_map becomes Option<Arc<WordSourceMap>>. All existing initializers in WordFieldInput::cursor, AdmittedWordSource::controls, empty, take and bind_capture preserve their exact existing map under Some. The new RAW-only state alone uses None. It has input=Some(actual captured bytes), raw_mc=Some(the actual third capture fact), field_origins=None, initial_field_delivery=false, occurrences/simple_headers/simple_selectors empty, next/end zero and projected_aliases/selector flags false. It does not create a generated map, constructor occurrence, Field registry or Source role.

Select one substantive private constructor in existing document.rs:

```rust
fn ControlSourceCursor::for_captured_input<'b>(
    input: &'b [u8],
    sources: (Option<&WordFieldInput>, Option<&Arc<RawMcInput>>),
) -> Result<Option<ControlSourceCursor<'b>>>;
```

With Field input Some, execute its old cursor(input) Result first at the old position. The old map/length/resource error cannot be suppressed by RAW fallback. Independently attach the explicit RAW fact from this same capture, or the Field input's already retained RAW fact when that is the supplied actual capture path. No XML or pool equality discovers a match. With no Field input and a proved RAW fact, construct the concrete RAW-only state above. With neither, return None and retain the old parser path. RAW bounds inconsistency makes only the optional RAW fact incomplete/unavailable after old errors, never a new MC input refusal. All fact lifetimes come from the owned Arc and the actual same-call byte borrow, not another reader or original part offsets.

Every map-dependent cursor observation checks Some before using the map. In RAW-only mode captured_map, field_input, paragraph_word_facts, simple_header/selector and Field/property-source observations remain unavailable. They cannot use input=Some as a substitute for a map or registry. has_field_origins keeps its old meaning. A new private has_raw_context requires a real bound current input and RAW fact, not only a latent pool. empty/take do not mint physical authority. CURSOR-MAP-USES.json freezes all21 affected textual initializer/map-use rows. Preserve old Some behavior and all existing counters/Results exactly.

capture_element now requires real input, then independently determines whether requested old Field transport and/or RAW transport exists. Its explicit final capture_field_input argument is true for all existing reached Field-output paths. The added RAW-only inline branch in DRAWING-ADAPTERS.md uses false without changing any prior Field-output mode. The three new table adapter calls pass false, preserving their separate old captured_map operation without allocating a duplicate WordFieldInput/map. False suppresses only the second return member, never RAW or the underlying capture. This is a private mode with actual named consumers, not a new Source/grammar flag. It invokes the existing same-reader capture once. The old field map is constructed only when the actual old map and registry are present. Its independent third RAW member is produced from the successful current capture transcript even when the second WordFieldInput is None. No Field registry gate may discard that third member. bind_capture's optional map accepts this exact None state, retains its old Some-map validation and receives the actual third fact independently. An invalid Field map cannot generate Field observations merely because RAW input is bound.

#### Captured Run: exact next consumer

Replace only the existing input operand in the substantive private helper:

```rust
fn parse_run_raw_with_observation(
    raw: &[u8], word_prefixes: &[String],
    text_facts: Option<&mut Vec<ParsedWordText>>,
    sources: (Option<&WordFieldInput>, Option<&Arc<RawMcInput>>),
    ordinary: Option<&mut Option<WordOrdinaryFact>>,
) -> Result<CT_R>;
```

At text.rs22125 capture the triple. The call at22131 passes (mapped.as_ref(), raw_mc.as_ref()). Build the cursor through for_captured_input(raw, sources) before the unchanged Reader loop. Pass that cursor into the existing CT_R::from_xml_with_property_observation, whose signature stays unchanged. Thus an actual ordinary Bytes Run with no Field registry still has a genuine current RAW cursor when CT_R captures its w:pict at10750 and installs the Run RAW record. An enclosing paragraph with no direct literal RAW slot is not a substitute.

The compatibility parse_run_raw_with_input helper supplies (input, its actual retained RAW fact), while parse_run_raw supplies (None,None). The actual field_span_parts reparse at17077 keeps its existing generated/map-only status unless it has a separately retained current RAW fact. The actual hyperlink child Run at29620 must pass the third member from its own successful capture. All production and test references, including the two existing document observation tests, receive explicit tuples without changing assertions or source/getter policy. No new Field/property observation is enabled by the RAW-only cursor.

#### Hyperlink and inline-control transitive path

parse_hyperlink_children's existing input operand becomes the same borrowed sources tuple. It uses for_captured_input on its actual raw hyperlink buffer, then forwards each actual child capture triple into the Run or revision reader. The paragraph hyperlink caller supplies its just-captured third member. Actual tests/legacy callers use explicit None when no capture fact exists. collect_texts/collect_properties, old source facts, link admission, field results and error order do not change.

Likewise parse_inline_run and parse_inline_run_with_property in content_control.rs replace their existing input operand with this tuple. The latter constructs its actual cursor through for_captured_input(xml, sources), before its unchanged Reader and actual Run/simple-Field dispatch. The parse_content call at3456 forwards the real captured child triple. No new raw context grants a simple Field constructor origin. Existing later model-edit reparses with no retained current fact remain legacy, rather than borrowing another Run's descriptor. Cloned CT_R values retain their own RAW record for serialization through the existing model path.

#### Control rebind without Field origins

from_raw_with_mapped_context and from_raw_with_mapped_context_and_maps replace their captured_map operand by:

```rust
(Option<Arc<WordSourceMap>>, Option<Arc<RawMcInput>>)
```

Their argument count is unchanged. Preserve all old projected-alias/take and property-measurement-failure branches first. The fallback at content_control.rs2539 retains a parent with actual Field origins OR an actual bound RAW context. It must not filter out the latter. After old checks, bind the exact current raw bytes with the supplied actual optional map and independent third RAW member. When there is no parent cursor but this exact capture has a RAW fact, construct RAW-only state through for_captured_input after the old fallback checks. No unproved whole-parent interval is rebound as a child fact.

The actual callers in text.rs22205, content_control.rs3746 and placeholder.rs3125/3486 forward their existing captured map together with the actual same-capture RAW member. Existing no-context facade calls pass (None,None). Subsequent parse_content gets the real current cursor and captures its nested child context normally. It does not condition RAW transport on has_field_origins, mapped.is_some or source_maps collection. Typed control acceptance and the old property failure still decide their old branches. RAW presence itself cannot promote an otherwise declined control.

#### Wrapper slice and shell, independently of mapped

run_wrapper_paragraph_in replaces its existing mapped operand with the sources tuple. Unpack the old mapped value for wrapper_resource_failure, collect_properties and all old Field/source work. Execute those old checks exactly as before. Separately derive raw_mc.slice(content_start..content_end).with_shell(5,6) from the actual supplied fact after the existing bounds checks. These are the concrete private RawMcInput slice/shell operations defined by CONTRACT.md, not WordFieldInput methods gated on Some. They return optional/incomplete metadata on an unproved transform rather than a new old-path error.

Build paragraph_xml once in the same old order. Obtain paragraph_controls through for_captured_input(&paragraph_xml, (wrapped_field.as_ref(), wrapped_raw.as_ref())). This works when wrapped_field=None. Pass it to the existing CT_P read. The ordinary compatibility run_wrapper_paragraph facade passes (None,None) and retains its exact Result-to-Option policy.

The existing public raw_run_wrapper_content_in(self, raw) retains its exact complete-member pointer/range admission and namespace checks at text.rs19286. After those checks, its already captured owner RAW record can supply the actual member's ambient context to this private parser. Construct only the RAW fact for that actual retained member and known external owner context, not a Field map or original Source identity. Do not use an equal copy or arbitrary caller slice. Its public signature, None/error behavior and standalone raw_run_wrapper_content remain unchanged. The existing placeholder wrapper_text_runs caller at2058 forwards a current captured RAW operand where present. Genuine produced-map-only rewrites without it remain the separately disclosed legacy domain.

#### Revision immediate and deferred handoffs

The existing private input operand of CT_Revision::from_raw_with_input, from_raw_with_read_output, try_from_raw_with_read_output, try_from_raw, parse_accepted_revision_content and parse_revision_content_with_facts becomes the same sources tuple. Their public comparison/resolution APIs do not change. Resource/registry checks and old staged-map collection use sources.0 only. Do not allocate WordBlockSourceMaps merely because sources.1 is Some. The old Result/Option distinction, require_author and physical/semantic revision modes remain unchanged.

Both actual paragraph projection functions derive their RAW slice/shell independently of sources.0. After their old boundary/admission checks and one old paragraph buffer construction, for_captured_input receives the real paragraph bytes plus the two independently transformed operands. It supplies RAW-only controls when no Field input exists. This closes revision.rs2113 and the corresponding semantic projection at2065 without an artificial Field registry.

Add a private raw_mc: Option<Arc<RawMcInput>> to CT_Revision, whose existing fields are private. Install only after that actual revision constructor succeeds. Do not place it behind RevisionReadContext's weak Field registry. The existing read_context and its raw_map/maps/resource lifecycle are unchanged. physical_content_paragraph_mut at891 forwards this independent fact even when its old Field input is None. A stale Field registry is not permission to drop a still-current captured RAW fact or to revive a Field origin. Actual raw replacement invalidates this fact unless its known same-call slice/capture transform supplies the replacement. Genuine map-only normalization may remain None, but unmodified required actual captured revisions cannot be downgraded.

Initialize the private field at every existing CT_Revision literal. Preserve manual PartialEq's old semantic fields, without adding this transport record to revision identity. Clone performs the real additional Arc clone and charges it. Debug reports presence/extent if needed without changing old semantic identity. The actual nested revision calls pass each current capture's own third member, never their parent's unrelated raw fact. No external struct-literal API is broken because CT_Revision was not externally constructible by fields.

#### Caller freeze and directed controls

READER-CALLERS.json contains all76 textual references to the changed private families, including declarations and tests. Each legacy call's input becomes (old_input,None), or the old input's actual retained RAW fact when it is the same executing capture. Necessary Run/control/hyperlink/wrapper/revision captures pass their own explicit third member. These required cases are not the unproved produced-map exception. Preserve the original21 paragraph and49 transform inventories and all existing test assertions.

Add directed lower existing-carrier positives for actual ordinary Bytes with field_origins=None reaching captured Run -> w:pict RAW, the C3 textbox partner, actual inline control and hyperlink child, real wrapper content slice/shell and actual immediate/deferred revision content slice/shell. Require actual third RAW fact Some, Field member None and no Field registry/map/origin created, then exact foreign991 namespace and resolved inherited grant after serialization/reopen. Parent paragraph with no literal RAW slot must still succeed through the Run record. Exercise a real full source counterpart separately without equating its numeric budget with Bytes.

Retain old parser/typed refusal, map/resource and property failure partners for every changed reader family. Observe no new Field registry, original Source registration, Initial arena or constructor identity. A None fact, copied raw member or wrong current buffer cannot create preservation authority. A mutant discarding only the third member at the Run, control or wrapper/revision bridge must fail its specific effective-context assertion after real healthy setup. Restore exact source and existing scoped counters/old Results. No metadata parse failure, fake generated map or source/hash setup failure earns a semantic kill.

All other contract3 requirements remain unchanged, including pool/region arithmetic, exact RAW record format, no complete-root promotion, local cumulative URI closure, namespace/own-attribute preservation, real work/copy/capacity charges, no Source/quota credit, legacy unresolved/other-MC and genuinely unproved produced-map limits, all thirty cards, same-input Native/General/Python and final riders. Different affected assessment and Root union adoption remain necessary before any source application. END.

### Q1522 three table capture adapters

Affected successor only. Independent contract4 pass2 d9442d0ec23d545015cf6545cc11533ec44b988c9964a69a166d015a13ed32b9 has one remaining defect, missing actual table adapters and their namespace-insertion handback. All other contract4 clauses retain their scope. Root owns adoption. No product implementation or runtime occurs here.

#### Actual shipping union and source facts

The eight existing shipping lower files are document.rs, text.rs, content_control.rs, revision.rs, placeholder.rs, comments.rs, table.rs and drawing.rs. Native document.rs and Python test_core.py remain existing test carriers. No new module/file/public API is selected.

The frozen table source has three distinct actual sdt consumers:

| Existing capture | Existing namespace closure | Existing control call | Exact retained operands |
|---|---|---|---|
| table.rs3798 | 3806 | 3820 | Cell, raw_owner_bindings, prefixes, current control_facts, existing child_maps |
| table.rs4216 | 4224 | 4238 | Row, owner_bindings, prefixes, current control_facts, existing child_maps |
| table.rs4764 | 4772 | 4786 | Table, raw_owner_bindings, prefixes, current control_facts, existing child_maps |

Each old branch captures once, obtains its old captured_map, performs namespace closure, then attempts typed control construction and retains its existing fallback. The three references are already present in READER-CALLERS.json. They are shipping adapters, not merely a read-only table provider or a legacy None exception.

Read-only F387 source-owner coordination confirms its actual lower table.rs is the unchanged frozen Source22 and has no pending table edit. Its current bridge changes only lower text's adopted Publication mode and Native comparison. Future Q1511 application still requires explicit union acknowledgment, preserving actual selected Input, base, reader_prefix, physical_path and the old fallible call order through these insertions. No MC field is presumed to exist today.

#### Capture once without changing the old Field map

At each listed old capture, use the existing actual parent cursor when present to execute capture_element(reader,e,event_start,false). False is the concrete private capture_field_input mode. The actual capture still executes exactly once and returns captured bytes plus independent RAW fact. Its second Field output is None by request. When the parent is absent, execute the same old free capture_element once and use RAW None. Do not reparse or invoke a second capture to obtain MC.

Then execute the old facts.captured_map(reader,event_start..reader.buffer_position(),&captured) at its same old position. Its optional map, exact unchanged-capture proof, registry/resource behavior and numeric/source provenance are unchanged. In particular do not replace it with a newly built observed Field map and do not create then discard an extra Field input. Existing source and capture-map errors retain their old precedence.

Every old cursor.capture_element call retains capture_field_input=true for its existing reached Field-output mode. DRAWING-ADAPTERS.md specifies the additional RAW-only inline branch without changing the three table false modes, as frozen in CAPTURE-MODE-CALLERS.json. This preserves its old numeric transport. False only avoids the unnecessary second tuple member at these three new adapters. It never gates the third RAW member or the real capture. Actual additional source-range/MC metadata work is charged separately. No Source read or grammar mode is added.

#### Actual namespace producer, independent RAW sidecar

Keep the existing four-operand raw_with_external_bindings_and_map callable and return type for its existing users. Add one substantive shared private core in text.rs:

```rust
pub(crate) fn raw_with_external_bindings_and_context_map(
    raw: &[u8], external_bindings: &[(String,String)],
    emission: Option<&FieldXmlEmission>,
    source_map: Option<Arc<WordSourceMap>>,
    raw_mc: Option<&Arc<RawMcInput>>,
) -> Result<(Vec<u8>, Option<Arc<WordSourceMap>>, Option<Arc<RawMcInput>>)>;
```

The old helper delegates with RAW None and returns its original two members without another buffer or namespace scan. This is an existing compatibility facade, not a newly introduced forwarding-only construct. The new core owns the actual existing namespace-use scan, output decision, reservation and emission. Its two concrete consumer classes are the existing map-only callers and the three table RAW-context adapters. WordFieldInput::close_namespaces and the already affected document-body control route can reuse this same actual observer to satisfy their contract4 transport requirement.

At each table closure replace only the helper call, passing the same captured bytes, exact old binding vector, None emission, old captured_map and actual captured RAW member. Do not infer MC from the old map. With no binding additions, retain the old bytes/map and the current RAW fact. With additions, use the same executing raw_with_root_bindings_and_map_in producer at text.rs31868. Extend that existing private producer by one optional borrowed observation operand carrying the incoming RAW fact and an output slot. The exact new final operand is raw_mc_observation: Option<(&Arc<RawMcInput>, &mut Option<Arc<RawMcInput>>)>. Keep its existing first five operands and two-member return unchanged. The new context core requests that borrowed observation only when its incoming RAW fact exists, then returns the completed output slot as its third member. All old internal calls pass None. This producer already has start/end, the actual emitted element payload, delimiter positions, final length and exact output construction. No new reader or output search is required.

After its complete old output/map Result succeeds, record the actual copied prefix, replaced/generated opening interval and copied suffix. For the existing insertion-only shape, shift regions through the actual insertion point/length. For the existing canonicalized-opening branch, keep the real source root context associated with the actual same-call root event and translate suffix/descendant regions through the concrete replacement interval. The root's copied semantic attributes are the actual event operands. New namespace declarations and canonicalized punctuation do not create a grant. Any unproved coordinate becomes incomplete optional metadata, not a new error or new Source origin. The old no-root/empty-binding Results remain unchanged.

The RAW transform uses these executing producer positions even when source_map=None. It must not obtain a fake Generated map merely to represent MC, nor infer the transform from numerical Source pieces, byte equality or old original offsets. Keep both the old numeric map and RAW sidecar separate. Old map errors finish before optional RAW completeness is considered. Count the actual observer storage and checked transform work, not an assumed constant.

#### Typed control handback

After the same old namespace call succeeds, pass the resulting pair (old captured_map, transformed_raw_mc) into the revised from_raw_with_mapped_context_and_maps, preserving the exact Cell/Row/Table owner and old prefixes/parent cursor/child_maps. The real transformed raw buffer is the input to the RAW-only cursor bind. No same-length parent context substitutes for this fact.

Typed control acceptance, property failures, child source maps and fallback/raw placement stay in their old order. If there is no Field registry, the old map remains None while actual known RAW context still reaches the control reader. If the old control is declined, retain the old fallback and its correctly owned RAW context as contract4 already requires. The extension cannot make a declined control typed or qualify unknown Word/foreign grammar. Generated namespace bytes never renew FieldProducerRead or alter F387's actual selected/base/reader-prefix/path context.

#### Directed existing-carrier discriminators

Add an ordinary Bytes case with field_origins=None and actual inherited foreign namespace plus resolved MC grant on the containing physical part/body. Include a control nested through a real table cell, with a Run RAW w:pict/textbox and the fixed foreign reference991. Exercise the three actual Cell/Row/Table adapter owners separately, not just a document-body sdt. Require the independent capture RAW fact and transformed RAW fact Some, old captured_map None and no Field registry/input/map manufactured. After serialization/reopen require exact foreign expanded name/value991, actual inherited Ignorable URI, unchanged raw QName/payload, normal companion IDs and successful unchanged typed property/control semantics.

Use a separately real current Source partner on the same physical shapes. Assert old numeric map, actual selected Input/base/reader prefix/path and resource behavior alongside the independent RAW predicate. Do not call Bytes equivalent to Source because XML agrees. Retain fixed old malformed/property/control and namespace errors, and verify the exact old first error when a later impossible RAW fact is paired with it. No new error or arbitrary Err passes the positive.

An omission of only this table RAW capture or only the namespace-produced RAW handback must leave healthy setup and old typed/map premises intact, then fail the effective namespace/MC predicate at that specific adapter. It must not kill through a tuple compile failure, private-record parse, source hash or fake registry check. Preserve same-input Native modes, General/Python roles, immediate/reopen/held state, old actual Source3 frontiers and all thirty cards. Exact compiled mutations, restoration and runtime remain future separately granted work.

#### Unchanged boundaries

All contract4 pool/regions, RAW reserved encoding, tuple readers, None/legacy limits, old typed/Field Results, local cumulative URI closure, ordinary modified-save guards, real work/storage/copies, no Source/quota/credit, F387 provenance separation and final riders remain binding. This successor changes only the missing adapter union, concrete namespace observation and the private capture output mode needed to preserve the old map path. Different affected assessment and Root adoption are required before application. END.

### Q1525 drawing capture adapter closure

Affected successor only, after independent pass3 D1. Existing drawing.rs is the eighth lower shipping file. Contract5's three table false-mode adapters, old captured_map and namespace/control handoff are unchanged. All other clean contract4/5 clauses retain their bounded applicability. No implementation or runtime is performed.

#### Existing two capture sites

At drawing.rs2436 the existing Inline branch captures only when read_output and cursor are both present. At2482 the Anchor branch captures whenever cursor exists. Both existing calls receive capture_field_input=true and destructure all three members. The fallback remains one old free capture and unavailable RAW fact. Numeric maps and Field inputs are never synthesized for the third member.

The Inline branch additionally needs RAW capture when read_output=None but the actual cursor has known current RAW context. In that new branch only, use capture_field_input=false. This retains its actual third member without activating old numeric output collection or constructing a Field map. The old reached branch remains true, with its exact captured map semantics. No cursor or no actual RAW fact preserves the old free capture and explicit unavailable context. CAPTURE-MODE-CALLERS.json records this mode split, rather than falsely describing every new branch as old true behavior.

Namespace closure reuses the same real context-aware core selected in TABLE-ADAPTERS.md. Do not re-run the capture or infer a fact from captured.projection_parts(). The exact current capture's RAW member accompanies its actual closure, independently of whether the old Field input exists. Keep bindings versus lost_bindings at their current two distinct uses. Preserve the old namespace/error/reservation order and all actual docPr/image/chart observations.

#### Inline retained owner

CT_Inline::from_xml_admitted at2449 stays the same typed reader with no new recursive textbox admission. Its inline shape text remains the existing opaque domain, not a newly supported text-body parser. The known RAW member is nevertheless not silently dropped: the actual retained inline raw_xml producer closes known inherited MC locally on that real root through the already selected RAW materializer, using the same source namespace operands and actual namespace insertion transcript. The old numeric retained.inline map remains exactly the old map role. Newly generated header bytes remain generated and obtain no original Source credit. Own namespaces, attributes, MC tokens, opaque QName values and child bytes retain the contract's local closure laws.

No public model field or new context getter is needed: the stored raw XML becomes self-contained for its known source grants. The fact drops after the actual stored owner is produced. Unknown/unresolved/absent origin keeps the expressly unqualified legacy behavior, not a false full MC claim. A future edited inline model that abandons retained raw XML stays its existing typed writer path. There is no blanket foreign or inline-text admission extension.

#### Anchor reparse and real textbox body

The actual CT_Anchor::from_xml_admitted_in at1013 is private. Replace its current mapped operand by:

```rust
sources: Option<(
    Option<&WordFieldInput>, Option<&Arc<RawMcInput>>, &[u8]
)>
```

The actual call at2503 supplies the scoped_raw slice and the two independent same-call operands. The old Field-Some namespace path still executes its old close_namespaces Result first. It carries the independent RAW fact through that actual producer. Field-None plus RAW-Some uses the same context-aware namespace core with numeric map None. Field/RAW both absent leaves cursor unavailable as before. The private from_xml_admitted facade still passes None. No public signature changes.

At1018 construct the cursor with the already selected for_captured_input(scoped_raw,(field,raw_mc)), retaining the old Field error first. The RAW-only state has actual current bytes, no map, no registry and no new Source. AnchorAttributes and all existing child classification remain in their old order. Its actual TextBox action at1194 forwards that cursor to text_box_body, so a genuine known RAW capture is not downgraded merely because no Field input exists.

#### Existing namespace capture inside text_box_body

text_box_body at1928 currently captures through capture_ns_element, obtains only field_input and builds controls only through that optional Field input. Extend this actual same NsReader capture and writer, rather than replacing it with a second parser or bypassing its namespace resolver.

The private capture_ns_element gains one optional borrowed observation:

```rust
Option<(&ControlSourceCursor<'_>, u64, &mut Option<Arc<RawMcInput>>)>
```

The integer is the actual already passed event_start, not a guessed root offset. All existing unrelated calls, including ShapeProperties capture, pass None. text_box_body requests the observation only from its actual bound cursor. The old capture writes the same events and updates the same namespace resolver. Beside each already reached read/write event, retain the actual consumed before/after and produced Writer buffer before/after positions, with the actual Start/Empty/End/Other event category. Include its actual consumed initial Start. No additional reader call, source scan or copied XML is selected.

The existing document.rs RAW capture transformer consumes that concrete event transcript through a private method on ControlSourceCursor:

```rust
fn raw_context_from_ns_capture(
    &self, reader: &Reader<&[u8]>, captured: Range<u64>,
    events: &[(Range<u64>, Range<usize>, u8)], produced_len: usize,
) -> Option<Arc<RawMcInput>>;
```

Use event codes 0 Start, 1 Empty, 2 End, 3 Other. The existing same-reader relation establishes physical displacement, exactly as current field_input already accepts this NsReader at1950. The pool/regions and actual source/output events establish the RAW transform. This method does not call captured_map, borrow a registry or interpret Source pieces. It performs only the already selected checked capture transformation. No facts are returned before the old capture succeeds. Unknown transform stays incomplete/unavailable without replacing the old Result.

text_box_body retains its old field_input call and old numeric semantics. Its actual new RAW member travels through the same real namespace closure as the old captured bytes. Then for_captured_input(&raw,(field,raw_mc)) supplies either the old Field cursor or a real RAW-only cursor to CT_Body::from_xml_with_prefixes_and_owner_bindings_until at1978. The existing prefixes, txbxContent terminator and typed body/control/paragraph dispatch are unchanged. This closes the complete Anchor -> actual textbox -> paragraph/Run RAW path, without inventing a Field registry or map.

The retained Anchor raw_xml at2526 receives the same local source-grant closure as the retained Inline owner, using lost_bindings at that old storage producer. This is the actual retained RAW root, not a complete paragraph frame. Preserve retained.anchor's existing read_output-dependent numeric map collection, original Input/route observation and old typed/source behavior. No additional Field getter, constructor ingress or Source allowance is introduced.

#### Fixed coverage and legacy limits

Existing lower carriers must separately exercise old Inline true mode, new Inline RAW-only false mode and Anchor true mode with Field input absent but actual RAW present. Require no Field map/registry manufactured. Include a genuine supported Anchor textbox whose Run RAW atom inherits the fixed foreign namespace and resolved MC grant, immediate and saved/reopened. Include an opaque Inline payload partner without claiming typed inline-text support. Check exact own QName/value and MC URI, old retained numeric-map roles and unchanged image/docPr/chart facts.

Preserve old namespace/attribute/typed/Source/resource errors and existing read_output=None behavior outside the newly known RAW context. Add an omission of only the third drawing member or textbox namespace-capture observation that fails its effective-context assertion after healthy setup. No compile error or changed admission earns a kill. Already unproved map-only/other-MC/unresolved origins remain the previous explicit legacy boundary, not an excuse to drop these real known captures.

All actual source additions are within the eight existing shipping files. F387's author confirms drawing.rs is frozen at Source22 with no pending edit. Root must acknowledge the actual future union, preserving its selected Input/base/reader_prefix/physical_path and old fallible order. No new framework, model field, public API, module, parser or runtime grant follows. END.

### Read-only source-owner facts and remaining limits

The F387 author reports that its actual lower Source22 remains frozen, including document.rs. Its current bridge candidate changes lower text.rs's adopted comparison_source_observed(publication: bool) mode and Native comparison. It has no pending WordFieldInput/ControlSourceCursor edit and no resolved MC field. WordFieldInput has initial_delivery/map/registry. slice and with_shell preserve the existing map relation, with generated wrapper pieces. bind_capture preserves delivery/occurrence bounds and resets selector-only facts. FieldProducerRead separately owns actual selected/base/reader-prefix/physical-path/route, produced mode, completion ownership and opening override. Q1511 must preserve that same-reader handoff and receive explicit Root union acknowledgment before application.

This packet deliberately does not infer MC grants from WordSourceMap and does not add a producer recorder or global MC framework. The eight shipping lower files are document, text, content_control, revision, placeholder, comments, table and drawing. Contract5 TABLE-ADAPTERS.md owns the three added table capture/namespace/control routes. Known physical admission/capture/slice/shell paths get the independent fact. Existing produced-map callers without it pass None explicitly and retain unqualified legacy behavior. The required C3 whole-source/table/textbox/RAW capture routes cannot use that None fallback and claim success.

The root RAW record has its own reserved position and contains no slot indices or XML clone. This avoids equality-based reassociation after model edits. It is not a complete paragraph root frame. A different reviewer must check the exact reserved-position handling, every actual metadata consumer and necessary C3 route before Root applies any source. Produced mixed-owner synthetic paths have no blanket full-context preservation claim. All old Source and F387 policy origins remain separate.

No full acceptance, successful private implementation or runtime result is claimed. The author is recused from the future contract review. END.

Read-only successor5 coordination confirms F387 table.rs remains its frozen Source22 with no pending table edit. Root table bytes are separately pinned. Actual Input/base/reader_prefix/physical_path and old errors through insertion remain mandatory in the future union.

Contract6 read-only coordination confirms F387 drawing.rs is unchanged Source22, with no pending drawing edit. DRAWING-ADAPTERS.md owns its two capture and real textbox/retained-owner handoffs. Eight-file future union acknowledgment remains required.


### Q1561, Q1562 and Q1566 adopted resource closure

Root adopts the complete selected private resource mechanism and focused controls below under the standing fix-all ruling. Different affected contract pass2, 2ebe0002f7a5258288d6fdc2066a85c030f0733e184c27470b9deed51e7f0529, reports zero defects, zero smells and zero nitpicks. Proposal2 manifest c2c93bc92b31847c7067394a7e5566d60ba496df95016e89b685aac6e1cd200f authenticates the source-cited decision. This amendment supersedes only earlier unowned RAW work and overbroad new-record allowance treatment. Existing eight-file transport, public compatibility, fixed C3 facts and final acceptance obligations remain. The owner must acknowledge this canonical revision before source completion. No runtime result follows from contract adoption.

### One selected mechanism

Use one concrete private per-operation RAW work and size-plan receipt. It records real work for every route. It carries a remaining-budget loan only where the old route already has a hard budget. Ordinary Vec serialization and retained-model views keep their old unbounded policy when no hard budget exists. None of these receipts grants Field input, Original correspondence, Source success, an input allowance, a namespace interpretation or publication coverage.

Keep immutable RawMcInput facts separate from this work receipt. Add a private coupled RawMcCapture containing the real fact Arc and the active work-receipt Arc. WordFieldInput and ControlSourceCursor carry this coupled operand where they currently carry optional RAW input. Their Field map and registry stay separate. AdmittedWordSource owns the active receipt. CT_Revision retains only the immutable fact, never a live receipt or a remaining-budget credential. Reserved P/R XML records contain no budget, receipt id, slot index or Source authority.

RawMcWork has checked actual counters and size plans, optional capture/insertion remaining amounts, and a sticky pending resource cause. None means the old policy is unbounded, not a zero allowance and not zero work. The two actual bounded origins are OriginalCaptureWork's old admission guard and ScopedWordOperation's old capture/insertion guards. Do not add a RAW quota or increase any existing formula or factor.

### Concrete private operands

The proposed data, not an existing API, is:

```rust
struct RawMcCapture {
    input: Arc<RawMcInput>,
    work: Arc<Mutex<RawMcWork>>,
}
struct RawMcWork {
    capture_remaining: Option<usize>,
    insertion_remaining: Option<usize>,
    measured: RawMcCost,
    pending_resource: Option<String>,
}
```

The concrete RawMcCost fields are admission event/attribute/token visits, URI lookup/comparison visits and bytes read/copied, link writes/capacity bytes, region writes/capacity bytes, scope queries/region visits/link visits, Arc clones, translated region bytes, record planned/copied bytes, alias probes, planned/generated header bytes, retained bytes copied, planned map slots/map capacity bytes, live bytes and peak live bytes. Count capacity using each real completed Vec/String, not its serialized length. Use checked arithmetic with an invalid observation flag. Planned allocation length overflow still follows the owning checked resource error. Do not change the old allocator failure policy merely to add observations.

RawMcCost is a concrete checked counter/size record for the named real operations below. RawMcCapture replaces the free RAW fact operand in the existing private two-member sources tuple. This reduces the invalid case of a fact without its active work owner. It is used by actual captures and actual retained-model views today. It is not a forwarding API or a Source wrapper. Do not put this coupled type in retained model fields. They keep only the immutable fact.

OriginalCaptureWork::admit must retain its checked ceiling and prior needed amount instead of returning and discarding them. A receipt borrows the remaining amount and records added demand against that same ceiling. For scoped work, prepare_part's existing capture/insertion counters and allowances remain the owner. A short-lived loan debits those exact counters on all outcomes. Do not hold a mutable borrow of the whole operation or a Field registry lock across recursive readers. Borrow the concrete counter fields only after check_source and old map preparation, or retain the exact existing standalone owner with the cached constructor pair.

A private cached-budget discriminator names standalone admitted owner versus scoped owner. It is resource routing, not a new Source kind. Some(admitted.constructors) retains the former. Original-range prepare constructors use the latter. None still executes its old actual full admission when read. The two actual constructors-only adapters require an explicit loan. They cannot invent a default ceiling. repeat_source and the empty replacement path share the existing owner, so cloning constructor facts never resets remaining work. A new full admission occurs only on routes that already execute that old guard, not merely to fund MC.

The loan is not input credit. It never updates constructor_allowance, NormalizedOutputWork.allowance, original_source_ranges, FieldOriginRegistry membership, or any Source publication range. Existing policy-inventory admission of generated bytes remains policy inventory and cannot register those bytes as Source. The retained ceiling constrains additional work within that already existing guard only.

### Actual old owners and exact handoffs

Paths and lines below name the frozen worker. All are in crates/rdocx-oxml/src.

| Current route | Actual existing owner | Required private handoff |
|---|---|---|
| document.rs9767 admit_original_capture_records, then9956 admit_word_input | OriginalCaptureWork::admit at9387 checks needed against the existing retained_owner_work allowance | Retain its checked remaining capture amount with the constructor result. Pass the actual receipt into classification and the resulting AdmittedWordSource. Do not recompute credit from newly generated metadata. |
| document.rs9812 admit_reader_source and9904 admit_actual_field_reader | Their actual plan_capture_with_context result and capture.admit | Retain the same checked owner after the old Result succeeds. Field registry resource marking keeps its existing classification. |
| document.rs6383 ScopedWordSource::admitted_word_source cached Some path | The actual producer either obtained constructors from an admitted buffer or from ScopedWordOperation::prepare_part | Cache the budget-owner operand alongside, not inside, ConstructorFailures. Standalone admitted producers retain their actual existing admission owner. Original-range producers identify the existing scoped capture/insertion owner. Never initialize a fresh allowance merely because the constructor cache is reused. |
| document.rs6383 cached None path | The old full admit_word_source path already executes its independent admission guard | Preserve that actual old admission and its owner. Do not substitute FieldXmlEmission or manufacture a Field registry. |
| document.rs9299 document_block | prepare at9097 and prepare_part, with the scoped guards at9229-9245 | Loan remaining amounts from the already checked scoped counters into the actual admitted reader. Original maps and generated shell handling are unchanged. |
| placeholder.rs3406 constructors-present scoped replacement | The actual prepare caller that supplied constructors and source_map | Extend that existing private tuple with the same scoped work operand. Preserve the old constructor/map selection and error order. No default owner or arbitrary maximum value is accepted. |
| text.rs Raw-only for_captured_input and table/drawing captures | The parent's actual admission receipt even when its Field map and registry are absent | Carry the coupled capture/work operand. RAW-only remains map None and registry None. Namespace evidence never funds a Field allowance. |
| text.rs retained member getter and run_wrapper_paragraph_in | No old mutable hard-budget owner exists when Field/work are absent | Use a local unbounded receipt plus exact checked Vec size plans. Preserve the current member-pointer and complete-slice checks. Record nonzero work. Do not invent a hard quota or turn the disabled Field ledger into a zero-byte quota. |
| text.rs6575 FieldXmlEmission, text11248 run Source growth | Existing enabled output reservation and existing run source_budget respectively | Reserve actual new demand through those owners where present. Disabled emission remains disabled. Ordinary Vec mode still plans and reserves its real buffers and records all work, without a new hard cap. |

The four cached reader consumers are source_document at8256, source_notes at8343, template_row_replaceable_texts at8636, and parse_source_paragraph_with_properties at8825. Their existing check_source and map preparation stay first. Each obtains the budget operand associated with this actual source before classification. The private cached constructor operand becomes a coupled constructor/owner pair. ConstructorFailures remains immutable constructor policy and contains no MC fact or mutable work.

A producer that only inventories constructors for a later cached read uses policy-only delivery while retaining the already checked owner operand. It must not decode and allocate the new MC fact merely to discard it. The later real reader uses retained delivery and the same owner, so it pays its actual work once without a renewed ceiling. There is no generic missing-owner-to-unbounded fallback. Only the named old unbounded Vec or retained-model roles construct an unbounded receipt.

All current cache producers must be migrated explicitly. Some(admitted.constructors) sites carry that admitted buffer's actual owner. source_part and source use the scoped owner associated with their existing prepare call. close_source_namespaces carries the owner returned by its already executed admission. compose_sources and materialize_source carry the owner of their already checked admitted assembly. Constructors None keeps its old deferred admission. No whole-source equality, address registry or inferred Source origin selects an owner.

A scoped loan does not duplicate a ceiling. The operation retains exclusive mutable ownership while the real reader runs. The receipt receives only the old remaining amount. Commit actual new spending on every outcome before returning, including failed attempts. A standalone cached owner retains its live cumulative spending across reads. Nested captures, slices and shells share the same active receipt rather than restarting it. Model records and retained facts do not keep an operation loan alive after the reader returns.

### Result and error rules

Proof unavailable and resource refused are different states. Option-returning proof helpers may still return None for an unproved physical transform. A failed bounded reservation instead latches its owning resource cause in the active receipt and stops further new RAW allocation. It must not become an apparently successful legacy fallback.

The admission pass can encounter a new RAW reservation failure before an old input or constructor failure is known. In that case it stops optional RAW construction but completes the old qualification/reader path. Return the old reached input, map, property, constructor or modified-save error if that old path fails. Only an old successful result can publish the pending RAW resource failure. Do not mark FieldOriginRegistry early and thereby preempt its old error checks. With no registry, the actual outer Result owner still checks the receipt before returning or publishing the candidate.

AdmittedWordSource and the actual part/paragraph/run reader boundary retain the receipt until their old result is settled. Private nullable controls/revisions continue their old None policy, while their parent receipt remains live. The outer successful reader cannot drop a pending bounded failure. The public retained-model Option view preserves its old optional failure shape, has no invented hard quota, and cannot silently substitute incomplete MC after a real checked size failure. No public error API changes.

For output, retain old local namespace, map, typed-dispatch and shadow-refusal checks before the new RAW materializer. Existing errors keep their payload and relative order. A real bounded allocation refusal at the newly reached materialization remains a resource error. Do not claim that unrelated later writer branches ran or would outrank that reached allocation failure. The old source-first and empty/mandatory-prefix controls remain mandatory.

### Accounting and preallocation

Keep units and enforcement domains separate. Do not sum arbitrary operation counts or allocator bookkeeping into an XML-byte ceiling and call that the old quota. Existing capture-work demand includes the real additional captured binding/record bytes and source-byte copying/visiting in that domain. Existing output reservations receive actual additional output bytes. Link/region geometry, fixed receipt/Arc overhead, query counts and storage capacities remain explicitly measured and checked for representable allocation sizes. They do not create a new hard memory or CPU quota where the old path had none. No observation supplies credit. Ordinary unbounded operations still perform real checked size planning and Vec reservation.

Capture only a nonallocating same-reader coordinate at P/R opening. Resolve and serialize its scope after the old successful owner read, and only if it actually retains an affected RAW atom. This avoids copying a grant list for every no-RAW typed owner. Scope regions should retain their real parent-region relation so binary search plus ancestor walking can restore a sibling scope without rescanning all closed siblings. This is private physical geometry, not a Source map or a retained XML slot index. Count actual query visits and depth. URI interning must expose its real comparisons/visited bytes if using the current explicit scan, or truthfully record lookup calls and key bytes if a standard map is selected. Do not claim hidden standard-library probes were observed or assert an unearned linear bound.

Every real operation records its own visits and demand. Record admission attributes and tokens, URI interning comparisons, link and region capacity, scope-query visits/depth, Arc clones, clipped/transformed region vectors, namespace-record encoding, metadata model clones, alias probes, header/map planning, copied ranges and string bytes, and simultaneously live old/new buffers. Separate requested plan bytes, actual copied bytes and actual Vec/String capacities. No cap or allowance is derived from the observation values.

Plans use checked lengths and concrete element sizes before Vec reservation or allocation. Use the old owner's reserve/debit path when bounded, and ordinary checked Vec reservation when unbounded. Account actual capacity and overlap afterward as well. Do not label a requested length as measured capacity. A failed attempt keeps its real planning and allocation observations. No quota reset, alternate Source allowance or forced enabled FieldXmlEmission is introduced.

Coalesce RAW regions when the resolved scope and completeness do not change. A plain nested element need not allocate a duplicate region. Continue using the actual already executing admission events and namespace undo. Unknown transforms remain explicitly partial/unavailable. There is no second XML scan or MC grammar clone. Linear interning and lookup probes, if retained, must be counted and bounded on the routes that already have bounds, not called free O(1).

Resource-only tuple-returning admission consumers that discard RAW data must not construct and then discard an unowned RAW plan. Introduce an explicit private delivery operand for policy-only versus retained RAW input in the existing admission core. Both have actual named consumers. It is not a Source mode or feature flag. Policy-only runs all old qualification and resource checks and skips only the new unused MC producer. Every actual complete-input reader that needs RAW context must use retained delivery and retain its receipt through the reader result. In particular audit checked full-fragment factories before assigning them policy-only. Consumed/default paths with genuinely unavailable physical root context keep that explicit legacy boundary. A required C3 route cannot use policy-only or None and claim success.

### Header and map closure

Replace raw_with_retained_context's allocate-as-it-goes behavior by a concrete local size/segment plan at the actual reached RAW consumer. The plan borrows copied source spans and represents only added or replaced opening pieces as generated. It computes exact escaped attribute/name/token growth and checked output/map capacities before materialization. Caller-supplied map None remains None. A supplied numeric map retains copied prefix/payload/suffix relations through those exact segments, with no Original credit for generated bytes.

The compatible path returns the old raw bytes/map without a new whole-record clone. Absent context takes the old namespace-only path with no new MC reader or copy. Known emitted URI grants and compatible namespaces permit the exact fast path. Otherwise only the real RAW opening changes. Keep typed math/revision/hyperlink precedence and the old shadow check first.

Preserve an existing Ignorable attribute's lexical value bytes and token order. Append only the new required aliases, rather than normalizing existing entity spellings or whitespace with join. URI identity remains decoded once. A conflicting or foreign mc prefix receives a fresh noncapturing alias. Own blank/rebinding cannot erase an ancestor's already resolved URI. Actual emitted starts, not namespace guarantee bits, establish destination grants.

Validate the exact reserved position and unchanged root-record vocabulary, version, status and counted attribute roster. A same-position different tag is not a context record. Absent status cannot invent known grants. Keep owning malformed-metadata errors, with no promotion of ordinary same-tag input payload to internal metadata.

Decode a paragraph's reserved record once per actual writer invocation and carry the borrowed result in ParagraphBoundary. Do not reparse and recopy it for every run boundary. Count the actual plan and model-record bytes even when no Field exists. A retained revision stores facts only. Its later semantic view obtains a new active receipt from that actual caller and forwards the old fact even if the weak Field registry has expired.

Active handoffs record their real Arc clones in RawMcWork. Model-only P/R metadata Vec cloning and CT_Revision fact Arc cloning keep their old unbounded clone policy. Count them through a private extension of the existing debug clone-observation state and real clone callees, without changing the public eight-row return API or any Source budget. No new production global state or MC authority comes from observations.

### Q1562 exact exclusion

The proposed single hunk excludes only an actual new reserved RAW context record from CT_R's old raw_bytes allowance. It preserves all prior payload and prior root-attribute accounting. A missing position entry and an ordinary-position element with the same lexical tag remain counted. It neither subtracts unrelated metadata nor creates a new allowance from the new record's length, URI list or budget observations.


Q1566 corrects only this allowance discriminator. Require both the new reserved position and the exact unqualified rdocxRootAttributes name followed by an XML name delimiter. The private inline byte check accepts space, tab, carriage return, line feed, slash or closing angle bracket after that complete name. It does not scan XML, decode attributes or replace the owning metadata validation. A reserved-position rdocxRootAttributesOther, prefixed name, truncated name or suffix lookalike remains counted. The existing public is_root_attribute_record function and every existing caller remain unchanged. Earlier root records at their prior positions remain counted. Malformed actual metadata still reaches its existing owning validation and error order.

The full candidate and inverse are supplied for this hunk only. It is not applied. All real new metadata and header work is separately accounted through the selected receipt and existing reservations above.

### Implementation boundary and deciding evidence

All changes stay in the eight existing lower files and existing Native/Python carriers. New private work/capture data has actual standalone admission, scoped parsing and unbounded model-view consumers. No trait, public API, new Source kind, module, registry, input authority, numeric quota or allowance increase is selected. The current compiler-fix2 source is immutable until this material proposal is adopted after different assessment.

The next source checkpoint must include all receipt/initializer/Result/owner consumers and the focused controls listed separately. It still requires affected CHECK, then real lower/Native/Python qualification, meaningful omissions, the F387 union and final riders. Actual CHECK2 is typing only. Public C3 all four shapes and three Native modes, comment991 remaining foreign and undefined, original30 cards and Source4 assertions remain unchanged.

#### Deciding resource controls

All controls remain prospective until actual execution.

| Group | Independent fixed setup and decision |
|---|---|
| R1 ordinary no Field | Parse a qualified full paragraph with inherited foreign RAW leaf and resolved MC. Actual registry/map absence must coexist with nonzero receipt visits, copied bytes and capacity. Require the exact foreign URI/value and no typed comment991. |
| R2 genuine current Source | Use the actual scoped source producer and reader, preserving source identity and the existing owner ceiling. Require a live bounded receipt and unchanged Field input/allowance observations, not a Source fabricated from Bytes. |
| R3 cached owner | Repeat the actual cached read/child capture. Constructor reuse must retain owner and cumulative new spending. No newly initialized ceiling, equality-based lookup or budget reset may pass. |
| R4 two constructors-only routes | Reach document_block and actual scoped replacement after their real prepare checks. Require the same existing capture/insertion owner, exact old map and old error. |
| R5 RAW-only capture | Use for_captured_input with the coupled RAW operand and no Field. True/false table and drawing modes must retain RAW context without a map or registry. |
| R6 transforms | Same-reader capture, checked slice, generated shell and namespace-opening transform retain exact scope. A genuine mismatched reader/captured input produces unavailable proof, not a successful grant or a swallowed bounded failure. |
| R7 defaults and BOM | Actual admitted BOM and default-namespace partners retain offset/scope. Consumed-root unavailable context remains explicitly unqualified and keeps its old result. Establish the ordinary admission premise first. |
| R8 scope laws | Inherited grant plus own blank, extra token, rebound prefix and sibling restore preserve the fixed URI set. No namespace-only operand claims an inherited MC directive. |
| R9 alias/lexical laws | Foreign occupied mc, alternative MC prefix, escaped URI and escaped own Ignorable tokens keep exact payload and lexical old value. Only the independently required alias addition may differ. |
| R10 compatible fast path | Actual emitted parent contains the fixed grants and bindings. Require exact raw bytes/map and no new whole-record allocation. A missing/different emitted context changes only the affected opening and its generated map segments. |
| R11 policy-only role | A real resource-only admission consumer skips the unused MC producer while retaining all old qualification work. No retained C3 reader may use this role. Report old and new work separately, not zero total Bytes work. |
| R12 bounded failure | Use an actual existing owner and a fixed cost that exceeds its remaining capacity. Require owning resource failure and nonzero failed-attempt work. Optional proof None cannot become success. An old reached malformed/map/refusal competitor still keeps its exact old cause. |
| R13 unbounded partner | The same ordinary Vec/model-view role has no old hard budget. Require real nonzero work and exact reserved capacities, with no fake zero Field failure and no invented quota. |
| R14 Q1562 accounting | Prior root records, payload, missing-position legacy bytes and ordinary-position same-tag payload retain their old contribution. Only the exact new reserved metadata record is excluded. Fixed partners cover that exact tag, reserved-position rdocxRootAttributesOther, ordinary-position exact tag, missing-position exact tag and prior-position root metadata. All partners except the actual new record keep their full old byte contribution. Adding the new record cannot increase the old allowance. |
| R15 output demand/map | Real new MC header bytes are reserved before allocation through an existing bounded output owner where enabled. Generated segments receive no Source credit. Exact retained suffix/payload relations and old prefix demand remain. |
| R16 record model behavior | New records are hidden from root replay and complete-frame discovery, survive clone/filter/shift, and never become a raw child ordinal or dependency. Malformed reserved records retain an owning metadata error. |
| R17 model clone work | Actual P/R metadata Vec clones and revision fact Arc clones produce nonzero private clone observations. Existing public clone rows, no-metadata old observations and Source allowances remain unchanged. |
| R18 old branches | Typed math/revision/hyperlink precedence, property policy, no-RAW/empty cases, old namespace/attribute/resource errors and intentional modified-save shadow refusals remain. Other MC and unresolved contexts stay the explicit legacy domain. |
| R19 public C3 | Every original shape0/1/2/3 through NativeInsert, NativeAppend and NativeAppendBreak retains foreign expanded URI/value991, exact Word companion markers, no invented owner991, exact raw QName/payload, source/host held state, save/reopen and a subsequent operation. |
| R20 General and installed parity | General full111 and same-input Python use the exact fixed input and effective URI assertions. Preserve modern Native/General refusals. These remain actual runtime and installed gates, not inherited from CHECK2. |

Meaningful omissions remain separate. Remove namespace transport only and require public C3's namespace assertion to decide after healthy setup. Remove only resolved MC handoff/materialization and require its URI assertion while ordinary success/foreign namespace still holds. Bypass the actual current-reader capture proof and require its genuine mismatched-input negative. A compile error, setup failure or arbitrary Err is not a kill. Restore exact reviewed source and affected healthy controls after each actual mutation.


### Q1569 and Q1573 adopted outer Result ownership closure

Root adopts the complete boundary and concrete caller closure below after independent affected contract pass2, 785ea707898a3225e8caf99890c3117ac7f2d462774c5278f07c2fcd6b9e0fb5, reports zero defects, zero smells and zero nitpicks. Proposal2 manifest1f097264b7ddc006e0ce6489bc1b6f1d0b1ade160b00e9c68353a9fe4aff09bd authenticates the actual source-cited work list. The active shipping union is ten existing lower files, adding only footnotes.rs and header_footer.rs to the earlier eight. The caller-owned receipt and complete old Result rules supersede early settlement in shared private readers. Earlier eight-file transport epochs and proposal-stage wording remain history. All existing resource domains, fixed inputs and local/final obligations remain binding. This is contract adoption only. A new explicit source writer lease and acknowledgment of this canonical revision precede implementation.

#### Concrete omission and active file union

The resource contract requires a pending bounded RAW refusal to reach the outer successful Result, while any reached old reader error dominates. Two actual ordinary part factories own their admission/control receipt and return their reader Result outside the eight-file union. CT_Footnotes::from_xml at footnotes.rs98-104 creates the admitted source and directly returns from_xml_with_read_output. That reader can continue through later notes and returns its owned model at196. CT_HdrFtr::from_xml at header_footer.rs246-251 owns admission/control creation and its complete parse loop returns the model at339-347. Neither factory has a resource-settlement boundary. A nested paragraph check could preempt a later old part error, while Drop cannot return the required error.

Add only existing footnotes.rs and header_footer.rs to active shipping scope for this actual owned-Result handoff and focused controls. The active resource-completion union is now ten existing lower files: document.rs, text.rs, content_control.rs, revision.rs, placeholder.rs, comments.rs, table.rs, drawing.rs, footnotes.rs and header_footer.rs. Earlier eight-file historical transport records retain their epochs. No new file, module, public API, parser, quota, registry, Source kind or model field is selected. Root reconciles active scope wording upon adoption, without rewriting historical evidence. Read-only numbering/glossary remain outside the shipping union for this amendment.

#### Selected callable and old-error ordering

Add one substantive private generic method to existing AdmittedWordSource:

```rust
fn settle_raw<T>(&self, old_result: Result<T>) -> Result<T>;
```

The actual CT_Document and CT_Footnotes owned results, among the other named current factory types below, instantiate T today. This is no speculative generic parameter or public API. Match old_result first. Err returns its exact old error without substituting pending RAW failure. Ok checks this admitted source's active receipt and returns the owned value only if that receipt succeeds. No Field registry state supplies this check. Invalid/unavailable optional proof is distinct from sticky resource refusal.

Each ordinary owner evaluates its complete old parser Result before calling settlement, so no receipt mutex is held across parsing. No nested paragraph/run/control sharing that parent receipt settles it as a separately successful operation. Their optional proofs and nullable readers carry the same live receipt and leave pending refusal for the actual owner. The receipt survives when the RAW fact becomes unavailable. A fact filtered to None cannot erase a pending failure.

For ordinary footnotes and header/footer factories, select private from_xml_admitted(xml, admitted) bodies in their existing files. The public from_xml signature remains unchanged and performs its same original admit_reader_source before entering that body. The footnotes body calls its existing from_xml_with_read_output once, then settles that complete Result. The header/footer body contains the same old watermark/read/dispatch/attribute/EOF work and settles only after that complete old Result. This is substantive parsing/settlement ownership, not a forwarding-only wrapper. The borrowed-cursor notes reader keeps its signature and does not settle a caller's receipt early. Old namespace, numeric property, input, EOF and constructor errors keep payload and relative order. Private test access to the actual admitted body does not mint an owner or change a public factory.

AdmittedWordSource retains the active work receipt separately from optional raw_mc. Complete owned factories in existing document/text/comments/table files also settle at the owning Result. Existing success-only publication facts remain staged until all old fallible work and the selected receipt verdict permit returning the model. No public candidate commits or returned models are published on a new refusal.

#### Complete owner inventory

ACTUAL-ADMITTED-REFERENCES.json freezes116 current textual production references across11 files, including declarations, constructor producers, metrics-only calls and actual reader/control consumers. It scans all current lower source files before each existing tests module and is a textual inventory, not116 runtime owners. No root-level production declaration follows those modules. PINS authenticates all12 consulted files, including read-only numbering with no admitted-source owner. The following classification is the implementation work list, with distinct same-name methods identified by line.

| Actual owner/family | Current source | Settlement or explicit disposition |
|---|---|---|
| Ordinary full document | document.rs15848-15885, from_xml and from_xml_admitted_with_properties | Retained delivery. The ordinary full factory settles its complete owned Result once, after old body/root/map checks. The private admitted reader borrows live ownership when nested under a scoped caller and does not settle there. No second admission or renewed loan is created. |
| Ordinary comments | comments.rs61-67 | Retained delivery and settlement around the complete from_xml_with_read_output Result. Later comments and old root checks dominate pending RAW refusal. |
| Ordinary footnotes/endnotes | footnotes.rs98-196 | New private admitted body and complete part settlement described above. Both family roots share this existing real reader. |
| Ordinary header/footer | header_footer.rs246-347 | New private admitted body and complete root settlement described above, preserving watermark and unknown-child handling. |
| Complete standalone paragraph | text.rs22302-22310 | Retained delivery, actual controls_for(xml), existing selector setup, complete fragment Result and receipt settlement. |
| Checked complete paragraph | text.rs22390-22430 | Retained delivery. Include old validate/read/model and disappearing-binding work in the Result before settlement. |
| Checked complete run | text.rs10709 onward | Its complete xml is available. Retain the actual admitted source and bind controls_for(xml) through its existing property-observation reader instead of discarding RAW work through the metrics-only wrapper. Settle after the old root/run Result. No new Run grammar or Source origin. |
| Checked complete cell/table | table.rs3562 and4543 | Retained delivery and actual controls_for(xml), rather than an unbound controls value. Preserve old owner validation, root/property/copy order and complete Result settlement. |
| Consumed-opening body, row, cell and table | document.rs15372, table.rs3642/4105/4634 | Their old admit_word_reader uses a synthetic envelope or remaining-owner role and controls has no physical input. Preserve that explicit unbound/legacy context. Policy-only delivery skips an unused new fact. If a real coupled captured input is explicitly supplied by a caller, it remains borrowed and settles at its actual parent. No synthetic buffer is rebound by equality. |
| Consumed paragraph/run | text.rs22265 and10699 | Preserve the legacy role when no complete bound input exists. A real WordFieldInput/coupled capture retains its actual parent's receipt independently of the separate consumed-role qualification. Do not replace it with a fresh owner or settle it early. |
| Consumed drawing/control facades | drawing.rs1005/1488/2428, content_control.rs2458 | Their actual admit_word_reader result is discarded and they expose no RAW cursor. Policy-only retains all old qualification and costs, without allocating a discarded MC producer or claiming newly observed ambient grants. Real captured drawing/control routes still carry and settle their parent receipt as already adopted. |
| Boolean typed-control probe | content_control.rs2476-2480 | Constructor policy inventory only. No RAW fact is returned or observed through its unbound controls. Use policy-only delivery, preserve bool/error suppression and do not borrow a captured parent's grant by value. The actual retained reader remains separate. |
| Scoped document and comments | document.rs8256-8295 and7749 onward | Old check_source/resource/map preparation first, actual admitted owner next, complete old factory Result next. Settle and debit at that current scoped owner. Comments use the same full borrowed-cursor parser, with no second admission. |
| Scoped notes | document.rs8343-8388 | Complete from_xml_with_read_output old Result precedes receipt settlement. Commit no successful returned-note/read-fact handoff on pending failure. No settlement within the first paragraph or note. |
| Scoped template-row reader | document.rs8636-8700 | The complete old checked table, first-row, Field registration and template_row_texts_in Result precedes settlement. A later old row/template error must dominate pending RAW failure from the earlier parse. |
| Scoped paragraph reader and three higher callers | document.rs8297-8339,8538-8580,8703-8810,8813-8860 | The shared private parser does not settle. Its live receipt is handed to the actual source_paragraph, template_replaceable_texts or format_paragraph outer Result through the caller-owned slot described in revision2. All later old fallible work precedes settlement and successful publication. |
| Constructors-only block/replacement | document.rs9299 and placeholder.rs3406 | Keep explicit scoped owner loan through the full actual read/edit/write Result. No unowned constructor default, early paragraph settlement or missing-owner-to-unbounded fallback. |
| Optional raw textbox edit | placeholder.rs2947/2989 onward | The real Option-admitted source remains alive through all reached old parse/edit/write outcomes. Input-unavailable keeps its old fallback. An admitted pending resource failure cannot turn a successful unchanged/optional fallback into success. Borrowed captured facts still retain the actual parent receipt. |
| Revision/wrapper/read transforms | revision.rs698/2045, text.rs18333/19760, content_control.rs2499 and actual table/drawing captures | Borrowed coupled receipts propagate through Option and Result without independent early settlement. New owned retained-model views use their named old-unbounded receipt and old optional failure shape, never an invented hard owner. |
| Tuple-only admission metrics | document.rs9784/9852/9865/9881/9904 and callers in text/revision/glossary | Explicit policy-only delivery where only old work/constructor metrics survive. All old admission/resource checks remain. Their actual external captured source operand, where present, carries the retained receipt separately. Do not apply this classification to checked complete Run/P/Tc/Tbl factories above. |
| Section-properties and glossary metric consumer | document.rs11775, glossary.rs469 | Their existing admit_word_xml result is metrics-only and supplies no bound P/R RAW cursor. Preserve old behavior with policy-only delivery. This amendment does not add a glossary context-transport domain or change either public reader. |
| Cached constructor producers | ACTUAL-CACHED-CALLERS.json in adopted proposal2, document.rs7018 through9077 | Retain the actual standalone-admitted/scoped owner pair, with deferred None admission unchanged. Policy-only inventories retain owner but skip unused MC data. Repeat/compose/namespace/empty paths keep their already executed real guard and cumulative spending. They do not publish an unowned fact or create another full admission merely to fund RAW work. |

Direct model admission/cloning and literal writers are not AdmittedWordSource reader owners. They retain proposal2's existing output reservation, run source-growth or named old-unbounded work receipt, real capacity plans and clone observations. Geometry transforms and captured readers do not retain a live receipt in models. ConstructorFailures remains immutable policy, never a budget or MC cache. No outside-file admitted/control owner was found beyond the two new provider files. This statement concerns files only. Complete higher-call-chain ownership is specified in OWNER-CHAINS.md and the revision2 section, not established by the116 substring rows. The read-only glossary metrics call is explicitly accounted for, not silently omitted.

#### All-outcome scoped debit

The scoped caller obtains its loan only after old check_source/map preparation. Capture the complete old Result into a local value rather than returning with ? before debit. Debit the actual capture/insertion spending to the existing concrete counters on every outcome, including an old Err. Then apply the old-Err-first settlement rule. No whole-operation mutable borrow or receipt/Field lock is held through recursive parsing. A callback cannot create another scoped source selection while that exclusive reader loan is outstanding. Standalone cached owners already retain their live cumulative receipt and need no copied ceiling or renewal.

#### Fixed focused partners

Add controls in the two existing provider test modules and existing document/text tests. They extend R12/R18, without replacing R1-R20 or fixed30 Native cards.

For notes and header/footer separately, first qualify ordinary full-part admission and complete successful parsing with known inherited foreign namespace/MC and a real literal RAW atom, map/registry absent. Prove receipt is bounded by the actual old admission owner and that nonzero work survives into the owner result. Endnote and footer partners use the same existing family parser, not a different controller.

For each family, use its actual admitted body with a genuinely obtained OriginalCaptureWork owner. Repeated actual capture/snapshot/record work can exhaust that real remaining capacity without a quota override, fabricated debit or new admission. Keep the allocated/copied objects and actual observations honest. A healthy old reader with this latched refusal must return the owning resource error after old success. The public from_xml must call that same substantive admitted body. No test-only alternate settlement function or Field registry is permitted.

The old-later-error partner contains an earlier healthy RAW owner followed by a later admitted paragraph with w:rPr/w:sz w:val="bad". The existing integer decoder and actual current semantic property tests at text.rs39117-39136 fix the old InvalidValue payload w:sz/@w:val "bad" is not an integer measurement. First prove that same old part reader returns this cause without the additional pending refusal. Then use a fresh actual admitted owner, perform real new RAW work until refusal is latched, and invoke the same body. Require the identical old error, no success/model handoff and actual work retained. Setup/admission failure does not qualify the later-error partner. Do not relax the oracle if an unexpected earlier frontier occurs.

Retain a separate old namespace/input/map competitor, complete-part empty/no-RAW partner, repeated cached loan partner and old-unbounded view partner. A test of nullable inner readers must prove their parent still owns the pending error and settles it after complete old success. Existing checked complete P/R/Tc/Tbl controls must prove actual retained delivery rather than a skipped policy-only producer. A source-only omission of outer settlement is not an executed kill. Actual compiled omission/restoration and affected healthy controls remain future Root-granted work.

#### Revision2 concrete receipt handoffs

The private paragraph parser at document.rs8825 currently creates its own admitted value at8835, parses at8841 and commits publication at8855 before returning CT_P alone. That shape must change. The outer functions below own a local optional active receipt handle independently of their model and RAW fact. The private parse_source_paragraph and parse_source_paragraph_with_properties signatures take an additional mutable reference to that caller-owned optional handle. After the same old source qualification and actual admission, the helper places the exact admission receipt in that slot before any subsequent fallible map/control/parse work. It never replaces an already active owner with a new allowance, never settles the receipt and never publishes successful returned-owner coverage. Its temporary AdmittedWordSource and cursor may then drop, because the caller and coupled captures retain that same receipt. Existing private test callers gain an explicit local slot and settle their complete test reader Result, not a hidden unbounded fallback. No public signature or model field changes.

The handle is the existing selected private active RawMcWork receipt reference, not a new ownership abstraction or collection of arbitrary errors. A pending refusal remains sticky if the optional raw_mc proof disappears. A scoped loan records its exact existing owner and charged checkpoint. On every outer outcome, transfer only actual unaccounted spending to that owner once, including old Err and optional unchanged outcomes. Later work on the same loan continues cumulatively. No mutable self/counter borrow or receipt lock spans old recursive parsing or a callback. The caller explicitly captures the complete old Result in a local closure, debits outside it and matches Err first. Only old Ok inspects the pending receipt. An admission failure before any handle exists remains its original old error.

For source_paragraph at document.rs8297-8339, preserve map preparation, helper qualification/admission/parse, writer_field_roots, ordered_normalization_children at8316 and register_original_fields at8320 in their existing relative order. Capture the successful paragraph, ordinary observations and existing map/text locals until that complete fallible sequence succeeds. Then debit and settle the retained parse receipt. Only afterward commit returned-owner coverage, publish_all(ordinary) and source.read_facts. Registration is still reached old work, with its actual error and spending. It is not replaced by a fabricated preflight. The helper does not publish an owner on behalf of this outer operation.

For template_replaceable_texts at document.rs8538-8580, the same local slot survives helper return through returned_block_inputs at8554, ordered_normalization_children at8562, register_original_fields at8566 and the actual placeholder::template_replaceable_texts_in at8574. Capture that final reader Result. Debit once and let any reached old error win before receipt settlement. A successful Vec<String> is returned only after receipt success. The TemplateWordRead borrows its existing concrete map/text/copy-work operands, without retaining the receipt in a Field registry or resetting its allowance. Returned-owner publication is staged until the complete operation succeeds.

For format_paragraph at document.rs8703-8810, preserve child validation/composition and word-map preparation before the parser. Keep the same input receipt alive through replace_prepared_occurrences_borrowed_in at8767, ordered_normalization_children at8779, register_original_fields at8783, raw_root_binding_scope at8785, final_word_source at8791, generated-output admit_word_source at8797 and close_source_namespaces at8810 in the pinned source. These later operations are authenticated by FALLIBLE-TAILS.json. The final ScopedWordSource from namespace closure is the old Result payload. Debit all reached input-loan work on every outcome and settle the input receipt only after this complete old Result. The output constructor cache retains its own actual already-executed admission owner under proposal2. It cannot pay for, clear or replace the input receipt. No whole source/model clone or new ceiling is used to cross this boundary. No candidate source escapes on refusal.

The concrete snippets and true line numbers are frozen in HIGHER-CALLERS.json and OWNER-CHAINS.md. These three callers are the complete production callers of the private paragraph adapters in the current lower sources. ScopedWordSource operation paragraph at document.rs9268-9275 merely obtains source and tail-returns source_paragraph with no later fallible work. Its receipt is therefore settled by source_paragraph after that reader operation. Existing public operation consumers outside this lower crate receive an already-settled Result. They do not inherit a live RAW receipt or turn this change into a transaction across public calls.

The same rule closes the other finite private routes in OWNER-CHAINS.md. A borrowed typed reader receives the actual parent capture receipt and does not settle it. Ordinary whole-root factories settle once after their whole old root parser. The scoped document reader must retain a receipt handle before moving the admitted value into its private document parser, so that private parser does not settle ahead of the scoped caller. Its only later work is nonfallible publication at document.rs8283-8293. A direct ordinary CT_Document::from_xml and document_block instead settle their own true complete Result. Comments/notes and checked table borrowers likewise leave the receipt with the selected scoped outer caller. No public complete factory is reused as an early settling nested reader.

For template_row_replaceable_texts at document.rs8636-8696, retain its admitted handle across checked-table parsing, first-row lookup, register_original_fields and template_row_texts_in. Stage commit_publication_owner after the old successful tuple and the receipt verdict. Actual Field source/original entries needed by normalization retain their old production paths. The commit helper at text.rs3400 adds returned coverage to publication collectors, while registration at text.rs4404 uses actual source_map/original_for and normalization children. Do not delay or fake those old registration inputs. A later row/template failure must retain its exact old error.

For constructors-only replacement, document.rs9347-9362 forwards the concrete loan through the existing private constructors/context operands into placeholder.rs3301-3594. The complete old edit/write/with_source_namespaces/restore_scoped_container_attributes Result stays inside that owner. Prepare replacement bytes locally at the old restoration point. Debit and settle before assigning the caller raw buffer at placeholder.rs3591, then tail-return count. The document caller only wraps closed/count in Ok afterward. Private forwarding entrypoints at placeholder.rs3218-3247 carry or own the same explicit receipt according to their actual admitted route, with no new admission to fund it.

The optional textbox route at placeholder.rs2947-3213 does not settle a coupled parent capture during a nested rewrite. Its parent receipt travels with the actual input through rewrite_text_boxes_within and recursive alternate-content calls. Preserve all old unchanged branches as old Ok values, then check the parent pending verdict at the true outer owner, not by inventing an Err where the old parser suppressed one. The standalone ordinary rewrite at placeholder.rs4271-4294 owns its named old-unbounded receipt through the entire walker. The scoped original-literal route at document.rs8585-8631 owns its actual existing scoped loan through placeholder.rs4096-4174, the whole walker, any final generated admission and the complete returned source tuple. A private optional edit with no parent takes an explicit named retained old-unbounded receipt and returns it to its owning walker, never a hard-budget fallback. No cursor, optional failure or unchanged branch loses the live handle. These existing context operands receive the receipt explicitly. No receipt is stored in a Field registry, model, global, callback registry or Drop hook. Multiple child captures share their actual parent loan. Real standalone admissions retain their own guard provenance, rather than minting more remaining capacity.

#### Revision2 fixed higher-caller controls

Extend the earlier provider controls with one fixed partner for each of the three actual outer paragraph callers, plus template-row and scoped replacement coverage. First execute the real outer caller without the pending new refusal and require its reached exact old error. Then create the same actual admitted input owner, retain its handle through the real private helper, latch refusal by real counted RAW work under its existing remaining owner and invoke the same real outer body. Require the identical old error and actual cumulative debit on Err. A successful old outer body with the same pending refusal must instead return the owner resource error, and a healthy unsaturated receipt must keep the original successful output. No artificial counter write, reduced quota or fixture-specific short circuit qualifies.

For source_paragraph, distinguish the actual normalization and register_original_fields frontiers using an independently admitted current Field source. text.rs4418 fixes the existing register refusal cause normalized result exceeds its preflight source work. Registration overflow and normalization child failures retain their actual earlier causes. For template_replaceable_texts, also select a reached returned_block_inputs or actual template reader/copy failure after a successful physical parse. For format_paragraph, select a reached prepared-replacement operand error and a separate late writer/generated-admission/namespace error. Quote each exact old payload from its real producer when constructing the focused test, and qualify that frontier before combining pending RAW refusal. Do not claim a later branch has run merely because an earlier failure was expected. A prospective partner that cannot reach its named frontier remains failed setup and cannot supply completion credit.

Each successful paragraph/publication partner also requires no new returned-owner coverage, ordinary publication or read_facts on new receipt refusal. Test that a populated handle survives the private parser return and a fact-unavailable Option path. Include a format output-owner partner proving input and final output guards remain independent and that final output admission cannot discharge the pending input loan. The scoped replacement partner must leave the original raw buffer exact on pending refusal after old namespace/restoration success. For optional textbox unchanged/fallback and recursive alternate-content, require pending parent propagation to the complete walker, old later error dominance and all-outcome actual debit. Separate old-unbounded ordinary walkers prove nonzero work without an invented hard limit. Existing fixed provider controls, R1-R20 and all thirty Native cards remain binding and unchanged.

#### Boundary

This amendment selects only the missing concrete Result owners, complete caller classification and two existing provider files. Proposal2's budgets, exact new-record discrimination, current-input authority, Source caps, sparse geometry, output/map/lexical plans, work/clone observations and all earlier errors remain binding. No parser, general MC processor, public API, quota or success override is introduced. Root registration, different affected assessment and canonical adoption precede product application. END.

#### Actual higher-caller implementation work list

This is the manual owner classification of all46 production callsite candidates in HIGHER-CALLERS.json. The actual116 admitted/control references remain a separate declaration/producer inventory. Neither count is presented as a Rust compiler call graph or execution. Same-name methods are distinguished by path, line and actual source operand. Read these alongside the12 source pins and complete revision2 amendment. Every direct candidate below has a concrete ownership disposition. No new existing shipping file beyond footnotes.rs and header_footer.rs is selected.

| Actual callsite | Caller to callee | Concrete owner disposition |
|---|---|---|
| crates/rdocx-oxml/src/comments.rs:67 | from_xml to from_xml_with_read_output | Ordinary full part owner. Private admitted body owns whole old part Result then settlement. Existing borrowed read-output function does not settle. |
| crates/rdocx-oxml/src/comments.rs:313 | parse_comment to from_xml_with_read_output | Borrowed typed child parser uses actual parent coupled cursor. Keep owner through all later siblings/old fallible parent work. No nested settlement. |
| crates/rdocx-oxml/src/content_control.rs:3262 | append_modeled_content_child to from_xml_with_read_output | Borrowed typed child parser uses actual parent coupled cursor. Keep owner through all later siblings/old fallible parent work. No nested settlement. |
| crates/rdocx-oxml/src/document.rs:7759 | source_comments to from_xml_with_read_output | The named scoped caller owns complete old Result and all-outcome loan debit, then settles before success-only coverage/read facts. Typed child is borrowed. |
| crates/rdocx-oxml/src/document.rs:8271 | source_document to from_xml_admitted_with_properties | The named scoped caller owns complete old Result and all-outcome loan debit, then settles before success-only coverage/read facts. Typed child is borrowed. |
| crates/rdocx-oxml/src/document.rs:8305 | source_paragraph to parse_source_paragraph_with_properties | Borrowed private paragraph chain. Caller-owned slot reaches the complete source_paragraph, template_replaceable_texts or format_paragraph Result. No private settlement/publication. |
| crates/rdocx-oxml/src/document.rs:8363 | source_notes to from_xml_with_read_output | The named scoped caller owns complete old Result and all-outcome loan debit, then settles before success-only coverage/read facts. Typed child is borrowed. |
| crates/rdocx-oxml/src/document.rs:8546 | template_replaceable_texts to parse_source_paragraph_with_properties | Borrowed private paragraph chain. Caller-owned slot reaches the complete source_paragraph, template_replaceable_texts or format_paragraph Result. No private settlement/publication. |
| crates/rdocx-oxml/src/document.rs:8601 | replace_original_template_literals to replace_original_template_literals_in | The document outer operation retains its actual source loan through the whole placeholder walker and final constructor admission/source tuple. Nested rewrite only borrows. |
| crates/rdocx-oxml/src/document.rs:8675 | template_row_replaceable_texts to from_xml_fragment_checked_in | The named scoped caller owns complete old Result and all-outcome loan debit, then settles before success-only coverage/read facts. Typed child is borrowed. |
| crates/rdocx-oxml/src/document.rs:8756 | format_paragraph to parse_source_paragraph | Borrowed private paragraph chain. Caller-owned slot reaches the complete source_paragraph, template_replaceable_texts or format_paragraph Result. No private settlement/publication. |
| crates/rdocx-oxml/src/document.rs:8820 | parse_source_paragraph to parse_source_paragraph_with_properties | Borrowed private paragraph chain. Caller-owned slot reaches the complete source_paragraph, template_replaceable_texts or format_paragraph Result. No private settlement/publication. |
| crates/rdocx-oxml/src/document.rs:8841 | parse_source_paragraph_with_properties to from_xml_fragment_with_properties | Borrowed private paragraph chain. Caller-owned slot reaches the complete source_paragraph, template_replaceable_texts or format_paragraph Result. No private settlement/publication. |
| crates/rdocx-oxml/src/document.rs:9307 | document_block to from_xml_admitted | Concrete block owner settles complete admitted document Result and debits prepared scoped loan. Generated-wrapper fallback owns the ordinary full-factory Result without another early settlement. |
| crates/rdocx-oxml/src/document.rs:9348 | replace_block_with_literal_input to try_replace_in_block_with_constructors_in | Loan forwards through the substantive placeholder replacement body. That full old body settles before raw assignment, then caller has only Ok wrapping. |
| crates/rdocx-oxml/src/document.rs:15409 | from_xml_with_property_output to from_xml_with_read_output | Borrowed document/body reader chain. Receipt belongs to actual ordinary/scoped root or consumed-role disposition. Inner returned body/P is not a settlement frontier. |
| crates/rdocx-oxml/src/document.rs:15449 | from_xml_with_read_output to from_xml_with_read_output | Borrowed document/body reader chain. Receipt belongs to actual ordinary/scoped root or consumed-role disposition. Inner returned body/P is not a settlement frontier. |
| crates/rdocx-oxml/src/document.rs:15855 | from_xml to from_xml_admitted | Ordinary whole document retains receipt handle before consuming admitted into private body. Settle after complete root Result and before successful observation/public return. |
| crates/rdocx-oxml/src/document.rs:15867 | from_xml_admitted to from_xml_admitted_with_properties | Borrowed document/body reader chain. Receipt belongs to actual ordinary/scoped root or consumed-role disposition. Inner returned body/P is not a settlement frontier. |
| crates/rdocx-oxml/src/document.rs:15967 | from_xml_admitted_with_properties to from_xml_with_read_output | Borrowed document/body reader chain. Receipt belongs to actual ordinary/scoped root or consumed-role disposition. Inner returned body/P is not a settlement frontier. |
| crates/rdocx-oxml/src/drawing.rs:1006 | from_xml to from_xml_admitted | Existing consumed/unbound drawing admission facade is policy-only where receipt/fact discarded. Actual captured drawing route inherits the parent receipt, never a new budget. |
| crates/rdocx-oxml/src/drawing.rs:1489 | from_xml to from_xml_admitted | Existing consumed/unbound drawing admission facade is policy-only where receipt/fact discarded. Actual captured drawing route inherits the parent receipt, never a new budget. |
| crates/rdocx-oxml/src/drawing.rs:2513 | from_xml_with_prefixes_in to from_xml_admitted | Existing consumed/unbound drawing admission facade is policy-only where receipt/fact discarded. Actual captured drawing route inherits the parent receipt, never a new budget. |
| crates/rdocx-oxml/src/footnotes.rs:104 | from_xml to from_xml_with_read_output | Ordinary full part owner. Private admitted body owns whole old part Result then settlement. Existing borrowed read-output function does not settle. |
| crates/rdocx-oxml/src/footnotes.rs:320 | parse_footnote_content to from_xml_with_read_output | Borrowed typed child parser uses actual parent coupled cursor. Keep owner through all later siblings/old fallible parent work. No nested settlement. |
| crates/rdocx-oxml/src/placeholder.rs:2944 | edit_raw_block to edit_text_box_block | Private tail adapter has no later fallible work. It forwards the explicit retained old-unbounded owner of its caller, not a fresh hard allowance. |
| crates/rdocx-oxml/src/placeholder.rs:3015 | edit_text_box_block to from_xml_with_read_output | Nested optional child borrows parent context/input receipt. Preserve unchanged/Option branches and carry pending refusal to complete owning walker. No local early settlement. |
| crates/rdocx-oxml/src/placeholder.rs:3239 | try_replace_in_block_with_constructors to try_replace_in_block_with_constructors_in | Private replacement adapter forwards existing concrete loan/owner to full edit/write/namespace/restoration Result. No second guarded admission to fund work. |
| crates/rdocx-oxml/src/placeholder.rs:3913 | replace_many_in_xml_part to rewrite_text_boxes | Ordinary textbox outer adapter tail-returns entire rewrite Result. Named old-unbounded receipt covers complete walker with real counters, then settles before return. |
| crates/rdocx-oxml/src/placeholder.rs:3931 | replace_regex_in_xml_part to rewrite_text_boxes | Ordinary textbox outer adapter tail-returns entire rewrite Result. Named old-unbounded receipt covers complete walker with real counters, then settles before return. |
| crates/rdocx-oxml/src/placeholder.rs:3942 | xml_part_replaceable_texts to rewrite_text_boxes | Ordinary textbox outer adapter tail-returns entire rewrite Result. Named old-unbounded receipt covers complete walker with real counters, then settles before return. |
| crates/rdocx-oxml/src/placeholder.rs:4148 | replace_original_template_literals_in to rewrite_text_boxes_within | Complete walker borrows actual scoped parent if present. Public standalone entry owns named retained old-unbounded receipt until its full old result/text tuple is ready. No settled child receipt escapes. |
| crates/rdocx-oxml/src/placeholder.rs:4191 | replace_original_literals_in_xml_part to rewrite_text_boxes_within | Complete walker borrows actual scoped parent if present. Public standalone entry owns named retained old-unbounded receipt until its full old result/text tuple is ready. No settled child receipt escapes. |
| crates/rdocx-oxml/src/placeholder.rs:4229 | replace_original_literals_in_xml_part to rewrite_text_boxes_within | Complete walker borrows actual scoped parent if present. Public standalone entry owns named retained old-unbounded receipt until its full old result/text tuple is ready. No settled child receipt escapes. |
| crates/rdocx-oxml/src/placeholder.rs:4284 | rewrite_text_boxes to rewrite_text_boxes_within | Ordinary entire-walker owner. Shared old-unbounded receipt lives across all physical siblings and alternate-content recursion, then exact old Result precedes settlement. |
| crates/rdocx-oxml/src/placeholder.rs:4507 | rewrite_text_boxes_within to edit_text_box_block | Recursive borrowed walker uses same real root receipt. Inner edit/table/control/alternate branch cannot settle before later physical siblings/transport checks. |
| crates/rdocx-oxml/src/placeholder.rs:4827 | rewrite_alternate_content to rewrite_text_boxes_within | Recursive borrowed walker uses same real root receipt. Inner edit/table/control/alternate branch cannot settle before later physical siblings/transport checks. |
| crates/rdocx-oxml/src/placeholder.rs:4845 | rewrite_alternate_content to rewrite_text_boxes_within | Recursive borrowed walker uses same real root receipt. Inner edit/table/control/alternate branch cannot settle before later physical siblings/transport checks. |
| crates/rdocx-oxml/src/revision.rs:2170 | parse_revision_content_with_facts to from_xml_with_read_output | Borrowed typed child parser uses actual parent coupled cursor. Keep owner through all later siblings/old fallible parent work. No nested settlement. |
| crates/rdocx-oxml/src/table.rs:3731 | from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps to from_xml_with_read_output | Borrowed typed child parser uses actual parent coupled cursor. Keep owner through all later siblings/old fallible parent work. No nested settlement. |
| crates/rdocx-oxml/src/table.rs:4546 | from_xml_fragment_checked to from_xml_fragment_checked_in | Complete checked factory owns receipt and complete validation/parse Result. Checked-in adapter borrows its actual owner, including scoped template-row caller. |
| crates/rdocx-oxml/src/text.rs:18399 | run_wrapper_paragraph_in to from_xml_with_read_output | Borrowed actual physical/derived P chain. Complete standalone/checked fragment entry owns settlement. Consumed/unbound entry stays explicit legacy. Wrapper/captured children keep parent receipt through caller, including nullable paths. |
| crates/rdocx-oxml/src/text.rs:22282 | from_xml_with_word_input to from_xml_with_read_output | Borrowed actual physical/derived P chain. Complete standalone/checked fragment entry owns settlement. Consumed/unbound entry stays explicit legacy. Wrapper/captured children keep parent receipt through caller, including nullable paths. |
| crates/rdocx-oxml/src/text.rs:22318 | from_xml_fragment_admitted to from_xml_fragment_with_properties | Borrowed actual physical/derived P chain. Complete standalone/checked fragment entry owns settlement. Consumed/unbound entry stays explicit legacy. Wrapper/captured children keep parent receipt through caller, including nullable paths. |
| crates/rdocx-oxml/src/text.rs:22356 | from_xml_fragment_with_properties to from_xml_with_read_output | Borrowed actual physical/derived P chain. Complete standalone/checked fragment entry owns settlement. Consumed/unbound entry stays explicit legacy. Wrapper/captured children keep parent receipt through caller, including nullable paths. |
| crates/rdocx-oxml/src/text.rs:22510 | from_xml_with_revision_facts to from_xml_with_read_output | Borrowed actual physical/derived P chain. Complete standalone/checked fragment entry owns settlement. Consumed/unbound entry stays explicit legacy. Wrapper/captured children keep parent receipt through caller, including nullable paths. |

Header/footer parses inline rather than through one of the searched call names. Its actual admitted/control refs and full factory are pinned by the earlier inventory and header_footer.rs246-347. The complete checked Run/P/cell/table and consumed-root classifications remain in the amendment. The scoped paragraph forwarding method at document.rs9268-9275 has no later fallible work after source_paragraph. These facts are separate from the46 candidate count.

Stop at a complete public reader/operation Result only after settlement. Any existing public downstream operation starts with a returned model/source and no pending input receipt. This does not promise error dominance across separate successful public calls. Inside a single selected operation, every private helper, actual sibling loop, normalization, edit, writer, final admission and namespace tail remains inside its receipt frontier. No pending owner may be dropped at a helper return.

All old successful publication candidates stay staged until their owning Result and resource verdict. Existing Field registration/source entries needed by later old work are not replaced by publication coverage. In particular, text.rs3400 commit_publication_owner updates collectors, whereas text.rs4404-4454 registration obtains actual source maps/original facts and normalization children. Preserve old registration order/errors and postpone only successful coverage/ordinary/read-fact publication.

No compiler, interpreter import of product, helper execution or runtime occurred. These are source-backed prospective implementation requirements. END.


### Q1579 actual same-file higher-caller work list

Root adopts the following source-cited implementation work-list correction under the existing true-outer-Result rule and standing fix-all ruling. It does not change the ten-file union, public signatures, Source policy or resource domains. The earlier46 searched candidates are not a complete call graph. Keep the real child guards, old infallible suppression and actual fallible higher owners distinct. The complete source candidate still requires independent applied-source assessment before application and qualification.

Normal implementation work-list reconciliation under canonical13f3 true-outer-Result rule. No file or API scope extension. Existing ten shipping files stay selected. The earlier46 searched-callsite census omitted edit_raw_block as a callee name. Its actual higher owners are below, in the pinned unchanged worker placeholder.rs. This is a source finding and prospective closure, not runtime evidence.

| Actual edge | Complete owning boundary and selected handoff |
|---|---|
| edit_raw_block2939-2944 to edit_text_box_block2947 | Existing private standalone facade keeps its public callers unchanged. Its complete child edit Result settles before modifying that facade's actual raw operand. A substantive private edit_raw_block_in variant accepts an explicit borrowed parent receipt for reached nested calls. |
| edit_header_footer3866-3874 to edit_raw_block3872 | Infallible legacy model walker explicitly suppresses per-child errors through unwrap_or(0). Keep that policy and signature. Each existing child facade settles its actual child Result before changing the raw member. Do not claim this usize return is a fallible outer reader. |
| try_edit_header_footer3877-3889 to edit_raw_block3886 | Fallible sibling loop owns one named old-unbounded model-operation receipt. Forward it through edit_raw_block_in and keep the complete paragraph/raw sibling callback Result before settlement. Existing public checked replacements clone the candidate first, for example try_replace_legacy_literal in the caller at3837-3844. No failing candidate is published. |
| rewrite_notes4674-4745 to edit_raw_block4716 | Whole note-part writer owns one named old-unbounded Vec-output receipt across every note/sibling/read/write event. Borrow it through edit_raw_block_in. Later reader failure at4727 produces exact MissingElement("note end"). Settle only the complete old writer Result. Public notes operations already tail-return this complete writer result. |
| rewrite_text_boxes_within4300-4626 to edit_text_box_block4507, then alternate recursion4770 onward | Existing selected complete walker keeps explicit parent receipt through each child and recursive branch. Actual scoped input borrows the already selected loan. Ordinary root uses its named old-unbounded root receipt. No nested pending failure is raised before a reached later old walker error. |

The real private child admission still executes its old qualification and capture guard. A genuine coupled parent input uses its actual shared receipt for new MC work, independent of optional Field and RAW proof. An ordinary no-parent child retains the bounded receipt from its actual old child admission, not an unbounded replacement or a fresh quota. Its complete old child read/edit/namespace/write Result is captured before return. The child's sticky pending cause and actual measured work are forwarded once to the explicit named outer receipt, without converting the child's guard into parent input credit. A shared same-pointer parent is not locked or charged again. This is concrete work/result propagation, not a registry of arbitrary child owners. The child has no remaining live work after that complete child result. Parent old Err still wins and failed attempts remain measured.

Use an explicit extra private borrowed receipt operand on edit_text_box_block and the nested edit_raw_block_in body. The old edit_raw_block facade owns and settles the standalone case. The existing recursive walker and alternate-content private operands forward the same active parent. No callback stores or mints a receipt, and no reference to the whole mutable operation or receipt lock spans a callback. Borrowed callback work retains its own old error and allowance. Missing optional proof cannot erase a pending cause. No Field registry, Drop hook, global, public signature, Source kind, source/model clone or new quota is selected.

For rewrite_notes, first establish its original later note-end error after an earlier genuinely admitted nonempty RAW child. Independently prove that child succeeds without pending new refusal. In a fresh actual child admission perform real counted MC work until its existing remaining amount is exhausted. Forward that pending verdict through the actual child helper, then require the same outer MissingElement("note end"), actual child/root observations and no returned output. A complete old-success part with that same pending verdict must instead return the child resource cause. No fabricated debit or reduced test quota qualifies.

For try_edit_header_footer, the fixed callback succeeds on the first genuine admitted RAW child and produces a fixed independently established error on a later actual sibling. With a genuinely pending earlier child resource refusal, require that exact later callback error and cumulative observations. Its checked public candidate remains unpublished. Healthy and complete-old-success pending partners discriminate the intended boundary. A separate ordinary edit_header_footer partner requires unchanged infallible suppression, original raw on refused child and the old count policy. Later post-child errors are prospective until actual Root-granted qualification.

The current candidate remains unapplied and uncompiled. Different complete candidate-source assessment precedes live application or compiler credit. END.


### Q1582 actual emitted alias work list

Apply the adopted actual-emitted-scope and lexical-resolution contract within the existing ten-file union. The frozen worker lower text.rs11949-11966 selects a grant alias from effective source bindings and suppresses its namespace addition based on the same source membership. Lines11972-11990 do the same for the MC attribute prefix. That source frame is not evidence the alias is bound in the actual destination or retained raw root.

A concrete source-only counterexample is raw `<f:commentReference xmlns:f="urn:fx374:foreign" f:id="991"/>`, source bindings f and mc, resolved foreign grant and no emitted destination scope. The old path selects mc and adds mc:Ignorable without declaring mc. A source grant prefix unused by the raw can likewise be absent from the output domain. These are source findings, not executed failure receipts.

The candidate keeps two borrowed binding views. Original source bindings plus actual root overrides resolve the existing own Ignorable tokens and avoid capturing any original prefix. Actual emitted destination bindings plus actual closed-root overrides alone qualify a reusable output alias. Otherwise a checked noncapturing generated alias and physical namespace declaration are planned. Local blank or foreign rebinding shadows a destination binding. Namespace-only source membership never becomes an MC grant or output-binding proof.

The concrete RawMcAlias plan stores a borrowed existing name or generated stem/index without materializing names before the actual XML reservation. The segment writer keeps old directive value bytes and token order exact, appending only required aliases. The existing old namespace Results finish before new MC materialization. Map None remains None, while copied source intervals and generated insertion intervals keep separate provenance. No typed dispatch, Source allowance, public API, quota or external file changes.

Fixed source controls cover an empty emitted scope, a foreign occupied mc, an alternative actual MC prefix, a grant URI whose source prefix is unused by the raw, an escaped existing directive value and the genuinely compatible no-copy path. They assert effective URI with an independent namespace resolver, not source-frame membership. Complete candidate review and actual Root-granted runtime remain pending. END.


### Q1583 absent record vocabulary

Implementation tracing finds text.rs441 to443 treats mc=absent as incomplete, then text.rs482 onward still accepts nonzero grant entries. Materialization uses the grant set independently of complete, so an inconsistent absent record could introduce grants. Under the existing R16 metadata vocabulary contract, adopt refusing absent with nonzero g using the existing invalid RAW context metadata error. Preserve known and partial records, genuine empty absent behavior, lexical payload, source allowances and public APIs. Add a fixed corrupt-record partner in the existing carrier. The current ten-file candidate includes the refusal and test, both unrun and unapplied pending independent assessment. This is source-derived correction, not runtime evidence.


### Q1588 collapsed hyperlink allowance

Actual frozen text.rs21007 to21024 counts every paragraph and run extra_xml byte in retained_paragraph_source_bytes, and21042/21101 feed this into collapsed_hyperlink_source_allowance. New reserved F374 metadata would therefore increase this existing allowance independently of the CT_R source_raw_bytes path already covered by Q1562. Adopt excluding only exact new reserved-position/tag records from this sum under the existing Source-credit invariant. Preserve prior root records, ordinary-position same-tag payload and missing-position bytes. Add fixed equality and R14 carrier partners. No new file, API, quota or runtime claim is selected.


## Q1855, ordinary fresh-picture projection premise

Source10 ordinary finite3 builds and discovers the exact test, then BODY exits101 at worker document.rs61732 because story_items has three projected entries, not one. Independent cause review bb379d648ef23b6acc625fa8133d20dda79e7fec5890f51dfb705fdc599d235e traces Paragraph, nested Drawing and terminal sectPr PreservedNode from actual constructors/scanner/layout. They are not three direct fragment blocks. INT adopts replacing only the premature cardinality assertion with the exact source-derived ordered kind vector. Keep original items[0] paragraph locator and original body end. Preserve direct boundary expectations (0,1) and (1,1), because nested Drawing and terminal section properties are excluded from the direct fragment list. All strict owner/preparation/byte/capture/negative/atomicity tails were unvisited and remain required. No fixture, product, locator refresh, output or refusal policy change. Preserve failed Source10 and obtain different applied review of the minimal test-only successor before actual qualification.


## Q1858, retained drawing readback and publication context

Independent Source12 body-namespace cause reviewf9ad69eb77cae10220385cb0147508b140818a74df46350a1b8d86149dab6419 confirms raw_with_captured_context at lower text.rs12256 closes retained drawing dependencies against emitted writer state during ordinary readback. Inline and Anchor readers then store those added bytes. Actual Source12 canonical Body grows930 to1090 bytes solely through r/wp declarations on wp:inline, changing the original owner fingerprint. INT adopts a bounded material correction separating actual retained reader ancestors from future output destinations, closing both same-owner preservation and genuine standalone/moved namespace closure. Preserve strict fingerprints, original locators, actual parsed-model proof, authored/unknown XML, lost wrapper bindings, MC, maps, paid work and old errors. No blanket declaration stripping, URI-equality origin proof, new account, ordinal refresh or public expansion is selected. Obtain a concrete two-consumer read/write contract and different independent closure assessment before source repair. Preserve every failed epoch and require the original guard and new roundtrip plus protection partners actually pass.

This selects the bounded direction, not a particular unreviewed operand or storage/API change. Both actual drawing readers and same-owner/standalone/moved writers must compose through genuine retained context and actual producer handback. Existing closure tests at lower text57986/58004 retain exact closed output, real errors and work observations. A concrete source-bound contract must close the full reader-to-stored-value-to-writer lifecycle, model/copy/lifetime/work costs and actual two-consumer APIs before implementation. The exact internal Native installer arm may remain unobserved because both parsers share the proved lower producer. No private observation route is selected.


## Adopted Q1858, Q1862 and Q1863 drawing read, publication and analysis contract

INT adopts this complete composed prospective amendment under the standing recommendation-adoption ruling after genuine different-author pass3 reports zero defects, zero smells and zero nitpicks. Root fully read the original proposal, revision2, revision3, complete added coverage and callable inventory, and report39d0ca75bf1db373411f1443d6a6c374c7fea6a2009b331a9decbfd6c33959e6. All original6, revision2 nine and revision3 seven sealed members authenticate. The24 current direct pins and18 new primitive/token extents authenticate. Both failed contract epochs and original source/body failures remain unchanged. The complete228456-byte e3f4103b approved contract remains the prefix.

Select exactly two new doc-hidden PUBLIC raw_namespace_bindings Vec fields, one on CT_Inline and one on CT_Anchor. Their breaking Rust struct-literal/layout/Clone/PartialEq costs are explicit and accepted as the bounded material direction, superseding the earlier no-public-expansion choice for these two fields only. This is no SemVer waiver. External clients, API inventory, installed bindings, migration and final three-host/F321 evidence remain required. No new public type, method, Core API, file, module, trait, feature flag, account or input class is selected.

The complete revision2 proposal below contains the original read/write separation and semantic-analysis amendment. Revision3 supersedes only its invalid context-free validator choice with the actual shared seeded walk. Actual reader ancestors, lost-wrapper and complete-empty-MC restriction, real maps and copied/generated pieces, Native frame/run destination, standalone and moved closure, old errors and paid prefix remain binding. New context supplies zero Body/Word/Field/Source input and no currentness authority. Full model equality remains exact. Intentional semantic comparison behavior must have its own labelled feature commit with the expected delta stated and reviewed. No baseline re-recording is allowed.

Existing product seats are lower drawing.rs and text.rs, Native epub.rs for the fresh literal, and Native comparison.rs for the exact five-site analysis/pairing closure. Existing lower and Native document.rs modules carry the selected tests. The private piece visitor has two actual substantive consumers, owned Vec/map output and synchronous writer output. The private DrawingNamespaceAnalysis result likewise serves the classifier and paired predicate. Actual future F405 source/account composition remains mandatory before integrated qualification and is not claimed available in this F374 worker.

This adoption grants the selected contract, not product application, compiler/runtime, LOCAL/provider completion or final acceptance. Separate bounded source authority follows. F374 remains in progress with its approved plan and all old regression, owner930-byte, prepared-package/currentness, public/client/alias/MC/map/work/HLD/resource/final duties open until actually qualified.

### Complete composed reader, writer and analysis selection

# Q1858 deferred raw drawing context at its actual consumer

This proposal is supporting material for the sole approved F374 plan. It is not a new plan, API adoption, source lease or runtime grant. G/T/D/N refer to the exact current ordinary files pinned in SOURCE-EXTENTS. Historical Source12 cause evidence and failed old strict-owner test remain unchanged.

## Selected representation and why existing storage is insufficient

Keep raw_xml as the actual retained Inline/Anchor bytes after the genuine lost-drawing-wrapper closure. Stop adding an ancestor-provided declaration to those bytes merely because a reader has no emitted writer frame. Preserve every original attribute, local declaration, quote, unknown payload and prior real closure insertion. Store the still-external dependency context separately until a real publication consumer supplies its actual destination.

Recommend adding the SAME explicit field to both existing public structs, no new public type or method:

```rust
#[doc(hidden)]
pub raw_namespace_bindings: Vec<(String, String)>,
```

It is an ordinary context operand for raw_xml, default empty. It contains namespace names/URIs actually needed by the stored raw value and deferred by its reader, not an original-source certificate or omission request. An explicit caller may author this new context, with the same namespace validation/error rules. It cannot cause deletion, supply Source/Field membership or original input, reset an account or certify currentness.

CT_Inline currently has only scalar/image metadata plus raw_xml. Its public raw buffer cannot carry arbitrary inherited bindings after the original part/model parent drops. Encoding them as XML changes the physical owner again. A private process registry would fail Clone/move/public mutation and is not selected. CT_Anchor already has source_namespace_bindings, but that field promises projection-only scope never emitted over raw source and existing states can already have nonempty values. Keep that exact field and contract separate. The proposed new default-empty field on Anchor is needed to select the new writer request without silently reinterpreting all legacy projection-only states.

This is an explicit breaking Rust source/layout change. Update all current literal constructors: G952/G1242 Anchor, G1442/G1460/G1585 Inline, existing Inline literal test G3046 and Native EPUB projection at epub.rs2682. Fresh/legacy constructors and direct low-level parsers without this real deferred handback initialize Vec::new. EPUB's new structured payload also initializes empty. Do not copy a raw context onto its new structured raw_xml=None projection. No new file, trait, generic policy, feature flag, public method or field on CT_Drawing is proposed.

Derived Clone copies the actual owned context with the actual raw value. Derived PartialEq includes it, so a changed context cannot pass an old model equality proof. Layout and external struct literals are materially affected. Document the two fields and clone/move/clear behavior, compile actual external Inline/Anchor literals and account for the field inventory, installed/native bindings and three-host SemVer/F321. No assertion that doc-hidden means nonpublic. Existing zero-context raw states preserve their exact direct-copy writer behavior, including old unvalidated raw passthrough.

## Exact reader handback, both containers

Change the EXISTING substantive text.rs raw_with_captured_context signature by adding one actual retained-parent operand and returning its optional deferred context as an owned Vec. CALLABLES spells the complete signature. Actual G2562 Inline and G2655 Anchor pass the existing decoded ancestors obtained from ancestor_prefixes at G2481. These are genuine reader inputs, not emitted TLS, a later model, a root-name guess or equal XML.

Retain all old prefix checks and real work ordering first: validate/finish the actual fact as today, resolve its actual grant vector, retain the actual namespace_uses and subtract ONLY the actual closed_uses receipt from the preceding lost_bindings producer. Never reconstruct those receipts from output equality. The declaration list and map returned by the real first temporary all-bindings parse remain parse-only. The existing lost-wrapper closure still constructs the stored raw and map before this helper.

The new deferral branch is selected ONLY when the real fact resolves complete empty MC grants, retained_parent is explicitly Some, and EVERY remaining external use is held with its same decoded prefix/URI by that actual retained ancestor. Binding comparison is namespace resolution against supplied real scope, not provenance issuance. The existing RawMcCapture complete flag and refusal must be checked, not discarded. A missing/incomplete fact, nonempty grants or any unproved required binding follows the old substantive closure with no invented complete-empty result. Do not return a new error merely because this optimization is unavailable.

On the selected branch, finish/check the SAME already incurred RawMcWork, then move the SAME stored raw, its actual map and the remaining owned namespace_uses Vec into the result. There is no extra full raw copy, new parser, repaired map, URI clone or new account. The actual Vec was produced and observed by the old namespace-use scan. Keep its order. Move it into the container's new raw_namespace_bindings. Do not retain a reference into the temporary scoped_raw, reader, fact or ancestor Vec. When empty, the new field remains an ordinary empty request, not a coverage certificate.

On the old branch, perform the current genuine namespace/MC closure, map and work settlement, then return an empty new context. Its raw bytes are already the same current closed output. Existing direct helper tests explicitly pass None as retained_parent and retain their old error/output/work expectations. Nonempty MC behavior stays existing behavior in this bounded fix. The proposal does not promise an unchanged Body for every MC transformation or certify all opaque alias scopes.

For Anchor, retain the existing source_namespace_bindings projection meaning and filtered values. In the new empty-grant branch, its existing temporary scoped_raw is the actual all-binding parser closure of the SAME raw owner and already exists before the stored handback. Use that real parse image to preserve the old projection-only prefix-selection semantics for the declarations being deferred, rather than changing the result because stored lacks them. In the old branch keep its current stored-image projection. Do not serialize that temporary image or use equality as source/model authority. Both paths keep actual namespace interpretation and explicit default/opaque-value use.

## Actual writer destination and callable closure

Public CT_Inline::to_xml, CT_Anchor::to_xml and CT_Drawing::to_xml retain their exact public signatures. They explicitly select empty external destination for this new raw-context consumer. They must not inherit an unrelated TLS frame simply because a caller happens to hold one. Existing fresh structured/raw-context-empty output remains unchanged.

Their private to_xml_in writers gain a borrowed explicit destination slice. CT_Drawing::write_xml_role_in gains the same explicit parent destination operand. Its public facade passes empty. Its ONE actual production caller is the Drawing branch of CT_R::write_xml_role at T11724. CT_R already installed its real run start scope at T11611, after part/paragraph/run declarations and Source qualification. For Publication use that actual emitted snapshot. for Source use the actual supplied source child context overlaid by the actual run start. Then overlay any declarations actually emitted by the drawing wrapper before handing the destination to Inline/Anchor. A generated root prefix alone does not imply all r/wp/default bindings. Borrow snapshots synchronously and drop them after the write, no mutable lock held across another ledger or callback.

For raw_namespace_bindings empty, preserve the exact old indent plus raw write_all path, with no new parse, namespace validation or status check introduced by these new fields. This preserves old arbitrary authored raw and existing MC-closed states. For nonempty, invoke one shared substantive text.rs raw drawing publisher used by BOTH container writers. It discovers actual external uses under the stored context using the existing strict external binding scanner, retains raw-local shadowing and authored declarations, and compares those real uses with the actual destination. It adds only missing/conflicting inherited dependencies on that SAME raw root. Existing local declaration wins. There is NO deletion or normalization pass over existing raw bytes.

Same valid parent yields the original raw bytes. Empty standalone destination or moved foreign/default/aliased destination yields the required real declaration insertion at the actual writer, preserving that raw payload and namespace meaning. If required context was explicitly cleared by a caller, empty-request legacy passthrough applies. That explicit edit is not a successful read/copy proof and cannot satisfy F374 source-currentness or F405 input claims.

Share the existing raw-root first-event/checked length/escaping/insertion core at T33593-33730. Do not duplicate its parser or call it and then compare output to attach maps. Factor its actual prefix/header/declaration/delimiter/suffix piece production into ONE private visitor consumed by the existing owned-Vec/map output and the new synchronous writer output. Two real consumer implementations justify that private callback generic. Reuse existing RetainedRootPiece transport/generated/escaped meanings and FieldSourcePiece emission where applicable, not a new public piece type or abstraction. CALLABLES names the substantive visitor and shared writer boundary.

Every transport piece is the actual executed original raw slice. Each newly written declaration is generated output. Preserve the existing opening canonicalization/map rule and actual suffix correspondence. Existing incoming map is consumed only when genuine returned-raw/capture correspondence supplies it. absent maps remain absent. Namespace-context values alone cannot construct a WordSourceMap, returned raw fact or Source. Do not mark a newly produced whole Vec as incoming raw input or lose existing copied Word/Field events by sending all bytes through an unqualified fresh serializer.

An actual emission-bearing writer must reserve once at its existing genuine output ledger and use the existing prepaid synchronous transport for those actual pieces. No dummy namespace push, duplicate output copy reservation, unrelated standalone Source acquisition or fake debit is selected. Ordinary non-emission facade behavior remains its explicit existing independent/debt policy, not proof that derived callers lack a parent.

## Native block, frame and whole-part consumers

The body-byte test is not fixed if an intermediate child writer behaves as standalone before later assembly. Concrete ordinary main serialization is N33723/33740 serialized_main_part -> MainPartBlocks::serialize_in at N12752 -> fresh-child frame.body_item_xml at N12864. That lower method at D17883 uses write_body_item_in, which validates/reconstructs the ACTUAL frame root and ancestor work, then installs self.root_binding_scope at D17960 onward before writing the item. It is a part-owned child consumer, even though the returned Vec contains only the child. Keep this scope alive through CT_R's run scope and the new Drawing handoff. Do not pass standalone empty destination on this route.

The scoped Source-from-read and model-lineage branches immediately before N12864 use their actual existing frame/read APIs and preserve their Source/Word rules. They must reach the SAME lower real root/ancestor/current run destination, with their actual emission/parent context. No cache hit, matching output, stored Some or ordinary source proof creates these bindings. Existing kept-root/frame rejection and fallback remain exact.

Whole to_xml_with_body_spans through N33831/N33893 reaches the substantive part writer/root scope. standalone_body_item_xml at D18031 emits an actual full document/body wrapper and installs that actual frame scope, so it is ALSO part-owned, unlike standalone CT_Drawing/Inline/Anchor. Its r/wp root must reach the same private publisher. Source read/probe/normalize helpers N14042/N14054/N14095/N14157 likewise call actual document.body_item_xml and retain its real frame context. No extra Native parser or writer is introduced to infer parent availability.

MainPartBlocks::assemble_in continues copying the already produced child bytes under its actual validated root and old retained-frame decisions. The new context cannot be consumed once under empty scope and then silently reclassified after assembly. Verify equality of fresh whole, piece-assembled, kept/fallback and reopened writer outputs for the exact same item/frame. Public standalone and moved consumers retain the separate closure requirement.

## Error and work contract

Malformed old attributes/namespaces, captured map mismatch, RawMc refusal and old MC validation retain their reached old errors before a successful deferred handback. fact.finish remains required on the selected no-materialization read path. The legitimate reduction of unused read-time closure allocation can change a resource frontier because that output is no longer produced there. Disclose this algorithm change rather than charging phantom old output or claiming every historical quota outcome is identical. No cap/profile/K or input role changes.

At the new real writer, run the existing scanner and checked output planning before its new allocation/write. Preserve old root/escape/overflow causes. A later actual I/O error can leave the writer's old permitted prefix, no blanket rollback promise. Missing context/correspondence cannot become an omitted declaration or a completed empty record. A namespace insertion failure does not install a Native candidate. prior actual copy/parse/work remains paid. Standalone scope cannot suppress old failures by borrowing an unrelated healthy account.

Read-time context storage moves the actually allocated namespace-use Vec, with real longer lifetime. Derived Clone adds actual Vec/string copies and Drop releases those owned strings. Observe capacity, copied bytes, raw maps and prefix/URI comparisons at actual incidence under existing work mechanisms. Do not add a constant invoice, observation-only traversal or claim allocation-free behavior. Existing retained raw bytes/maps/lost-wrapper work stay charged. No whole raw clone is needed solely to store this context.

The TWO new metadata fields are NOT new Body input. Keep the actual HeldModelAcquisition Inline raw-byte and Anchor existing source-context rules unchanged, and do not add the new fields to input census, Word Original, Field membership or Source permissions. Derived metadata and emitted declaration bytes add zero input capacity. An inherited operation keeps its existing actual owner through any later real declaration producer and success gate, without renewal or finishing a borrowed parent.

The actual F374 worker predates F405 ParseCaptureWork. Its current Word/RAW/emission channels are real and can be specified here. no unavailable F405 signature is claimed callable in this worker. Before integrated source qualification, reconcile the new real namespace-output visitor with F405's actually implemented same-parent checked producer and current private Body context, including optional caught refusals and otherwise-successful status. Do not acquire from the new fields or a generated buffer. This is an actual source-composition prerequisite, not a new public F405 helper approved by prose or an invented formal dependency completion.

## Source scope, lifecycle and evidence

Product scope is existing drawing.rs and text.rs, plus Native epub.rs's explicit fresh Inline initializer. Existing lower document.rs tests/held-input assertions and Native document.rs tests are the test carriers. Any necessary lower contextual private caller changes must be disclosed in the exact implementation packet, with F405 composition readiness independently assessed before integration. No new source file or general registry is selected. Field13's cfg-only cleanup is separate. this proposal changes no Field importer, drawing-ID receipt or suffix policy.

Clone/move of parsed models carries raw and ordinary context together. Direct replacement/clearing of either public field is an explicit model edit, not a provenance operation. Existing Native mutable descent retires its model/currentness proof before Arc::make_mut. Equality includes actual context, never substitutes for parsed-model proof. Empty/raw-none constructors ignore context for output and must not invent a raw payload. Public documentation names that ordinary behavior and the struct-literal migration. Complete API/export/cfg/client/Clone/PartialEq/layout/SemVer obligations are material before adoption.

Keep original Source11 strict fingerprints and locators, full preparation and every original malformed/companion exhaustion/atomicity assertion. Require exact Source12 Body XML before/after and prepared-package equality on the original930-byte expected owner, no new normalization oracle. Native IDs/effective model/readback proof remain mandatory. New standalone/moved tests preserve original authored declarations and unknown payload byte-for-byte while showing only actual required new closure. All tests and representative work acceptance are UNRUN. Actual final full hash49/Word/schema/installed/resource/CI/SemVer gates remain pending and cannot be replaced by this contract review.

## Revision2 Q1862, exact comparison transport classification

This is an unadopted NORMAL design remediation after ended independent contractpass1 afbafb04, not a review or source grant. Original direction1 MF6a6455 and every member remain immutable. BASE-PROPOSAL.txt is its complete byte-exact17831B e4046e46 proposal. The preceding text is its substantive full proposal with only five inherited prose semicolons changed to full stops. The exact original is preserved separately and the punctuation changes select no mechanism. This appendix takes precedence ONLY for the added comparison.rs product/test seat, the new metadata's analysis policy and explicit costs/callers/tests described below. All original reader/writer/MC/maps/context/zero-input/work/refusal/public-surface and final obligations remain. No F405 current callable is inferred. F374 approved228456B e3f4103b and fieldf0e6/Native46de remain the actual source epoch.

The TWO public fields remain exactly the same material breaking Rust source/layout/Clone/PartialEq choice. Full model Debug and derived equality include the complete new vector, including insertion order, duplicates and raw-none metadata. No real model, proof, Source, currentness token or retained raw is normalized by this analysis amendment. No third public field/type/method is added. The signature remains CT_Drawing, not a digest or a new public analysis type.

### Narrow classifier, exact header and failure

Add ONE substantive private function in the existing Native comparison.rs:

```rust
fn drawing_namespace_analysis_context(
    raw: Option<&[u8]>,
    bindings: &[(String, String)],
    anchored: bool,
) -> Option<Vec<(String, String)>>
```

It has three current algorithmic consumers, drawing_signature, textbox_identity_analysis and projected_main_textbox_publications_equal. The latter is a separate actual raw-erasing equality path and must not be overlooked. This is an OPTIONAL conservative analysis classifier. It does not return Result, emit XML, add a namespace, perform a typed model read, invoke a writer, infer an origin, establish model/source correspondence, change input admission or acquire/check/finish an account. None means keep the ORIGINAL new vector exactly, including order. It does not mean empty. It supplies no retry, fallback parser or successful source proof.

The classification is deliberately narrower than XML semantic canonicalization. It may prove only that an actual namespace pair supplies the fixed modeled QName seats enumerated below. It is NOT a general foreign/extension/default/opaque equivalence mechanism. Outside that proved transport subset, conservative signature differences remain significant. Existing physical/source guards are still independently required even when this optional classifier succeeds.

Exact algorithm and order:

1. Empty bindings returns Some(empty Vec) without any new scan. This preserves the entire ordinary legacy empty-request analysis path. Nonempty bindings with missing raw returns None, preserving explicit metadata even though the publisher ignores it without raw. Reject duplicate prefix keys by returning None before sorting, lookup-map creation or removal. Duplicate order is never inferred away. Invalid XML namespace declarations, invalid name/value/entity data, unresolved required name prefix, root kind mismatch, multiple roots, nonwhitespace outer text, declaration/doctype or incomplete depth also returns None. Use the existing strict XML validator and an actual single-root Reader walk with explicit namespace frames. Failures are optional-proof failures, not new public errors and not repaired bytes.
2. The expected root is the actual resolved WordDrawing namespace and local inline or anchor selected by anchored. Resolve every QName with raw-local declarations first, then its actual enclosing raw-local frames, then the supplied unique binding vector. Implicit xml retains its fixed XML namespace. Unprefixed attributes have no default namespace. A local rebinding is handled at its actual scope and never replaced by a prefix-spelling assumption. Do not install TLS or serialize a synthetic wrapper to manufacture namespace availability.
3. Only a NONEMPTY prefix whose supplied URI is exactly WordDrawing or exactly officeDocument relationships is a transport candidate. Aliases are allowed only by actual URI resolution and the same exact seats. Default, foreign URI and every other namespace pair always remain significant. Never remove a binding because its prefix happens to be wp, r or a schema-looking string.
4. For a WordDrawing candidate, every external QName occurrence using that actual binding must occupy one of these actual resolved paths: root inline or anchor, direct root extent or docPr, and on Anchor only direct simplePos, positionH, positionV or wrapNone, with direct align/posOffset under positionH/positionV. The root and all listed children must actually resolve to WordDrawing. For a relationships candidate, every such external occurrence must be an embed or link attribute on the actual DrawingML blip at root/A:graphic/A:graphicData/PIC:pic/PIC:blipFill/A:blip with actual graphicData uri=PIC, or id on root/A:graphic/A:graphicData/C:chart with uri=C. A/PIC/C identify exact namespace URIs, never lexical prefixes. Those paths correspond to actual image_relationship_ids, chart_relationship_id, container geometry/docPr/position readers and the existing structured writers. Any external name occurrence outside this finite table makes that pair significant. Unknown children, ambiguous nested matching names, extra relationship attribute seats and foreign/local shadowing are not normalized by assuming parser intent.
5. Actual recognized scalar values at these seats are not namespace tokens: root inline distT/B/L/R, root anchor behindDoc/simplePos/relativeHeight/distT/B/L/R/locked/layoutInCell/allowOverlap, extent cx/cy, docPr id/name/descr/title, simplePos x/y, positionH/V relativeFrom, align/posOffset text, and the above relationship ID attributes. Also exempt actual PIC:cNvPr id/name beneath root/A:graphic/A:graphicData/PIC:pic/PIC:nvPicPr, and graphicData uri when it is the actual recognized PIC or C payload discriminator. These are existing structured constant/string seats, not QName-valued operands. The value is still compared by its existing modeled/source guard. This exemption does not validate or rewrite the scalar or ignore changes to image relationship, dimensions, ID, position, name or title. No new proof follows from matching those values. Other attribute values, text, comments and PI remain opaque for this optional classifier.
6. For opaque data, examine original spelling and actual decoded character-reference spelling. A candidate prefix appearing as a complete NCName token or as the prefix component before a colon is conservatively meaningful, even in comments/PI or an uninterpreted value. Thus scopeOnl&#121;:Token is not missed. NCName-token boundaries use XML NameChar excluding colon, so rId1 is not the token r. Known MC/xsi QName-valued operands use their real existing lexical token interpretation as well. Namespace declaration URI strings themselves are not opaque payload. Unresolved/malformed escaping or inability to classify a token yields None, never removal. This new predicate does not replace the older Anchor source_namespace_bindings substring policy, which remains exact and independently preserves its older conservative cases.
7. A unique candidate with only the proved canonical modeled QName uses and no meaningful opaque occurrence can be removed from this ANALYSIS copy. A pair completely shadowed/unused by actual raw also has no external effect, but may be removed only if it is one of those same canonical nondefault candidates and has no meaningful opaque occurrence. Every noncandidate/default/opaque/unmodeled pair remains in full, regardless of whether it appears redundant. Sort remaining unique pairs by (prefix,URI), without changing values. The result is the prospective ordinary signature data only. Do not add local declarations or manufacture semantic records into an empty legacy vector.

This finite decision closes the normal fresh/parsed image case because the actual structured writer places A/PIC/C namespaces locally and uses the canonical root WordDrawing/relationship dependencies at precisely those modeled seats. It intentionally does not promise that every arbitrary foreign/default/opaque context represented locally versus externally has an equal standalone semantic signature. Such unknown representations remain conservative differences. Native retained-currentness, publication and source-pair paths must use their actual old proofs, never this optional equality as a permission.

### Actual signature consumers, separate direct equality path

In drawing_signature, after the existing clone and BEFORE each container raw buffer is cleared, call the classifier with that actual container's raw/context and anchored false or true. Some replaces ONLY that new vector in the analysis clone. None leaves that vector exact. Keep the complete existing Anchor source_namespace_bindings declaration-only/substring/default/duplicate/sort logic byte-for-byte as an algorithm, including all its old optional closure/error handling. Keep every old scalar, relationship, docPr-ID and shape field. Keep the old final raw_xml=None on the signature clone. Do not mutate the input drawing, publish that clone or mark its field values as read-derived authority.

In textbox_identity_analysis, invoke the SAME classifier separately on the actual outer Anchor and nested Inline in the already-held private paragraph copy, BEFORE the existing raw clearing. Normalize only their new vectors on Some. Keep its original model-shape admission, ID normalization, inner path, all other paragraph/model fields and None exits exact. Do not call the entire drawing_signature and inadvertently replace its distinct old projection-only-field policy. Its actual real caller still compares these two analysis copies only AFTER the old strict captured-source root/id/range tests. The old complete original/edited model equality elsewhere remains untouched.

In projected_main_textbox_publications_equal, preserve the whole existing actual frame/origin/source/parent/context/slot/range/image-ID/changed-ID/byte-prefix and suffix qualification at comparison.rs17841-17960. Immediately before its old outer Anchor raw erasure at17971, classify ONLY that Anchor new vector on each existing private run copy. Preserve its old docPr normalization and complete run-copy equality. Do not normalize the nested Inline or any other model field on this path, because they are not erased here and must still decide full equality. This is the fifth actual raw-erasing site across the three functions. The classifier does not replace any of those prior qualification gates.

No direct consumer signature changes. GuardHost.drawing remains Option<CT_Drawing>, GuardItem equality still includes every old field, the strict run-content signature still retains IDs, terminal run signatures still apply only their existing docPr normalization, and run_signature_with_options keeps its existing field/comment/whitespace options. Debug of an actual complete drawing/model still exposes actual context. Only Debug of the explicitly obtained analysis clone receives the classified new vector. CENSUS lists all actual drawing_signature expressions, production semantic wrappers, direct textbox equality and existing discriminator tests. Test-only diagnostics do not become proof consumers.

### Existing paired projection, bidirectional exact new-field guard

Keep reconcile_projected_drawing's exact public-to-module-private header, old source_namespace_bindings check/restore, text-body removal from comparison copies, full remaining equality check and old error text/order. Its caller at comparison.rs30980 has ALREADY selected the admitted original typed host and actual projected source pair, constructed the actual context and performed its old raw/source/payload mapping. None of those source guards may be removed or replaced by model or metadata equality.

Before final actual!=expected, reconcile the new analysis fields on BOTH Inline and Anchor present on the two corresponding drawings. This is an explicitly selected new comparison substep, not a new public API or a permission check performed by a stored context field. Add the following substantive private predicate in comparison.rs, called for the two actual container kinds:

```rust
fn projected_drawing_namespace_context_matches(
    projected_raw: Option<&[u8]>,
    projected_bindings: &[(String, String)],
    authored_bindings: &[(String, String)],
    context: &[(String, String)],
    anchored: bool,
) -> bool
```

The operands are the ORIGINAL containers' new fields and projected raw, not vectors recovered from a raw-cleared signature or a fresh serialized model. The actual context uses the caller's existing xmlns/xmlns:prefix key representation. This function has two real substantive invocations, Inline and Anchor. No new carrier or authority object is introduced.

If both original new vectors are empty, return true with no new scan, preserving all old projection behavior. Otherwise require unique prefix keys in each vector and unique effective xmlns keys in supplied context. Duplicates or a malformed new operand return false, with no choice of first/last entry. For every prefix shared by the two new vectors, the URI must be byte-equal. A changed meaningful URI cannot be excused by a different envelope context. For each extra projected pair, require exact membership in the authored vector OR exact prefix/URI in the caller's actual supplied context. This is the SAME already-selected envelope exception as the old projection field, applied only inside this admitted paired operation. It is not available to drawing_signature or any standalone model equality.

Require actual complete projected raw with the expected resolved inline/anchor root whenever a nonempty vector needs this proof. Walk its real namespace scopes with projected bindings plus the actual supplied envelope only as the external domain. Resolution order is actual current/enclosing raw-local declarations, then the projected vector, then the actual supplied envelope. The projected vector cannot acquire authority by overriding an authored shared prefix: the preceding shared-prefix equality check is mandatory. Every reached external QName/known QName-valued use of a prefix from the UNION of new vectors must resolve to its authored URI when one exists, otherwise to the exact admitted extra URI. No absent binding, context disagreement or malformed read can turn into an empty result. Actual raw-local declarations shadow that external domain and are not reclassified as new inherited dependencies. They retain the already-required old source-pair/raw and modeled-body guards. This walk is a namespace dependency check, not another typed model parse.

For an authored pair absent from projected metadata, that same actual raw walk must show that every external use of its prefix resolves to the authored URI from the supplied envelope, or that the prefix has no external use because the actual raw supplies its own local declaration/has no such use. A truly absent required external binding fails. This closes the other direction, including a projected parser that has already locally closed the dependency. Do not require an XML insertion, typed parser replay or a new Source to make the vector lengths equal.

Only AFTER this actual check succeeds may the two raw-cleared ANALYSIS clones use the authored CLASSIFIED new vector on both sides for their existing full non-text equality. Existing meaningful outside-source dependencies remain independently owned by the already-admitted original source pair, and actual body differences remain owned by the existing separate body guards. Do not use this step to admit a caller that bypassed those guards. False returns the existing projected drawing has an unproved namespace dependency at {location}, after the existing old projection-field check and before the existing projected drawing changed non-text source failure. A preexisting old failure retains priority. No successful equality alone grants a source relation.

Keep projected.raw_namespace_bindings itself EXACT after success. It belongs to the actual newly parsed raw value and is required by the real writer. Do not overwrite it with the authored vector just because the analysis copies matched. Keep the old live source_namespace_bindings restoration exactly as before. This separation is mandatory in both fresh/parsed and actual edited-textbox envelope tests. Call-site signature and prior source-map/error/install boundaries stay unchanged.

### Concrete caller and error dispositions

Production drawing_signature callers remain GuardProjection host analysis, strict/general run signature, terminal comparison signature and paired projection. All receive the SAME classifier by the unchanged CT_Drawing return. The extra normalized-ID/relationship/text-body operations already performed by those callers retain their positions. The test-only policy diagnostic still prints actual drawing and normalized signature separately.

textbox_identity_analysis remains its distinct actual outer/nested drawing model copy, with the two new classifier calls before old raw erasure. projected_main_textbox_publications_equal retains its distinct fully qualified source-pair path and adds only its two per-side outer Anchor classifications at the one existing loop site. Its protected ID-pair byte comparisons and scoped root equality precede its actual equality result. Existing receipt/currentness/model-equality routes in Native document.rs, lower document.rs, template.rs, Field and the model types are NOT switched to this classifier. General complete model Debug/PartialEq is not a semantic signature API and remains complete.

Optional classifier failure creates no new Result. It leaves the complete original context on the signature copy, so invalid/unknown data can only remain significant. The paired projection predicate can produce its old unproved-dependency error on newly invalid/mismatched metadata, but cannot preempt an earlier old source/namespace/relationship failure or install a candidate. No broad ignore-context bit, residual digest, normalized source image, cache, registry, observer, account or public surface is proposed.

### Explicit work and behavioral cost

Compared with the original function, Inline previously cloned and erased raw without a namespace analysis pass. Each nonempty new context now adds one strict lexical validation and one actual namespace/opaque Reader walk, its actual depth frames, decoded values, unique-prefix set and residual Vec/string clones. Empty new contexts add neither pass. A duplicate/missing-raw failure stops before those passes. Anchor retains its entire existing optional closure Vec, strict validation, Reader/declaration/span/lexical-copy/unescape analysis and unique sort. The new classifier is ADDITIONAL only when its new context is nonempty, not a claim to reuse an unavailable old fact or remove that old work.

The paired predicate adds one actual validation/namespace walk of projected raw for a nonempty new context union, actual context lookup/comparison storage and strings at incidence. It does not scan authored raw, run a typed reader, serialize either model, allocate an output XML Vec or replay the original operation. The two real container calls are separate actual work if both malformed public containers are present. Pure local copies/sorts get no invented Body check or new input credit. Count any existing applicable comparison/Raw/Word copy and capacity observations at their actual sites and measure the new scans/retained metadata in the ordinary workload. No new observation-only loop/framework or constant invoice is permitted.

F405 same-parent composition stays a concrete FUTURE source task. This F374 worker does not already expose F405's current helpers or Body operands. Before integrated source qualification, reconcile any actually-accounted new validation/namespace analysis with the original operation's real private parent, source/error/caught-refusal laws, without buying another account from analysis metadata or raw output. An optional namespace equality is never funding proof. All representative timing/RSS/storage bounds and full microscope remain pending.

Adding new metadata to signatures is an intentional analysis behavior change. Unique insertion order is normalized only in the explicit semantic copy, canonical modeled-only transport can be ignored only after the stated proof, and uncertain/default/foreign/opaque states remain significant. Label that behavior in the feature commit and state exact expected delta. Do not silently fold it into the public-field initialization or call it a file move. Output changes remain the original separately selected read/write-context fix. Never re-record the49 hash baselines. No hash delta or favorable performance result is claimed by this static design.

### Existing-file scope and retained HLD/risk duties

Add existing crates/rdocx/src/comparison.rs as a PRODUCT and existing test-module seat. The other product seats remain lower drawing.rs/text.rs and Native epub.rs's explicit fresh initializer. Existing lower document.rs and Native document.rs tests remain. No new product file/module/trait/generic/public method is selected. The original raw-root callback generic retains its two real consumers and original rationale.

Use the original approved F374 HLD impact list, with current-intent prose for raw-context storage/read/write/analysis separation, complete public equality versus semantic analysis, actual costs and conservative imported-state behavior. Do not add a second HLD specification or mark future F405 composition built. Parser/serializer, published public API, compatibility/ordering, cached projections, multi-parent relocation and shared semantic behavior risk rows apply. Required final checks remain original full hash49, schema/order and unknown XML preservation, installed bindings, deterministic layout/Word, package/public-client/three-host SemVer/F321 and ordinary resource qualification. This amendment adds same-input signature/guard/projected-acceptance tests across local/native/standalone/moved/reopened forms. None of those gates runs or passes by this packet.

COVERAGE-REVISION2.md gives the exact finite discriminator contract. All its cases are UNRUN and require a different independent contract review before canonical adoption or source authority. No required F374 card, strict stale guard,930-byte source owner, existing field receipt/suffix contract, provider, completed-origin, MC, budget, map, work or final gate is relaxed.


### Exact context-aware validation supplement

# Q1858 revision3, Q1863 context-aware analysis validation

NORMAL design remediation after independent pass2 c4f6a470 ENDED1D0S0N. This is a bounded prospective supplement, not a review, approval, source grant or runtime claim. Read original direction1 MF6a6455 and complete revision2 MFafedcd4c in full. Both remain immutable. Revision2 preserves the whole original proposal and explicit two-public-field costs. This supplement overrides ONLY revision2's context-free strict-validation prerequisite, its corresponding shared lexical mechanism, callable inventory and validation/token-flow cost. All original reader/writer, metadata, semantic classification, source/currentness/copy/old error, comparison caller, public compatibility, unknown-state, test and future F405 duties remain.

## Actual source and selected invariant

Actual core xml.rs is23221B SHA122601e564ea4787800b6ee3889b55a5b0bc8da45b79012190bcc8c68f59f781 in the ordinary F374 worker. validate_strict_xml_1_0 at55 has no inherited operand, creates empty namespaces at62 and rejects absent named bindings through private resolve/validate_bound_prefix at151/330. It is NOT the selected fragment validator. No seeded overload exists or is proposed. Do not call it before or after the new walk on the raw deferred fragment. The older Anchor projection-only algorithm keeps its existing separate actual closed-image validation exactly.

Actual available public building blocks are oxml_core::xml::validate_xml_qname at339, is_xml_1_0_character at394 and QuickXML0.41.0 Reader/events/attribute methods selected by the actual locked dependency. xml.rs private validate_element, namespace validator, XML Name validator and reference validator are not callable from Native. The following concrete private implementation deliberately uses the two public lexical primitives and the actual public QuickXML methods instead. No Core product/API edit, wrapper XML, writer/serializer, typed read, Source conversion or new account is selected.

## One substantive walk, two actual consumers

Add the following exact private concrete result and function to existing Native comparison.rs. The result is call-local analysis facts, not a retained model, reusable source certificate, namespace publication, provenance or budget. No trait/generic/module/file/public API is added. It has two real consumers today, the new-field classifier and paired projection predicate.

```rust
struct DrawingNamespaceAnalysis {
    transport_only: Vec<String>,
    external_uses: Vec<(String, String)>,
}

fn drawing_namespace_analysis_walk(
    raw: &[u8],
    bindings: &[(String, String)],
    envelope: &[(String, String)],
    watched: &[(String, String)],
    anchored: bool,
) -> Option<DrawingNamespaceAnalysis>
```

bindings keys are decoded prefix strings, envelope keys use the EXISTING xmlns or xmlns:prefix representation, watched contributes prefix NAMES ONLY. A watched URI never supplies namespace availability. Validate watched entries under the same prefix/URI/reserved/character/uniqueness law as other new metadata, but ONLY their names enter the watch set. Never insert watched values into the resolver or transport-only candidates. Actual inherited namespace resolution is raw-local frames, then bindings, then envelope. A binding/envelope overlap follows that actual precedence and the paired caller's preceding shared-prefix/URI guard, not a merged first/last arbitrary entry. Neither empty input nor a watched value acquires a namespace or Source.

Callers:

1. drawing_namespace_analysis_context retains its revision2 header and exact empty/duplicate/missing-raw guards. For a reached nonempty valid raw it invokes walk(raw,bindings,&[],&[],anchored) ONCE. None keeps the original new vector exactly. Some permits removing ONLY entries listed in transport_only, retaining every other pair and sorting the unique residual as revision2 selects. It does not rerun any namespace Reader or typed parser.
2. projected_drawing_namespace_context_matches retains its revision2 header, both-empty shortcut, uniqueness, shared-prefix equality and actual-envelope-extra guards. Its ONE walk is walk(projected_raw,projected_bindings,context,authored_bindings,anchored). None means false. external_uses provides the actual namespace-resolved external QName/QName-value/opaque dependencies needed by the exact forward/reverse revision2 predicate. It never treats transport_only as source authority or uses authored watched values as inherited scope. It adds no second validation or lookup Reader. The actual projected context stays attached to its actual raw after analysis equality, as already selected.

All five raw-erasure sites and the two container predicate invocations remain precisely revision2's census. No existing consumer signature, source proof, allowed inner-body interval, GuardItem field, docPr/relationship/scalar guard or current frame/origin gate is changed. This shared walk is not inserted into a complete model equality or ordinary empty-request route.

## Input and reader setup

First use std::str::from_utf8(raw), and check EVERY literal character using the actual public is_xml_1_0_character. Failure returns None. This is one character pass, not a context-free namespace validation. An initial UTF8 BOM is allowed and handled by the actual Reader. No encoding declaration or alternate encoding is admitted. Later BOM characters are ordinary data subject to depth and outer-text rules.

Validate each metadata prefix as an NCName using validate_xml_qname(prefix.as_bytes()) and require its returned prefix to be None. Empty prefix is allowed only as the default key. Reject xmlns as a supplied prefix. Validate each already-DECODED URI's literal characters with is_xml_1_0_character without unescaping it again, trimming, URI normalization or scalar/copy input credit. Named namespace values must be nonempty. xml may bind ONLY the XML namespace. No other named or default prefix may bind XML or XMLNS namespace, and xmlns cannot be rebound. A default empty namespace is allowed. Validate both independent supplied domains even if one is shadowed by the other. Duplicate keys inside either domain fail, while the documented cross-domain overlap retains its explicit precedence. Invalid envelope key syntax fails. The implicit xml binding is fixed even when not physically supplied. There is no general URI parser or rule that prefixes resembling schema names imply a schema namespace.

Create ONE actual QuickXML Reader::from_reader(raw). Set trim_text(false), check_comments=true, check_end_names=true, allow_unmatched_ends=false, allow_dangling_amp=false, expand_empty_elements=false and trim_markup_names_in_closing_tags=true using actual0.41 Config fields. No DTD/entity resolver is installed. Use read_event_into on the same reader/buffer to EOF. Any reader/decode/attribute/reference/checked-length error returns None. Depth and frame/index arithmetic use checked operations. No incomplete result is returned as a successful empty fact.

Maintain actual namespace scopes with a call-local resolved binding map, previous-value undo entries and heap frame marks, plus a resolved element-path stack. Seed the map ONLY from the validated actual metadata domains. A physical declaration shadows it only for the real element frame. Empty events enter/validate/leave exactly once without poisoning the following sibling's scope. End validates before leave, then restores the prior binding. No namespace map is retained past this function or installed into TLS/models.

## Start, Empty and End validation

For each Start/Empty, validate the element QName and every attribute QName with the actual public validate_xml_qname. Use the actual attributes() iterator with duplicate-key checks enabled. Iterate its actual list in two phases within this event: collect/decode/validate declarations and attribute values, enter all declarations for this element, then resolve element and ordinary attribute expanded names. Declaration order within an opening cannot change namespace meaning. No second XML Reader or full-buffer closure is performed.

Every attribute value must be quoted and syntactically admitted by that iterator. A literal less-than byte fails BEFORE decoding, while an escaped legal less-than character remains permitted. Decode/normalize each value ONCE with actual decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder()). It accepts only actual predefined/numeric references without a custom resolver. Unknown/malformed references fail. Every resulting character must satisfy is_xml_1_0_character. Reuse that actual decoded value for declaration, QName-value and opaque analysis rather than unescaping a URI twice. Owned normalized values/frames are real allocations and copies.

xmlns and xmlns:prefix are declaration attributes, with prefix/name/reserved/empty rules above applied to their DECODED URI. Validate duplicate lexical declaration keys through attributes(), including duplicate xmlns or xmlns:p. Reject any element using the xmlns prefix. Resolve a named element or named nondeclaration attribute through the seeded actual map and reject an absent/empty named binding. Unprefixed element uses the current default, if any. Unprefixed attribute uses NO namespace regardless of default. xml names use only the fixed XML namespace.

For ordinary attributes, build an actual per-element HashSet of (resolved namespace Option<String>, local String), after the declarations have entered. A duplicate expanded tuple fails even when the raw prefixes differ or declaration URI character references differ. Namespace declaration attributes are excluded from that ordinary expanded set because their lexical duplicate/reserved rules already decide them. Preserve no attribute Result past a failed event. The set's real clones/capacity are cost, never input capacity.

Exactly one root must occur. Its actual resolved namespace must be WordDrawing and local inline/anchor as selected by anchored. Track depth even for unknown extension subtrees and reject a second root. Every End QName is validated, must match its actual literal Start QName under check_end_names and must have its actual current binding before the frame is popped. A same-URI differently spelled end prefix is still a literal mismatch and fails. EOF requires one complete root and an empty element/frame stack. No fake canonical prefix or model equality proves any of these properties.

## Text, references, CDATA, comments, PI and prohibited events

Depth-zero character data is permitted ONLY when its actual literal characters are XML S: space, tab, CR or LF. GeneralRef and CDATA outside the root fail even if they would decode to whitespace. Complete valid comments and PI may occur before/after the one root, as XML Misc. Every Decl and DocType event fails, including otherwise valid XML1.0 declarations. No external subset, user entity or document prolog is processed. This is the already-selected raw drawing fragment domain, not a new global document parser.

Inside the root, Text must contain only legal XML characters and no literal CharData sequence ]]>. Use actual event raw bytes for that literal check. Adjacent Text chunks retain the last two literal characters until a non-Text event so a reader split cannot hide a literal forbidden sequence. A GeneralRef breaks literal continuity: ]]&gt; is permitted because it is not the forbidden literal sequence. The reference's decoded character still enters the meaningful opaque token stream. A less-than produced by an entity is data, not parsed again as markup.

For GeneralRef, invoke actual reference.resolve_char_ref(). Error fails. Some(character) must satisfy is_xml_1_0_character. None requires actual reference.decode() and exact membership in amp,lt,gt,apos,quot, with their usual single-character values. Unknown entity, invalid digits/base, out-of-range/surrogate/control character and dangling reference fail. There is no recursive expansion. Feed the decoded character into the CURRENT text token stream without flushing it, so scopeOnl&#121;:Token is recognized as scopeOnly:Token. Numeric references in attribute values follow the actual attribute normalizer above and receive the same legal-character check.

CDATA uses its actual XML1.0 content method for line ends/UTF8, never entity-unescapes its literal body. Its text joins the current inner text token stream across Text/CDATA boundaries, so splitting a watched prefix across those adjacent character-data events cannot manufacture a transport-only result. Reader errors for an unterminated CDATA fail. Original CDATA bytes are not rewritten.

Comments retain check_comments=true, and explicitly require no -- in their actual content and no terminal '-' before the closing delimiter. Reader termination/syntax errors fail. PI target is an XML Name, not a namespace QName. Validate UTF8, nonempty name, first-character NameStart/colon and subsequent NameChar/colon, and reject case-insensitive exact xml. Do NOT use validate_xml_qname(target) directly: valid XML Names may contain leading/repeated colons or a digit after a colon. Derive the exact name-character test from the public primitive: for a noncolon initial character call validate_xml_qname on its single UTF8 character and require no returned prefix. For a noncolon later character call validate_xml_qname on a stack byte buffer holding '_' plus that character, again requiring no returned prefix. The underscore supplies a valid NCName start while the actual character is checked as NameChar. Colons are handled explicitly. This is at most five stack bytes, not a new Core API, per-character heap String or prefix-resolution claim. The same NameChar predicate supplies revision2's NCName-token boundaries. PI content is literal XML character data under its own terminator, not an attribute list or a QName namespace binding. No entity expansion is required within PI or comments.

Flush ordinary text token state before Start/Empty/End/comment/PI. Scan each comment and PI target/content as its own opaque stream without joining through markup. Their literal ampersands/character-reference-looking text are legal, never a lexical-validation failure. For the prior conservative metadata promise, additionally inspect a reference-decoded LOOKALIKE only if the existing quick_xml::escape::unescape succeeds on that opaque content. That optional extra view is not XML reference validation, actual namespace availability or provenance. On its decoding uncertainty keep affected canonical candidates significant rather than returning transport-only. It does not create an invalid-input error for a legal literal ampersand in a comment/PI. The old Anchor substring/closed-image algorithm remains entirely independent and unchanged.

## Actual namespace facts and token flow

Within this same walk use revision2's EXACT finite resolved modeled-seat table and scalar exemptions. No table is broadened. transport_only contains only unique nondefault metadata prefixes whose actual URI is WordDrawing or relationships, whose actual external uses all occupy those modeled seats, and which have no significant opaque occurrence. Foreign/local-shadow/default/unmodeled/unknown use cannot be omitted by prefix spelling. A canonical binding with no external use is removable only under the same already-selected unused/opaque restrictions. An unknown or partially scanned event never yields transport_only.

external_uses records the actual external prefix and decoded URI at each reached QName or recognized MC/xsi QName-valued dependency and each meaningful watched opaque token. Raw-local bindings govern their actual local occurrences, so those occurrences are not external uses. Named dependencies with no actual available URI fail. A watched name only requests observation and cannot fill that missing URI. For opaque tokens, match only whole NCName token or prefix-before-colon as revision2 selects. Consider the union of actual domain prefixes and watched prefix names, so the paired reverse case cannot overlook an authored prefix merely because projected metadata dropped it. URI comes exclusively from the actual resolver at that occurrence. Unknown arbitrary opaque text is not promoted into a namespace requirement merely because it contains a colon, but a watched missing required external dependency cannot be certified as empty.

The lower pub(crate) root_attribute_value_prefixes at text.rs1418 is NOT callable from Native. In this private walk reproduce its exact selected extraction, with no new public companion: for resolved MC Ignorable/MustUnderstand use split_ascii_whitespace tokens as prefixes. For resolved MC ProcessContent/PreserveAttributes/PreserveElements take only tokens containing a colon and use the segment before the first colon. For resolved xsi:type take each whitespace token, using the segment before the first colon or the empty default prefix when it has none. All other attributes have only their ordinary opaque-token treatment. An absent default namespace resolves to the empty namespace, while an absent required named prefix fails. Do not expand this into a new MC validator, rewrite values or treat this dependency census as capture grants.

Facts have deterministic order: external_uses follows actual Start/Empty element-name first, then ordinary attribute source order and their selected value dependencies, then reached opaque content. End QName validation adds no duplicate dependency occurrence. Do not deduplicate away actual occurrences. transport_only is sorted lexically by its unique prefix before return. Neither result is returned before valid complete EOF.

Maintain token state across actual Text and GeneralRef events, across Text/CDATA adjacency, and across decoded attribute-value characters. Do not concatenate across separate attributes/elements or comments/PI boundaries. Actual original token spelling and actual decoded spelling remain conservative views where revision2 selects them. Use the public QName-based NameChar test above for Unicode-safe boundaries, not an ASCII-only prefix search. The existing recognized MC/xsi value token rules still determine their real QName-valued namespace dependencies, including required absent-prefix failure. Return facts only after complete valid EOF. No early transport-only success precedes a later malformed tail.

## Error, work and composition boundary

The walk has no public Result/error mapping. Any lexical, namespace, reader, character, reference, duplicate, root/depth or classification uncertainty that prevents the required complete facts yields None. Its callers retain revision2's exact None dispositions: classifier keeps complete original metadata and paired predicate returns false at the already-selected old unproved-namespace error boundary. Old preceding source/projection/relationship errors remain first. No candidate is installed, no actual raw/context is normalized and no parent is finished by this optional analysis.

This replaces the unavailable context-free strict-validator-plus-second namespace Reader with ONE UTF8/literal-character pass plus ONE context-aware Reader event walk. Per-event decoded values, namespace maps/undo/path stack, expanded-attribute set, token buffer, transport-prefix vector and external-use pairs have actual lengths/capacity/clones. A conservative comment/PI lookalike view can add its actual unescape allocation and token traversal. Observation uses existing actual work mechanisms only at real incidence. No new observer, constant invoice, new source input, generated XML buffer or timing claim is supplied.

The original old Anchor projection analysis retains its preexisting separate closure/validation/scan/lexical-copy cost. New empty/duplicate/missing-raw shortcuts stay exact. No whole drawing raw clone is added solely for this validator, beyond the preexisting analysis model copy. Fact storage is operation-local, released before actual installation/publication. The new private type adds zero public ABI or MODEL/Word/Field/Source input credit. Actual integrated F405 parent/account composition and all representative resource obligations remain future work, with no inference of a current seeded validator or new Core/Body API.

COVERAGE.md adds actual inherited wp/r positives for both consumers and strict malformed/reserved/expanded-duplicate/reference/token boundaries. Every original and revision2 discriminator, old five-site caller census, complete model equality/currentness, labelled analysis behavior change, public two-field cost and all final gates remain. All new cases are UNRUN. Different independent pass3 and Root adoption precede any source authority.


### Original discriminator union

# Required existing-module discriminators

All UNRUN obligations. No new binary/file/module or observer.

| Consumer/lifecycle | Exact discriminator |
|---|---|
| Original Native strict owner | Source11 original StoryId/direct locator passes after full preparation, then all old physical/fragment/real changed-owner negative tails. Never refresh by ordinal. |
| Exact Native body | Source12 original picture bytes/name/12pt by9pt, canonical Body930 stays exact through preparation and actual prepared package, with held model/parts unchanged by getters. |
| Inline and Anchor whole part | Real standard r/wp ancestors, no local declaration originally, actual ordinary parse/write and unchanged geometry/raw payload. Same-parent output keeps raw bytes. |
| Actual Native pieces | frame.body_item_xml child, full body-spans, MainPartBlocks assembly, kept-frame rejection/fallback and actual package flush agree for one current frame/item. No inline declarations appear merely because the child Vec is published before assembly. |
| Public standalone | Parsed Inline, Anchor and Drawing to_xml explicitly lack a parent and emit actual required external closure even if unrelated TLS is active. Payload remains exact and names resolve correctly. |
| Move | Clone/move to same parent, missing parent, foreign r/wp, alternate/default namespace and nested parent. Real destination determines necessary insertion, not old model pointer/ordinal. |
| Authored identical | Original explicit local canonical r/wp remains byte-exact and is never stripped. Foreign/local rebindings retain their own identity and shadowing. |
| Lost wrapper | Bindings introduced/rebound only by discarded w:drawing wrapper remain closed before stored handback, regardless of equal ancestor URIs elsewhere. |
| MC | None/incomplete fact, nonempty actual grants, local shadow, unused/lost/default/opaque QName-valued prefixes, actual old error and already refused capture retain old substantive closure. Existing helper None tests stay exact. |
| Raw/map | Genuine returned raw map survives actual prefix/declaration/suffix copies, newly written declaration Generated only. No map gives no invented Source eligibility. |
| Public states | New fields empty retains legacy arbitrary raw passthrough. New explicit nonempty context has documented ordinary validation/closure errors. raw_xml None does not manufacture payload. |
| Clone/equality/currentness | Actual context cloned/moved with raw, includes PartialEq, no global registry, Native COW retirement remains. Explicit raw/context edits are model edits, no origin by equality. |
| Work | Original held MODEL/actual root parent, new context adds zero Body input, same inherited account through write/refusal/final gate. Real read storage move, actual clone/string capacity, copied chunks and failed prefix observed. No copied-output allowance or new root. |
| Errors | Old malformed/namespace/capture/map/refusal first causes, new writer overflow/escaping/I/O prefix, caught refusal prevents successful live Native install. |
| API | All current public struct literals migrated explicitly empty, an external Rust client for both structs, real binding/layout/Clone/PartialEq inventory and final three-host SemVer/F321 disclosure. |

Before source authority, independent review must close the explicit two-field surface choice, actual shared piece-emission mapping/work, complete private caller union and F405 parent composition. No static clean review qualifies runtime, provider completion, hash deltas or final sprint acceptance.


### Additional comparison discriminator union

# Revision2 additional discriminators, all UNRUN

Original direction1 COVERAGE remains mandatory in full. These cases close Q1862 and do not replace original F374 owner, MC, map, work, public surface or final acceptance.

1. Canonical image transport, Inline and Anchor separately. Use the real existing authored picture constructors and actual document writer with the true r/wp root, normal image relationship and geometry. Read through the actual ordinary document/drawing parser, not a forged raw field or counterfeit capture. Compare original locally closed and inherited dependency forms after real read. Verify new-field classifier removes ONLY proved modeled QName dependencies and old physical/raw/context bytes and model remain untouched by analysis. Assert drawing_signature and both run-content/terminal forms agree where the old projection-only context agrees. Verify relationship ID, dimensions, docPr ID/name/title/crop/wrap positions retain old distinctions. Name rId1 and ordinary Picture 1 are known scalar values, not fake QName payloads.
2. Fresh versus parsed. For Inline, fresh canonical picture and its ordinary canonical parsed model agree in the comparison signature after old expected scalar/name defaults are explicitly held equal. Full model equality remains unequal when raw/context differs. For Anchor, keep the OLD source_namespace_bindings behavior: a fresh empty old projection field is not silently equated with a nonempty old parsed field. Assert the new vector adds no extra modeled-only difference, and prove the actual existing paired projection with its real supplied envelope succeeds and retains its old field normalization. Do not change old source namespace tests to manufacture unconditional fresh/parsed Anchor equality. Include actual chart relationship and actual external-link reader variants, preserving supported/unsupported payload behavior.
3. Alias names. A QName alias that ACTUALLY resolves to WordDrawing or relationships at an enumerated modeled seat gets the same classifier decision as the canonical spelling. A schema-looking prefix bound to urn:foreign does not. A root/attribute QName local shadow is resolved at that exact frame. A matching local-only unrelated URI elsewhere cannot prove transport. Include canonical WP prefix at an unknown child and R prefix at a foreign or non-blip attribute seat, which stay significant.
4. Opaque and default identity. Real nonempty context with identical raw and two actual differing meaningful URIs produces different analysis signatures for unknown/foreign QName seats, default namespace, opaque attribute QName, text, comment, PI and character-reference-spelled prefix. Repeat with canonical namespace URI but meaningful opaque token: canonical URI alone must not erase it. An unrelated URI declaration local versus inherited is conservatively allowed to remain a signature difference outside the finite modeled transport domain. Do not claim this optional classifier canonicalizes arbitrary XML. Preserve every existing old Anchor declaration-only/substring/default test byte-for-byte as an oracle.
5. Unique order versus duplicates. Reverse a genuinely unique new vector: full model Eq changes, semantic classifier output sorts. Introduce two entries of the same prefix with different URI and reverse them: classifier returns None, exact original order survives and analysis remains different. Include repeated identical pair, duplicate context xmlns keys, empty prefix, invalid/reserved prefix, missing raw, malformed XML, multiple roots, unknown entity, incomplete depth and old invalid-raw copies. None is never converted to empty, no public Result is invented, and original complete model remains exact. Empty new vector creates no new pass or validation.
6. Actual projected envelope. Drive the real existing comparison typed-textbox projection to reconcile_projected_drawing through its current admitted source pair and actual context. Test outer Anchor and nested Inline, real edited inner body and independent non-text source. Exercise an actual extra projected dependency supplied by that envelope, and the opposite representation where actual local closure removes an authored dependency from the new vector. Compare complete projected result and later real serialization/reopen. The live projected vector must remain attached to its actual raw, despite analysis-copy normalization. Wrong shared URI fails even when a different supplied envelope contains it. Missing required external binding, invalid/duplicate metadata or context, wrong root and meaningful non-text edit fail the exact old error/atomicity path. Old source/relationship/namespace failure still precedes any new predicate failure. Bypassing the existing admitted source pair is never a valid positive fixture.
7. Separate textbox ID analysis. Use the actual existing outer/nested ID-only source-pair control and call its real operation, retaining every old root/id/raw-range precondition. New modeled-only transport metadata no longer spoils its private paragraph equality. Real namespace/default/opaque/duplicate/other-field differences remain conservative negatives. Separately drive projected_main_textbox_publications_equal with its actual origin/frame/source-slot/complete-parent positive and all existing negative cases, preserving complete nested Inline/Field/carrier inequality. Only its already-erased outer Anchor new vector is classified. Keep strict run-content ID inequality and terminal comparison-only ID normalization separately, and preserve entire original/edited live paragraphs/models.
8. Consumer union. Exercise strict run_content_signature, comparison_run_content_signature, run_signature/default and options, GuardProjection/GuardHost/GuardItem non-text equality, actual projected reconciliation textbox_identity_analysis and projected_main_textbox_publications_equal. Compare same input across applicable native update/acceptance/serialize/reopen. Do not replace all paths with the one classifier unit test. Debug on a complete original model includes actual vectors, while only the explicitly obtained analysis clone is normalized. General model Eq, lower held acquisition/currentness, Native COW/source proofs, Field patchers and template frozen-owner comparisons retain actual vectors.
9. Cost and failure. Observe empty/new/nonempty/duplicate/missing-raw incidence, actual strict-validation and Reader passes, namespace-frame depth/capacity, decoded spelling/string copies, vector clone/sort and paired walk at their real work sites with existing mechanisms. Compare bounded same-input ordinary workload including many drawings, deep scopes and opaque values. No counters merely read to silence a warning, new observer or source capacity derived from metadata. Keep explicit F405 actual-parent source composition before integrated qualification, all required failure-prefix controls and original final resource riders. No static count is a runtime pass.

Minimal wrong implementations rejected: unconditional new-vector clearing, prefix-spelling allowlist, full model equality used as source permission, skipped opaque/character-reference use, default dropping, duplicate collapse, first-envelope-entry wins, losing the projected context after matching, changing old Anchor projection policy, missing separate textbox raw erasure, copied output as new Body input, hidden extra serializer/read or budget renewal.


### Contextual validation discriminator union

# Q1863 contextual validator discriminators

All original direction1 and revision2 acceptance remains. These are additional UNRUN cases in the existing comparison.rs tests module, not a new test file/binary. No source authority or runtime outcome follows from this matrix.

1. Genuine deferred Inline and Anchor. Use the real existing picture fixture/ordinary parser after the prospective read-context repair, with actual retained wp/r parents and no local wp/r declaration on retained raw. Assert nonempty original raw context. Both actual helper consumers must reach valid facts, not None caused by an empty namespace resolver. Standalone classifier drops only canonical modeled-seat metadata, and its inherited versus locally closed/fresh picture signature matches within the exact revision2 domain. Full model Eq and retained raw remain distinct and untouched. Preserve the Anchor old projection-only context rules separately.
2. Literal unit positive independent of typed-reader admission. For each inline/anchor root, use wp root/extent/docPr, locally declared DrawingML graphic/graphicData, PIC pic/blipFill and DrawingML blip with r:embed. Supply actual decoded wp=WordDrawing and r=relationships only in the caller vector. No physical wp/r declaration exists. Full namespace walk succeeds and proves the actual modeled seats. Repeat a resolved alias for each prefix, local default changes and local sibling shadow restoration. Wrong URI under a schema-looking prefix does not count as modeled transport. These unit positives are not Native/schema acceptance.
3. Real paired positive. Drive actual reconcile_projected_drawing from its existing admitted source pair and actual envelope. Exercise Inline and Anchor, changed allowed textbox body, extra projected metadata from that actual envelope, and authored dependency absent from new projected metadata because the real raw closed it locally. The paired predicate uses the same walk with the actual bindings/envelope domain and watched NAMES only. Assert full result, original source custody and unchanged live projected raw/context after successful analysis-copy normalization. A watched authored URI with no actual projected binding/envelope/local declaration must not fill a missing namespace.
4. Duplicate expanded attributes. Actual same-root p:a and q:a with p and q bound to the same URI fail even if prefixes differ, one binding is inherited and the other local, or local URI spelling uses a character reference. Different URIs are not duplicates. Unprefixed a and p:a remain distinct when default namespace equals p URI, since unprefixed attributes have no namespace. Repeated lexical attributes, duplicate xmlns or xmlns:p fail before a complete fact. Namespace declarations are not ordinary expanded attributes.
5. Reserved and empty bindings. Test xml at exact XML namespace, wrong xml URI, other prefix/default assigned XML or XMLNS URI, forbidden xmlns prefix, named empty binding, valid empty default, malformed/non-NCName prefix and duplicate metadata/envelope keys. Check both physical declarations and supplied decoded domains. A metadata URI containing a literal ampersand stays a decoded value, not a second entity expansion. No prefix-spelling proof, trimming or URI normalization is admitted.
6. QName/structure. Missing required named prefix, invalid/multiple-colon QName, mismatched literal end prefix despite same URI, unclosed/rootless/multiple-root fragment, element xmlns prefix and foreign root fail optional validation. Single true root with legal surrounding XML S, comments and PI succeeds. Non-S outer text, outer GeneralRef/CDATA, Decl and DocType fail. Initial UTF8 BOM is permitted, while misplaced BOM text outside the root is not XML S. Unknown valid inner elements remain valid XML but cannot earn modeled-seat transport proof.
7. References and character law. Illegal literal XML character, invalid UTF8, unknown/dangling entity, malformed numeric/hex reference, numeric surrogate/out-of-range/forbidden control fail. Predefined five references and legal numeric references succeed. Escaped less-than in an attribute is legal, literal less-than is not. Reference-resolved namespace URI is used for expanded attributes without double decoding. Literal CharData ]]> fails, but ]]&gt; succeeds and is data, not new markup. Check references in text and attributes independently.
8. Token continuity. A watched prefix split across Text/GeneralRef, including scopeOnl&#121;:Token, remains meaningful. Same for adjacent Text/CDATA content. A qname-looking opaque value/comment/PI and a bare watched NCName token remain conservative. NCName-token boundaries use actual Unicode NameChar, not byte/ASCII-only matching. rId1 is not token r at a relationship-ID modeled seat. Do not join tokens across separate attributes/elements/comment/PI boundaries.
9. Comments and PI. Valid comment/PI literal ampersand is legal lexical input. Double hyphen, terminal comment hyphen, unterminated comment/PI fail. PI target xml in any ASCII case fails. XML Names with valid colon placements, including a::b, :p and p:9, pass PI Name validation even though they are not QNames. Invalid first/continuation characters fail. An uncertain optional reference-lookalike view in comment/PI keeps candidates significant without treating literal ampersands as XML entity errors. Existing old Anchor substring cases remain exact.
10. Empty and invalid-state laws. Empty original new vectors do not run the shared walk. Missing raw or duplicate new vector retains exact classifier None behavior, including order. Paired both-empty retains its prior shortcut. Invalid nonempty context yields false at the already-selected unproved-dependency boundary, with old earlier source/relationship/projection error first and no commit. Changed shared meaningful URI is rejected even if supplied envelope contains the changed URI. No complete model, Source or currentness proof is obtained from these facts.
11. Old caller union. Preserve all five raw-erasure sites across drawing_signature, textbox_identity_analysis and projected_main_textbox_publications_equal. Retain complete source-frame/origin/parent/id/raw-range/slot/model gates and nested full-model negatives. The shared walk is called by the classifier and paired predicate only. No complete model Eq/debug/frozen-currentness consumer is migrated to it.
12. Cost/current source. Verify actual UTF8/literal pass and one reached Reader walk, actual namespace frame/undo, expanded set, normalized values/token buffer/result vectors and their failed prefixes. Empty/duplicate/missing shortcuts and old Anchor extra analysis stay separately measured. No synthetic XML, extra typed read/writer, new source/account, numeric allowance, map or observer is introduced. Actual F405 parent/work reconciliation and final resource/full/Word/hash49/SemVer/public-surface gates remain due.

Known wrong implementations rejected: context-free strict validator before the walk, fabricated seeded overload, wrapper serialization, watched URI used as namespace availability, first-declaration-only resolution, empty-frame scope leak, prefix-spelling schema inference, raw-prefix-only duplicate check, accepting illegal charrefs, losing tokens at GeneralRef, using QName grammar for all PI targets, counting a legal comment ampersand as invalid XML, and returning partial facts before EOF.


### Exact composed callable and consumer inventory

The copied state label identifies the source proposal epoch. This adoption header controls its current contract approval.

```json
{
  "state": "UNREVIEWED revision3 Q1863 supplement composed with immutable direction1/revision2",
  "new_public_fields": [
    "CT_Inline::raw_namespace_bindings: Vec<(String,String)>",
    "CT_Anchor::raw_namespace_bindings: Vec<(String,String)>"
  ],
  "new_public_types": [],
  "new_public_methods": [],
  "private_signatures": [
    "raw_with_captured_context(raw: Vec<u8>, bindings: &[(String,String)], fact: Option<&RawMcCapture>, map: Option<Arc<WordSourceMap>>, uses: (Vec<(String,String)>,Vec<(String,String)>), retained_parent: Option<&[(String,String)]>) -> Result<(Vec<u8>,Option<Arc<WordSourceMap>>,Vec<(String,String)>)>",
    "CT_Inline::to_xml_in<W: Write>(&self, writer: &mut Writer<W>, emission: Option<&FieldXmlEmission>, destination: &[(&str,&str)]) -> Result<()>",
    "CT_Anchor::to_xml_in<W: Write>(&self, writer: &mut Writer<W>, emission: Option<&FieldXmlEmission>, destination: &[(&str,&str)]) -> Result<()>",
    "CT_Drawing::write_xml_role_in<W: Write>(&self, writer: &mut Writer<W>, role: XmlWriteRole, source_context: Option<&[(&str,&str)]>, emission: Option<&FieldXmlEmission>, destination: &[(&str,&str)]) -> Result<()>",
    "write_drawing_raw<W: Write>(writer: &mut Writer<W>, raw: &[u8], bindings: &[(String,String)], destination: &[(&str,&str)], emission: Option<&FieldXmlEmission>) -> Result<()>",
    "visit_raw_root_binding_pieces(raw: &[u8], bindings: &[(String,String)], source_values: bool, emit: impl FnMut(RetainedRootPiece) -> Result<()>) -> Result<()>",
    "fn drawing_namespace_analysis_context(raw: Option<&[u8]>, bindings: &[(String,String)], anchored: bool) -> Option<Vec<(String,String)>>",
    "fn projected_drawing_namespace_context_matches(projected_raw: Option<&[u8]>, projected_bindings: &[(String,String)], authored_bindings: &[(String,String)], context: &[(String,String)], anchored: bool) -> bool",
    "fn drawing_namespace_analysis_walk(raw: &[u8], bindings: &[(String,String)], envelope: &[(String,String)], watched: &[(String,String)], anchored: bool) -> Option<DrawingNamespaceAnalysis>"
  ],
  "reader_callers": [
    "Drawing Inline existing G2562 Some(actual ancestors)",
    "Drawing Anchor existing G2655 Some(actual ancestors)",
    "two existing direct helper tests None preserve old branch"
  ],
  "writer_callers": [
    "public Inline/Anchor to_xml explicit empty destination",
    "public Drawing to_xml explicit empty destination",
    "CT_R Drawing content actual emitted run/root/ancestor destination",
    "Drawing private Inline/Anchor writers actual wrapper-overlay destination"
  ],
  "actual_native_consumers": [
    "MainPartBlocks::serialize_in -> frame.body_item_xml",
    "source_model_body_item/from_read same frame and genuine Source semantics",
    "main_part_with_body_spans -> full part/root writer",
    "standalone_body_item_xml full genuine wrapper",
    "source child read/probe/normalization document.body_item_xml"
  ],
  "generic_justification": "Private piece callback has two actual substantive consumers when implemented: existing owned Vec/map output and the new synchronous writer output. No generic policy or new trait.",
  "comparison_unchanged_signatures": [
    "fn drawing_signature(drawing: &rdocx_oxml::drawing::CT_Drawing) -> rdocx_oxml::drawing::CT_Drawing",
    "fn reconcile_projected_drawing(projected: &mut rdocx_oxml::drawing::CT_Drawing, authored: &rdocx_oxml::drawing::CT_Drawing, context: &[(String,String)], location: &str) -> Result<()>",
    "fn textbox_identity_analysis(paragraph: &CT_P) -> Option<CT_P>",
    "fn projected_main_textbox_publications_equal(runs: [&CT_R;2], origins: Option<[(&CT_P,&CT_R);2]>, candidate: Option<[(usize,usize);2]>, sources: [Option<&RunSource>;2], publications: [&str;2], parent: &NamespaceBindings, metadata: &Metadata<'_>) -> bool"
  ],
  "new_private_classifier_invocations": [
    {
      "enclosing": "drawing_signature",
      "line": 3478,
      "container": "Inline before old raw clearing",
      "anchored": false
    },
    {
      "enclosing": "drawing_signature",
      "line": 3590,
      "container": "Anchor before old raw clearing, retain older projection algorithm",
      "anchored": true
    },
    {
      "enclosing": "textbox_identity_analysis",
      "line": 17347,
      "container": "outer Anchor copy",
      "anchored": true
    },
    {
      "enclosing": "textbox_identity_analysis",
      "line": 17357,
      "container": "nested Inline copy",
      "anchored": false
    },
    {
      "enclosing": "projected_main_textbox_publications_equal",
      "line": 17971,
      "container": "outer Anchor in existing two-side loop only",
      "anchored": true
    }
  ],
  "paired_predicate_invocations": [
    {
      "enclosing": "reconcile_projected_drawing",
      "container": "corresponding Inline pair",
      "anchored": false
    },
    {
      "enclosing": "reconcile_projected_drawing",
      "container": "corresponding Anchor pair",
      "anchored": true
    }
  ],
  "source_scope_addition": "existing crates/rdocx/src/comparison.rs product and existing test module only",
  "public_types_methods_or_extra_fields_added_by_revision2": false,
  "new_private_result": {
    "name": "DrawingNamespaceAnalysis",
    "fields": [
      "transport_only: Vec<String>",
      "external_uses: Vec<(String,String)>"
    ],
    "role": "call-local optional analysis facts only, no Source/model/currentness/account/input authority",
    "two_actual_consumers": [
      "drawing_namespace_analysis_context",
      "projected_drawing_namespace_context_matches"
    ]
  },
  "actual_existing_public_primitives": [
    {
      "path": "crates/oxml-core/src/xml.rs",
      "line": 339,
      "signature": "pub fn validate_xml_qname(name: &[u8]) -> std::result::Result<Option<&[u8]>, XmlLexicalError>"
    },
    {
      "path": "crates/oxml-core/src/xml.rs",
      "line": 394,
      "signature": "pub fn is_xml_1_0_character(character: char) -> bool"
    }
  ],
  "walk_calls": [
    {
      "caller": "drawing_namespace_analysis_context",
      "exact": "drawing_namespace_analysis_walk(raw, bindings, &[], &[], anchored)",
      "failure": "None retains entire original vector and order"
    },
    {
      "caller": "projected_drawing_namespace_context_matches",
      "exact": "drawing_namespace_analysis_walk(projected_raw, projected_bindings, context, authored_bindings, anchored)",
      "failure": "None yields false at existing selected unproved dependency boundary"
    }
  ],
  "not_callable_from_Native": [
    "core private validate_element/validate_namespace_declaration/validate_reference/validate_xml_name",
    "lower text pub(crate) root_attribute_value_prefixes"
  ],
  "selected_contextfree_validator_calls_in_new_walk_or_consumers": 0,
  "older_anchor_projection_closed_image_validator": "unchanged exact old algorithm, not applied to deferred raw"
}
```


## Adopted Q1864 shared exact raw-root output plan

INT adopts the complete private topology below after different bounded contract passb8787a635d788e974d5df54319f87edf43dbf9dd200b745c94b37fc042c12c7a reports zero defects, zero smells and zero nitpicks. Root read the complete proposal, actual producer/lifetime source evidence and report. All four members and ten direct pins authenticate. The complete318622-byte d7d4c844 contract remains the prefix. Only the earlier raw-argument visitor signature is superseded, with no public surface, namespace, account, input, map or error-policy change.

Read the existing root once into the actual borrowed event/span/binding descriptor and exact checked output length. Both substantive consumers reserve complete actual output once before allocation/emission and use the same piece algorithm. The slice event owns its real Cow and may move into the plan, with no escaped event-local borrow. EOF is its exact old separate branch: reserve raw length, perform the existing actual fact clone, then copy raw and retain the incoming map. Opening success still completes actual output and map before MC replace_opening. The no-required-binding lexical bypass remains exact. No second Reader, full intermediate XML output, synthetic debit, new account or metadata-funded input is selected.

The existing Source14 writer may implement this reviewed private topology after acknowledging this canonical revision. All unchanged full Q1858/Q1862/Q1863/F374 obligations and actual future F405 composition remain. This is no compiler/runtime, LOCAL/provider or final acceptance claim.

### Complete bounded private plan selection

# Q1864 one actual raw-root plan and two consumers

NORMAL bounded private-contract supplement for Root/different assessment. The full adopted Q1858/Q1862/Q1863 contract remains. No public field/API, account, namespace rule, Source policy, fixture or expected behavior changes here. Root registers Q1864 centrally. This author changes no canonical tracker/plan/status and does not implement the affected publisher until different assessment and Root adoption. Independent Source14 fields/read handback remain separately authorized.

## Actual private join

The original raw-argument visit_raw_root_binding_pieces signature returns Result<()> while the actual existing owned-Vec publisher must reserve its complete exact canonicalized output BEFORE Vec growth and the new synchronous writer must reserve that same output once before emission. Calling the raw visitor once to count and again to write would run another Root Reader. Collecting arbitrary callback borrows from an event-local header is not a valid lifetime mechanism. Neither is selected.

Actual old text.rs33593-33722 creates one Reader<&[u8]>, keeps trim_text(false), stops at its first Start/Empty or EOF, computes the exact checked size including canonical opening/delimiters, then reserves once, allocates/writes output, builds the real map and transforms the actual MC opening receipt. These operations and old priority are authoritative. Existing RetainedRootPiece at32746 already represents Transport/Generated/Escaped. Actual FieldXmlEmission::write_xml_pieces at6603 and prepaid_xml_transport at6856 supply existing complete-reservation/synchronous-chunk semantics, not a new account.

## Selected prospective private signatures

Replace only the earlier raw-argument visitor topology with this concrete private plan in EXISTING lower text.rs:

```rust
struct RawRootBindingPlan<'raw, 'bindings> {
    raw: &'raw [u8],
    bindings: &'bindings [(String, String)],
    source_values: bool,
    opening: Option<(usize, usize, BytesStart<'raw>, bool)>,
    output_len: usize,
}

impl<'raw, 'bindings> RawRootBindingPlan<'raw, 'bindings> {
    fn read(
        raw: &'raw [u8],
        bindings: &'bindings [(String, String)],
        source_values: bool,
    ) -> Result<Self>;
}

fn visit_raw_root_binding_pieces(
    plan: &RawRootBindingPlan<'_, '_>,
    emit: impl FnMut(RetainedRootPiece<'_>) -> Result<()>,
) -> Result<()>;
```

opening is actual old start/end positions, the ACTUAL returned Start payload and the actual Empty flag. Some is exactly the old first Start/Empty branch. None is exactly old EOF without such an event. No fabricated sentinel/header, second parse, serialized XML image, returned source fact or heap framework is created. output_len is exact executed emission planning data, never a budget or input allowance. Lifetimes express two real external borrows, not a generic policy. Two substantive actual consumers justify this private construct: the existing owned Vec/map/MC-output producer and the new synchronous drawing writer. The piece callback likewise has those two actual consumers.

### Actual header lifetime

Pinned QuickXML0.41 slice_reader.rs24 implements Reader<&'a [u8]>, and its public read_event at75 returns Result<Event<'a>> through read_event_impl(()). BytesStart<'a> at events/mod.rs93 owns its actual Cow<'a,[u8]> plus name length and decoder. Its reader constructor wrap at105 installs Cow::Borrowed from that real slice. Move the ACTUAL returned BytesStart into opening. Do not borrow element.as_ref() into a plan after dropping element, invent an independent header lifetime, convert it to a new owned XML Vec or assume a buffered read_event_into temporary can escape. The Reader can drop after that event because the event's documented lifetime is the original raw slice, not the Reader borrow. If its actual Cow is owned, moving the event still correctly owns that actual payload, without a new clone. The implementation need not extract Cow or assert that all events are borrowed.

Bindings stay borrowed only through the immediate synchronous producer. Caller borrows plan during piece iteration, so Generated/Escaped pieces of metadata or event payload cannot escape. Existing output and map borrow scopes end before plan/context is dropped. Nothing is stored in a model, registry, TLS or Source from this private plan.

## One parser and one piece algorithm

RawRootBindingPlan::read moves the existing Reader loop and checked arithmetic into ONE substantive body, preserving read_event/first-event/EOF and all old namespace QName/output/escape overflow errors exactly. No additional full validator or scan is introduced. It computes the same start+payload+delimiter+suffix length and the same per-binding key/value lengths under the existing source_values lexical-versus-semantic escape policy. It performs no output reservation, allocation, callback or emission itself. Existing Reader/event allocation behavior remains actual library behavior, not claimed allocation-free.

The visitor contains the ONE substantive piece ordering over that completed plan. At Some: actual copied prefix, existing canonical '<'/header payload, actual selected namespace declaration syntax and escaped values, actual old Start/Empty delimiter, then original suffix. At None: one Transport(plan.raw). No parser, copying XML Vec, map factory, reservation or completion occurs inside the visitor. The two consumers use the same pieces, not duplicated header recipes.

Preserve exact old source-map role selection. When the actual old lexical-opening test succeeds, opening/raw payload and old delimiter/suffix retain their exact copied ranges, while inserted declarations are Generated. When old opening canonicalization changes lexical layout, the same old canonicalized opening remains Generated and the actual untouched suffix retains its genuine source range. Equality here is the existing actual opening/copy-range test on the SAME consumed raw, not a new external origin proof. The visitor can label copied versus generated opening pieces accordingly. No map is created from bindings or an output-equality comparison.

## Existing owned Vec/map/MC consumer

Keep raw_with_root_bindings_and_map_in's public-to-module-private signature unchanged. Its order is:

1. Read one plan. A real Reader/arithmetic/escape error returns before output reservation, as today.
2. Reserve plan.output_len ONCE through its actual emission when present, before Vec capacity/growth. No constant invoice or fictional historical allocation is charged.
3. Allocate the existing one final Vec with that exact planned length, then consume the visitor pieces with the old semantic escaping. This remains the actual output buffer, not an extra intermediate image.
4. Only after real output succeeds, preserve the actual existing incoming-map construction and error order. It uses actual stored opening spans and the exact old lexical/canonical condition. Source prefix/header/delimiter/suffix mapping and Generated insertion remain identical. None input map remains None. Do not attach a new whole Vec as an incoming raw source or use metadata as an origin.
5. At Some, call the actual fact.replace_opening with old start/end and checked new opening end/output length after successful emission/map completion. At None, keep the exact old fact.clone fallback and unchanged source map. Do not manufacture complete-empty MC, normalize retained raw or alter old fact/refusal state.

This preserves old EOF/rootless behavior, old source_values handling, old output/map/MC success/failure ordering and every direct caller. In particular the outer raw_with_external_bindings_and_context_map existing no-required-binding branch still copies raw exactly without new Root planning. Do not canonicalize a lexical no-op merely because this new plan exists.

## New synchronous drawing consumer

The earlier selected write_drawing_raw first performs the existing actual strict external-use discovery over the original stored raw/context, preserving local declarations/shadowing. It derives only the required missing/conflicting destination bindings. Empty raw_namespace_bindings remains the exact old indent+write_all path, with no new scan, validation or reservation introduced by the field. With nonempty context but NO required insertion, preserve the exact original raw bytes without constructing a Root plan or canonicalizing its opening. Its genuine emission-bearing write reserves the actual raw length once using existing prepaid transport. Ordinary no-emission write retains its existing independent domain.

For actual insertion, read ONE RawRootBindingPlan and reserve its exact output_len once through the actual current emission before writing. Consume that SAME plan's pieces directly to the actual writer. Each real synchronous chunk uses the existing prepaid transport, with no second reservation for already-paid chunks. Transport chunks are the actual original raw slices. Namespace syntax and escaped values are generated output. Keep the selected existing real Word/Field transport/map mechanisms where an actual incoming fact exists, never construct a fact from metadata. No intermediate produced XML Vec, no typed reparse, no source acquisition, account reset/finish or extra input occurs.

A real I/O error retains the old permitted emitted prefix and original error. No blanket rollback or retry is promised. A lexical/planning/size/reservation refusal prevents the new output before allocation/emission at its actual old boundary. Model installation remains controlled by the existing higher Native transaction. Caught refusal cannot become successful account/live installation during actual later F405 composition.

## Scope, work and coverage

The plan adds call-local descriptor/event storage, no copied raw or binding strings solely for planning. Its fields, lifetime, actual Cow ownership and two consumer incidence are explicit costs. Exact output allocation/reservation stays where it actually occurs. Existing map/MC allocation/copy work stays charged. No observation-only traversal, new counter/framework, new account or K/allowance is selected. Root's later actual F405 inherited Body composition is still future source work, no private helper is inferred here.

Different bounded assessment must verify actual slice-event lifetime and no escaped temporary, old no-root and no-required-binding lexical no-op behavior, exact first-root canonicalization, Source map/MC transform order, complete reservation before allocation and actual per-chunk prepaid use. Later existing-module controls must preserve old map/EOF/escaping/error oracles and exercise same-parent no-op, real standalone/moved insertion, authored declarations, actual copied/generated chunks and a real later sink error. All original Q1858/Q1862/Q1863/full F374 acceptance remains. This supplement supplies no new runtime, semantic RED/GREEN or closed source defect.
