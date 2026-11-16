# F-X374, Preserve companion ownership in Native document insertion

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X378
**Test gate**: regression

Draft under the explicit INT design-only grant. No approval, source claim, implementation, probe, Cargo, policy execution or completion is recorded. Preparation Base is `47e9b5af94f0f51a2b4dec88bcf95ea051f36cb2`, branch sprint/s96.1. The only existing untracked artifact at admission was the independently owned F375 plan. This author writes only this sole F374 plan and returns ownership after drafting. Reauthenticate current shared source before implementation.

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

Use the existing selected-body fragment importer for these three Native consumers. Do not create another companion copier, parser, graph registry, module, public method, trait, generic or feature flag. Stop selecting the old body-only policy. Keep the ordinary generic and Python full-closure policies and rich merge's distinct external-relationship/refusal policy.

Public signatures remain exactly:

- `Document::insert_document(&mut self, index: usize, other: &Document) -> ()`.
- `Document::append(&mut self, other: &Document) -> ()`.
- `Document::append_with_break(&mut self, other: &Document, break_type: SectionBreak) -> ()`.
- `Document::import_fragment(&mut self, destination: &ContentLocation, fragment: &DocumentFragment, policy: FragmentConflictPolicy) -> Result<()>` remains unchanged.
- Python `Document.insert_document(other, *, at, policy=None) -> None` continues its current binding validation, candidate preparation and publication. No Python append or new CLI/WASM entry point is selected.

### Preserve the two existing style contracts

Native insert already uses for_insert_document's effective-font/default materialization, equivalent style reuse and distinct list instances. Enable its current full importer dependency closure while retaining that policy. Replace the private native_body_only flag/accessor and its skip branches rather than retain a switch that can publish dangling identities. No public constructor's signature or Default behavior changes.

Append has a different established style contract. merge_styles at document.rs:51995 keeps a destination same-ID definition, adds absent source definitions and validates the combined graph. Tests at :92554-92695 require bundle exhaustion and conflicting merged graphs to panic before publication, while insert can rename and succeed. Do not replace append with a call that silently adopts insert's style renaming or effective-default materialization.

Replace that private field with one private enum `FragmentImportCaller { General, NativeInsert, NativeAppend }` in the existing document.rs module. All public constructors select General. Existing private `for_native_insert_document` selects NativeInsert while retaining for_insert_document defaults. New private `for_native_append() -> Self` selects NativeAppend, equivalent related-part reuse and numbering reuse=false, with preserve_source_effective_defaults=false. NativeAppend has the two actual append consumers, NativeInsert has the existing insertion consumer, and General has the existing generic/Python/rich consumers. This names three actual caller states instead of independent booleans whose combinations would have no consumer. Inside the shared importer, choose existing merge_styles instead of remap_fragment_style_collisions only for NativeAppend. Make merge_styles pub(crate) only if that existing field.rs caller needs it. NativeAppend changes style admission/remapping. The two Native caller modes also select the explicit owned-comment admission below. Dependency discovery, supported relationship closure, external-relationship acceptance and resource limits remain the current importer mechanisms. Public policy setters preserve this private caller state but cannot select a Native caller mode. No second importer or duplicated closure loop is allowed.

Direct source run/pPr formatting stays source content. Under legacy append, a same-ID style reference in newly imported companions resolves through the same destination-wins style graph as the appended body. This is the explicit append style policy, not a promise to materialize source-effective companion fonts. Native insert retains its stronger existing body-font contract. Source comment metadata and direct opaque payload are preserved independently of style-definition selection.

### Concrete staged flow

Keep append_document_content's existing private signature `(&mut self, other: &Document) -> Result<()>`, which has two actual consumers. Replace its nonempty raw-body extension with selection and full import. It still performs reserve_merge_bundles, invalidate_layout and merge_styles in their original order before new source/closure work. This preserves old mandatory append bundle/style refusal priority. For an empty source, retain its old numbering merge and return path, including style/numbering side effects on the unpublished candidate. Do not call DocumentFragment::from_range on an empty range.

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
| Normal footnote/endnote referenced from selected body, cell or textbox | Existing fragment_dependency_companions at field.rs:8164 recursively discovers referenced notes/comments. Existing note loop at :6165-6348 copies actual note owner text and references, allocates separate kind-specific collision-free IDs and patches every selected occurrence | Missing note owner, invalid note ID or unresolved owned relationship refuses. No remapping by source physical index or assumed fixed part name |
| Repeated note use, note-to-note and comment-to-note dependencies | Existing seen sets terminate discovery by owned kind/ID, one copy per selected owner and deterministic maps. Note/reference IDs follow the same map through copied companions | No fabricated empty note, no copying every definition merely because its part exists |
| Referenced picture/chart/hyperlink, internal section header/footer, nested relationship descendants or supported binding store | Existing authenticated part/content-type/relationship closure and identity maps, including F318/F319 behavior. Reuse only under existing equivalent-part policy, otherwise deterministic fresh names | No new relationship type, content-control grammar, root-metadata interpretation, custom XML parser or new external relationship policy |
| Optional modern comment companions | The current graph reader owns commentsIds and commentsExtensible entries at comments.rs:4242-4333, but this fragment importer installs only comments/commentsExtended at :1207-1300. Native admission refuses when selected comments require entries in either unsupported companion, before publication, rather than dropping durable identity or metadata. Existing destination entries and unrelated source entries remain untouched | No modern-companion transport or new schema is approved here. Actual optional-present negative and absent positive controls are required |
| Foreign XML and namespace aliases inside supported selected owners | Retain payload and only existing namespace/identity/relationship edits. Verify lexical payload outside explicitly changed attributes and required namespace closure | If current importer cannot preserve selected opaque ownership, refuse before public commit. Do not drop unknown payload or claim all arbitrary OOXML is supported |
| Unselected comments, notes, headers, footers or other stories | Do not add unrelated body text or copy unreferenced story definitions. Existing destination owners remain exact | A source package containing a part is not authority to copy all of it. Unknown unselected part-root payload is not selected content |

### Native comment admission is a deliberate caller distinction

Current shared `validate_fragment_identity_ownership` at field.rs:15964-15997 requires each present comment's three counts to equal[1,1,1]. Calls at :5996 and :6777 therefore reject imported point/pair descendants even though F292's graph reader accepts them. Enabling closure alone does not satisfy A374-3. Keep that strict General policy for generic/Python/rich consumers. Do not claim the unchanged Python route accepts partial imported anchors.

For NativeInsert/NativeAppend only, add one bounded method in existing comments.rs: `pub(crate) fn validate_native_document_fragment_comments(&self, selected_sources: &[(StoryId, Vec<u8>)]) -> Result<()>`. Its self is the prepared unpublished source fragment. Its actual callers are the two Native modes in the existing shared importer. Use the existing `CommentAnchorRead::from_prepared` / owned graph and `project` machinery, not a second parser or numeric-ID closure. Call it after discovering the complete planned related-part closure and before public commit. The explicit union contains the selected source body and each actually selected note/comment owner from fragment_dependency_companions, plus any actually copied header/footer owner from the existing internal section relationship closure. Entries retain source StoryId, not a destination numeric ordinal or an unqualified XML-only key. This inventory does not authorize copying another story to make validation succeed. Seed selected IDs from actual qualified atoms, take their complete descendant definition closure, require any needed parent to be within that closure, and prove its source graph using the current reader. Root ranges retain their accepted complete ownership. Reject selected comments with commentsIds/commentsExtensible metadata or untransportable selected part-root opaque payload using the existing owned-entry inventory, with `Error::Other("native document fragment selected comment companion is unsupported: {relationship}")` naming the actual relationship. Namespace declarations and unrelated unselected entries alone are not that refusal. Do not fabricate remapped durable IDs or silently omit entries. Descendants retain exactly the existing four accepted cardinalities and metadata. A markerless descendant contributes definitions only, never invented atoms.

Also compare the complete physical qualified marker inventory of each selected thread against selected body plus the actual copied companion union. Every physical selected-thread atom must travel. A reply anchored in an unrelated unselected header cannot silently become markerless: refuse, unless that header is already a supported selected section dependency and its exact atoms join the existing copied closure. A selected descendant whose required parent lies outside the selection likewise refuses. A source graph accepted for F292 movement can therefore be unsupported for Native transport when its selected modern metadata cannot be preserved by this importer. This limitation is explicit, operation-specific and an atomic refusal, not a narrowing of F292 reading/movement. Count/ID equality alone does not prove physical owner or projection. No newly accepted malformed, duplicate, reversed, cyclic, cross-owner or unprojectable source is selected.

Keep bookmark validation and malformed physical-count rejection at their existing positions. The existing private identity validator takes `allow_imported_comment_atoms: bool`, false at both General call sites. Native modes use true only to admit the finite present-count set[0,0,1],[1,1,0],[1,1,1], with markerless descendants having no event row. Every other count still refuses at the original point, so a duplicate or lone start does not get deferred behind later dependency errors. This finite count admission is not a graph or ownership proof. The separate mandatory Native graph check above must actually succeed on the complete planned source union before public commit, including the note copies checked at :6777. The caller mode alone never supplies that success. Existing strict bookmark stack/duplicate checks remain exact. Subsequent namespace/identity/relationship remaps and final source reopen stay unchanged, followed by owned graph/reference postconditions on the actual remapped selection before the outer public commit. A failed proof cannot fall back to raw append.

This specializes admission for the three newly repaired Native consumers to preserve the graph states they are now required to transport. It does not widen generic/Python/rich acceptance or invent a graph shape. Full-shape inputs must agree across those consumers, while partial imported inputs explicitly distinguish Native preservation from General atomic refusal. Required selected metadata and opaque inner payload must survive both selection and remap. If a required selected state cannot be preserved at the actual existing seam, stop for a same-owner contract revision rather than substitute a passing shape.

The selection is body content with its transitive dependencies, not an entire source package merge. Enabling supported source-media dependencies for Native insertion is an intentional correction to the old HLD body-only limitation. Legacy shared-media control must still pass. For nonempty append, dependency-pruned numbering may omit unused source definitions that old raw append incidentally copied. Required visible list values, distinct inserted instances and existing destination definitions must remain unchanged. This declared difference needs an explicit unused-numbering discriminator and reviewed output statement. It does not authorize a hash49 baseline update.

## Consumer map

| Rule | Existing entry points | Provider and caller policy | Compared stages |
|---|---|---|---|
| Native insertion | document.rs:51852 insert_document | Existing full importer, effective body defaults, source-first preflight, clamped index | Source capture, target boundary, closure, reopen, one public commit |
| Native append | :51802 append, :51926 append_document_content | Legacy append bundle/style preflight, private style mode, selected closure, distinct numbering | Existing preflight, source capture, closure, body-end insertion, public commit |
| Native break append | :51811 append_with_break, same helper | Same append policy, break belongs to outer candidate | Break plus closure succeeds together or neither publishes |
| Generic fragment | :40776 import_fragment | Existing public reuse/rename/default policies, General strict comment-count admission | Same closure, source edit, save/reopen and exact unrelated owners |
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

Formal dependency is now F-X378, registered under Q-S961-INT-116 after independent pass1 and separate current-source applicability analysis. Its approved provider contract and actual completed checkpoint must precede implementation. This draft still requires a normal revision to reconcile the selected-owner discovery/remap flow with that provider. F316/F318/F319 are completed in current run state and BACKLOG. Their integrated helper behavior is a required source premise, not a new pending provider edge. F292 is reviewed/in-progress with its source integrated. F374 consumes its accepted imported graph contract, not a completion claim or new permission to narrow marker shapes. F287 remains independent comparison custody. F375/F376 are separate PR448 table owners. No worker may change these shared importer/source files concurrently with F374 implementation. Reconcile active consumers against the actual claimed Base and acknowledge this approved contract in progress before editing.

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
| A374-3 | Imported descendant markerless/point/pair/full states, aliases/foreign decoy/reference formatting, direct cell and textbox owners | Preserve accepted shapes and physical atoms without re-authoring, transitive graph intact | Native three-consumer aggregate and current F292 graph discriminator | F292 native rider remains separate |
| A374-4 | Missing note/comment/relationship, invalid selected graph, selected unsupported modern metadata, malformed or unpreservable selected payload, late allocation failure | Named real first refusal at existing expect boundary, source/destination bytes and state unchanged, no break leaks | Actual catch_unwind on public operations plus private state snapshots, real missing-owner fixtures | No acceptance from serialization alone |
| A374-5 | Plain body, style/default conflict, linked graph conflict, list instances, empty source and usize::MAX insert, all break variants | Existing operation-specific style/refusal/index/empty contracts retained. Declared unused-numbering pruning is explicit | Existing append/style/numbering tests plus bounded new matrix | Hash49 remains exact |
| A374-6 | Selected note image/related graph, comment-to-note, repeated reference, copied internal section owner and unrelated source stories | Complete existing selected transitive closure, no unrelated story text/definition import, source-final sectPr excluded | Native aggregate and existing fragment note/companion binding regression controls | Final OPC/schema/Word checks |
| A374-7 | Same source to Native insert, default Python insertion and generic for_insert_document, rich merge supported internal control and external-refusal control | Same selected full-shape semantic graph where policy agrees. Partial shapes remain General refusals. Explicit append style and rich external-policy differences. Binding failure keeps held objects usable and success stales as currently promised | Existing Python test_core carrier and existing Native rich/fragment regression carriers | Installed supported Python versions/typing union |
| A374-8 | Real prior failure controls and targeted wrong implementations | Old body-only/raw append, skipped transitive copy/remap, relaxed legacy style refusal and premature public commit are detected | Actual scoped RED/GREEN and bounded sensitivity mutations in isolated owned source, exact restoration | Independent0D0S0N, final resource/performance/CI/SemVer union |

## Test matrix

| Case | Bounded combination | Observable discriminator |
|---|---|---|
| C1 | All3 Native calls x root/reply+footnote reporter, empty host, then save/reopen | Six physical markers resolve and note text is owned. Old three paths fail the actual graph predicate |
| C2 | All3 x one comment/no replies and footnote+endnote with colliding IDs in populated host | Not merely a threading repair, kind-specific note maps and old destination definitions remain exact |
| C3 | All3 x markerless/point/pair/full descendant graph in cell or textbox, nested reply foreign payload | No donor blanket partial-anchor refusal, sibling numeric reorder or copied opaque reference loss |
| C4 | All3 x selected comment->note->note, duplicate reference, note image and bookmark REF target | Closure terminates, selected owner copied once, transitive identities and relationship scopes correct |
| C5 | All3 x missing selected owner or selected commentsIds/commentsExtensible after at least one successful candidate allocation, with source/destination snapshots | Real late refusal proves atomicity, not only a mock early Err or content-count comparison |
| C6 | Append variants old exhausted bundle or combined style graph conflict together with bad companion | Old mandatory first error still wins and break is absent on refusal |
| C7 | Insert source failure versus destination failure, zero source, clamp/max usize, source-final sectPr and each break | Exact existing ordering, terminal section exclusion and empty distinctions |
| C8 | Append same-ID different ordinary style values, absent style, source defaults, two list insertions and unused numbering | Destination-wins legacy style remains, lists distinct and declared closure pruning visible |
| C9 | Internal selected header/footer and notes/comments bookmark scopes, unrelated source story with sentinel | Existing F318/F319 remap is reused, no unrelated text appears in body or copied definition set |
| C10 | Same input Native insert/Python/default generic, held Python objects, rich internal/external control | Agreement only where caller policies agree, no weakening rich external refusal or binding lifecycle |

Use existing document.rs cfg(test), regression_test.rs entrypoint and Python test_core.py. Do not add a tests directory binary, new test module or public debug hook. New aggregate names proposed: `native_document_import_preserves_selected_companion_ownership`, `native_document_import_refusals_preserve_existing_priority_and_state`, and `test_native_compatible_insert_document_companion_graph`. A Python test proves its own public insert route, not Native append exposure. Its partial-shape negative controls must retain the General strict refusal, rather than presume all caller modes agree. The existing F316/F318/F319 named tests are selected by actual current source/list membership before a bounded affected run, rather than inferred from old counts. No product call or fixture build has run in this design.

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
- docs/hld/14-development-backlog.md: F374 current intent/disposition at completion without rewriting historical failures.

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
- [ ] Reauthenticate actual Base, providers and all active source owners, claim normally and acknowledge this contract in progress.
- [ ] Freeze real predecessor fixtures, three Native consumers, old mandatory priority and actual outcome bindings.
- [ ] Enable existing full closure and retain bounded private NativeAppend style mode and empty behavior.
- [ ] Preserve accepted graphs, selected ownership, unknown payload, existing styles/numbering and atomic publication.
- [ ] Execute bounded affected/sensitivity groups, retain failures and exact source restoration.
- [ ] Update every HLD impact file, complete scoped gates and independent0D0S0N review, then prepare for INT.
- [ ] Keep all final/native/resource/provider acceptance pending until actually earned.

## Open questions

| ID | Affected criteria | Recommendation | Status/source |
|---|---|---|---|
| Q-S961-INT-110 | A374-1 through A374-8 | Adopt existing supported selected-body transitive importer closure for all3 Native methods, unchanged infallible signatures and staged expects. Preserve legacy append style/first-refusal semantics through its private mode, existing insert effective defaults, and explicit empty behavior. Do not copy unrelated stories or widen accepted graph/schema shapes | Registration prospectively adopts INT recommendation under the standing user ruling. This concrete design remains draft pending independent closure and INT approval, with no Source or execution grant |

Contract closure is concrete at draft level. The deliberate Native closure expansion, owned-graph admission specialization and nonempty append unused-numbering pruning are disclosed above. Selected modern comment companions remain a named Native transport refusal because no existing full importer transport supports them. Public numeric units, Python conversions, new OOXML placement grammars and new APIs are inapplicable. Source-supported graph, selection, policy, error, publication, existing helper/provider and final evidence distinctions are specified. Actual compatibility, mutations and native/schema evidence remain unperformed, not inferred from this plan.


## Contract1 provider reconciliation pending

Root adopts independent D1 under Q-S961-INT-116. F378 owns the existing shared selected-story discovery/reference-map repair across Generic/Python/rich consumers, with current full-shape admission and unchanged partial-count refusal. F374 depends on that provider. The original draft's unchanged-remap wording above is not approved and must be revised after the provider contract is concrete. No implementation or approval follows this bounded dependency registration. Native-only graph admission and legacy append policy remain this story.
