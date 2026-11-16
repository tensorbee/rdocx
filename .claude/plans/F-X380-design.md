# F-X380, Keep selected fragment story styles and numbering owned

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression

Draft under `/run-sprint` and Q-S961-INT-118. Only this sole plan is authored.
Root adopts the concrete F378 provider edge and will reconcile its registration
and provider contract before approval. No Source, runtime, status, completion,
policy, target, cleanup or execution follows this design. Independent contract
review and approval remain required.

## Problem

The shared fragment importer promises selected header/footer style and list
closure but discovers dependencies from main and note/comment XML only.
`crates/rdocx/src/field.rs:7138-7241` can discard definitions used exclusively
by a selected header or footer. Style remapping at :7399-7581 patches main,
notes and comments, while copied-story patching at :6817-6838 does not apply
style maps. Numbering remapping at :6980 likewise omits copied stories.

The bounded witness is an internal section paragraph selecting a header or
footer whose pStyle H or numId7 is unused by main/notes/comments. With a missing
or conflicting destination definition, the transported physical reference
does not receive its own dependency/map. These are current source facts, not
an executed public admission or semantic RED. The frozen intake is
`.claude/scratch/S96.1-restart-20261116-1/F380-INTAKE-SOURCE-FACTS.json`,
SHA-256 `a625c431d0b6b018b585e712a23d9b93060e514d3cf78199c621f9b72a6f8dc7`.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X380/Q-S961-INT-118, complete explicit selected-owner dependency and final-map repair.
- `docs/hld/04-opc-and-packaging.md:2198-2224`, especially :2213-2215, reachable selected-header styles/numbering and deterministic collision maps.
- `docs/hld/10-bindings-spec.md:1840-1849` and :5203, General/Python selected closure, conflicts and atomic publication.
- `docs/hld/03-architecture.md`, checked selected fragment physical ownership and shared importer near3295.
- `docs/hld/12-testing-strategy.md`, Word operation parity, saved graph versus rendered evidence, Source/build/artifact provenance.
- `.claude/plans/F-X316-design.md:233`, A3/A4 repeated rich records retain their own fragment semantics.
- `.claude/plans/F-X378-design.md`, finite selected-owner roster, real Source identity, old first-error prefix and independent LOCAL provider checkpoint.

## Approach

Extend existing field.rs dependency and remap helpers and the necessary existing
private document.rs seams. No new public method, shipping module/file, trait,
generic, copier, global rId table, style resolver or source-default materializer.
Preserve the current namespace-qualified Word attribute readers/editors and
existing OPC part copier. Do not broaden raw XML admission, conditional style
rendering, rich external policy or Native body-font contracts.

### Actual selected-owner input

Consume F378's finite selected-owner roster with actual source StoryId, source
part, selected XML and existing Source context, including the internal section
header/footer owners before irreversible dependency pruning. This is a concrete
provider requirement, not an anonymous XML list or destination filename guess.
Only internal relationships selected by included section properties qualify.
An excluded final sectPr must not select its final headers. Honor existing
default/first/even header/footer relationship selection. An unselected package
header, equal bytes, numeric ordinal or same-spelled rId supplies no authority.

Feed selected HEADER/FOOTER usage into the existing pruning seed alongside its
existing main/note/comment seeds at field.rs:7155. Preserve first-definition
style-ID selection at :7143, existing defaults and stable source definition
order. Reuse the current fixed point: explicit pStyle/rStyle/tblStyle, selected
style basedOn/next/link chains, numbering carried by retained styles, selected
num instances and their abstract definitions, and numbering pStyle/rStyle/
styleLink/numStyleLink dependencies. Cycles use the existing finite seen/set
behavior. Do not import all unused definitions to hide a missing seed.

This story adds H/F-only explicit dependencies, including style-induced list
references and list-induced styles. It does not invent implicit default-font
materialization or change the existing policy for absent, malformed or unresolved
definitions. Qualify those current outcomes before implementation and preserve
them unless an explicit same-owner amendment is adopted. F378 owns dependencies
of newly selected NOTE/COMMENT payloads. F381 owns modern comment metadata.

### One actual style and numbering map

Extend `remap_fragment_style_collisions`'s existing private result to retain its
actual completed style replacement map with its existing changed outcome, rather
than recomputing or predicting allocations. Its current public exposure is none.
Use the same map for actual selected H/F XML, existing main/note/comment edits,
style basedOn/next/link, and existing numbering style links. Preserve original
style order, MergeN selection, equivalent-numbering comparison and default-style
policy at field.rs:7416-7485. A reused equivalent definition remains shared.
A conflicting definition is renamed through the existing owned allocator, and
every selected reference follows the same final destination definition.

Keep the actual numId map returned by
`Document::insert_document_fragment_content_staged:51884` and
`remap_merged_numbering:52072`. Apply it once to selected transported H/F numId
references as well as current supported owners. Preserve num instance to abstract
definition and level override relationships, selected style numbering and
numbering-to-style links through the existing helpers. References are integer
identities, not a new conversion or list-counter API. A map such as2->3,3->4 is
simultaneous, never cascading replacement. Namespace aliases participate by
expanded identity. Foreign same-local elements/attributes and opaque unrelated
payload remain exact.

`source_owned_numbering=true` retains the actual checked identity map at
document.rs:52007-52043, including existing changed/missing definition errors.
Do not allocate new numbering for template-owned input, silently fall back to
Generic None, or replace an actual Source result with reconstructed model XML.
Style and numId maps are separate and must not be applied twice through two
owner queues. De-duplicate by actual selected source owner, retaining the
existing repeated-reference and per-record copy policy.

### Final bytes, relationships and reused parts

Retain the selected source owner to destination-part association through final
map publication. Existing `copied_stories` contains only fresh destination
part names at field.rs:6578-6603, so it is not sufficient input or a roster of
reused owners. Include selected owners considered for equivalent reuse.
Compose style/numbering edits with the existing relationship/bookmark/note/
comment transformations on each actual transported owner. Preserve F318 own
bookmark-map precedence and F378 final note/comment policy. Each source part's
own .rels resolves its targets. Same literal rId in body/header/footer can
resolve to different resources and must remain distinct.

The existing equivalent-leaf decision at field.rs:6515 is provisional with
respect to these newly required final semantic edits. Do not patch its existing
destination part. When actual final maps leave the required bytes and owned
meaning unchanged, retain existing reuse. When they require a change, reserve
a fresh part using the existing allocator/copier and publish references to that
new owner. Keep the original candidate allocation/results intact. Any additional
fresh-part allocation is a deterministic appended consequence of this new work,
not a rewind or reassignment of previously reserved old identities.

For that late fresh copy, update the selected source-to-destination part map and
all affected candidate relationship targets through existing relative-target
and checked relationship mechanisms. Recheck the existing opaque embedded-target
refusal against the final mapping before publication. Allocate its required
fresh story identities with the existing allocator before patching that owner,
then join/apply final maps once. Retain actual Results and the original first
failure. A previous existing user of the reused part remains unchanged in bytes,
relationships, identities and live scope. No package-wide target rewrite or
mutation of an old shared owner is allowed.

### Ordered work, Source and atomicity

Preserve the existing mandatory prefix at field.rs:5858 onward: fragment
load/prepare, selected-body dependency/identity checks, styles/numbering,
selected relationships, note/part closure, owned allocations and publication.
F378's provider preserves that prefix and its old allocation ordering. New H/F
dependency work must not replace an already determined old failure or silently
renumber a successful old body/note/comment prefix. Retain original definitions
until all selected usage is known. New fallible discovery prepared early keeps
its Result and is surfaced after prior mandatory Results. Do not move an
effectful Source call earlier merely to defer its error text. A discovered
incompatibility with the old prefix requires bounded same-owner revision before
Source, not an implementation choice to ignore error ordering.

For Some Source, retain the actual read/preparation operation and selected
related source. Use existing field.rs:5661 `apply_fragment_xml_edits` and
TemplateMainSources related-owner mechanisms for real source edits. None uses
the existing byte path, not fabricated Source provenance. Source counters,
roles, limits, ownership, original callback/lock/drop order and first errors
remain binding. No new producer credit, quota, reset, API or hidden replay.

Keep the outer candidate/reopen/single commit at document.rs:40776-40826 and
Python publication at Py document.rs:14491-14520. Failure leaves source,
destination package/model/identifiers and all pre-call live owners unchanged.
Rich independent outputs remain unpublished until the actual operation succeeds.
Template first-copy and zero-copy behavior remains its current caller policy.

## Consumer map and public contracts

| Consumer | Actual entry/policy | Local evidence |
|---|---|---|
| General fragment | Document::import_fragment(&mut self, &ContentLocation, &DocumentFragment, FragmentConflictPolicy) -> Result<()>, document.rs:40776, field.rs:5615/5843, existing external allowance | G rows, both existing conflict policies |
| Python insertion | Document.insert_document(other, *, at, policy=None) -> None, Py document.rs:14491, General candidate. bool at TypeError, usize extraction/location errors, empty-source no-op unchanged | Installed same-input test, returned None and held/fresh state |
| Rich independent | Document::mail_merge_rich(&MailMergeData, Option<&mut dyn FnMut(&MailMergeFormatContext, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>, field.rs:5190/5595, external=false | R-SEPARATE |
| Rich sections/regions | mail_merge_sections_rich with same arguments -> Result<Document>, field.rs:5236. Existing MailMergeRecord.regions and MailMergeValue::Fragment(Vec<u8>) | R-SECTIONS/R-REGIONS, each occurrence |
| Template Source | document.rs:54050/54121, actual TemplateFragmentSelection::Source and Some evaluation/input, source_owned_numbering=true | S-SOME plus public repeat rows |
| Template bytes | Same method :54152, actual Bytes selection and None input | S-NONE, not Generic None substituted for template |
| Native insert/append | Existing body-only mode unchanged here. F374 separately owns enabling selected Native transport | Existing controls, no inferred Native closure completion |

DocumentFragment::from_range(&Document, &ContentLocation, &ContentLocation,
bool) -> Result<Self> and public legacy/grammar1/formatter render signatures stay
unchanged. No optional argument/default, numeric rounding, typed export or
error class changes. Effective list/style facts, physical references, raw saved
XML and application rendering are distinct observations.

## Dependency readiness and pins

F378 is a real provider edge selected for its physical selected-owner roster
before pruning. Root adopts it under Q118 and must reconcile HLD/trackers and
F378's sole provider contract before approval. F378 remains draft/pending.
Its genuine LOCAL G/N/S rows must explicitly qualify the physical StoryId/part,
selected H/F XML and actual Some/None owning source facts consumed here.
Name-only fields, reviewed status, anonymous XML, guessed destination ownership
or a missing roster before pruning cannot unblock F380.

Before claim, require the approved F378 LOCAL gate actually passed, applicable
scoped/HLD evidence and clean independent microscope, normal integration and an
actual completed provider ancestor on this consumer Base under WORKFLOW.
Do not create a reverse dependency or treat the final Word gate as performed.
Current F318/F319 implementations are premises, not new formal providers.
F348 overlap requires exclusive Source/integration scheduling, not another API
edge. Never access its tree/target. F381 remains separate.

Preparation identities, reauthenticate actual integrated Base before Source:

| Input | SHA-256 |
|---|---|
| F378 sole draft | 8a269c1e5599b3876d5a329ea04df029a52dd41f75016af39b36f854b69365d1 |
| field.rs | a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3 |
| document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| comments.rs | 793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf |
| Python document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |

## Acceptance criteria

| ID | Input/setup | Expected observation | Evidence |
|---|---|---|---|
| A1 | Selected header and footer each exclusively use pStyle/rStyle/tblStyle and numId absent elsewhere | Exact selected definitions/transitive chains retained and every physical reference resolves to its own mapped definition | G rows, Base admitted semantic RED and fixed saved/reopen GREEN |
| A2 | Absent/equivalent/conflicting destination definitions, reuse_equivalent/rename_all | Existing deterministic definition/default policy, old allocation prefix and simultaneous maps. Unused definitions not copied | C rows, exact map/definition sets |
| A3 | basedOn/next/link, style-induced numId, list styleLink/numStyleLink and level pStyle, two overlapping numeric mappings | Complete existing fixed point, exact abstract/instance/override graph, no cascading map | C-CHAIN/C-NONCASCADE, actual effective properties/list definitions |
| A4 | Equivalent selected part with no final edits and same bytes requiring semantic remap | Safe reuse versus fresh copy, old users/relationships/bytes and unrelated owners unchanged | U rows, complete graph snapshots |
| A5 | Rich independent/sections/nested regions, repeated and shared selected stories | Each record/occurrence resolves to its own source definitions and correct part-local targets | R rows, all output/callback/count vectors |
| A6 | Actual template Some/None, legacy0/1/2copies, grammar1 and formatter | Source-owned identity checks and real operation context, first-copy/no-op policy unchanged, no extra callback/credit | S/T rows, actual source observations and existing controls |
| A7 | Aliases/foreign lookalikes, missing/opaque/external and competing old errors, late allocation failure | Qualified edits only, exact current refusals/first cause and complete atomicity. No setup failure relabelled semantic RED | X/E rows, Base/fixed actual classes/messages and state |
| A8 | Actual installed Python selected H/F-only source, same input as General | Correct parts/maps/returned None, held/fresh existing policy and atomic refusal | Existing test_core.py new function named below |

## Test matrix

Use one proposed Native aggregate in existing document.rs cfg(test), exact
selector `document::tests::f380_selected_story_style_numbering_closure`.
It contains exactly these24named rows. Freeze bytes, expected maps/semantics,
actual calls and positive membership before Source repair, not after outcomes.

| Labels | Bounded setup and deciding observation |
|---|---|
| G-H, G-F | Header-only and footer-only explicit p/r/table styles plus numId7, ordinary section main with no note/comments. Missing destination definitions, actual General public import and saved/reopen owned graph |
| C-EQUIV, C-CONFLICT, C-RENAME | Equivalent, conflicting and rename_all destinations. Literal expected IDs/default flags and exact unrelated definitions |
| C-CHAIN, C-NONCASCADE | Selected transitive style/list graph, basedOn/link/next and list links/overrides. Two actual old numeric IDs mapping to overlapping destination IDs, simultaneous final reference assertions |
| U-SAME, U-MAP | Same required final bytes permits existing part reuse. Equal initial bytes but changed final style/list reference forces fresh owner and unchanged previous users |
| R-SEPARATE, R-SECTIONS, R-REGIONS | Two independent output records, two combined section records and two nested-region occurrences, all actual physical selected references and own resources |
| T-LEGACY-0, T-LEGACY-1, T-LEGACY-2, T-GRAMMAR1, T-FORMATTER | Actual public zero/one/two-copy legacy plus grammar1/formatter repeats, first-copy/shared-owner/default and callback contracts |
| S-SOME, S-NONE | Actual template Source selection and actual Bytes fallback, source-owned numbering identity and retained owning Source/results. Qualify reachability, do not invent a branch outcome |
| X-QUALIFIED | Namespace alias positive with foreign pStyle/val lookalikes and same literal rId in different owners. Only actual Word dependencies/edit targets participate |
| E-EXTERNAL, E-OPAQUE | Existing rich direct/descendant external refusal and embedded renamed-target refusal, General supported external partner unchanged |
| E-OLD-FIRST, E-LATE | Existing mandatory malformed bookmark/relationship error paired with new missing H/F dependency, then genuine late checked allocation/publication failure. Actual old first cause and full candidate/identifier/source/live-state atomicity |

24 labels are an exact membership contract, not24tests or a runtime result.
Missing/unresolved style/list definitions, duplicate style first-definition,
cycle and excluded-final-section controls can be bounded subcases of C-CHAIN,
X-QUALIFIED and E-OLD-FIRST. First establish their actual predecessor outcome.
Do not invent a new refusal for an existing preserved unresolved reference.
Include an unselected header with otherwise unique dependencies to reject a
global scan. Modern comments are not needed for this finite witness and remain
F381 debt, not purportedly supported by these rows.

Observe effective paragraph/run/table style facts and exact resolved numbering
definitions/level properties in saved/reopened owners. Retained IDs alone are
insufficient. This local graph/property proof is not an observed Word numeral
or pixel rendering. Final SDK/Word/render qualification stays pending.

## Test plan

The one test gate is **regression**. Use existing document.rs lib tests,
`crates/rdocx/tests/regression_test.rs` and
`crates/rdocx-py/tests/test_core.py`. No new file or integration binary.

| Timing | Category | Exact bounded work | Required evidence |
|---|---|---|---|
| Tests-only predecessor | regression | New24row Native aggregate on actual integrated F378 provider Base | Actual public admission and H/F-only dependency/map semantic RED, ordinary/refusal controls qualified. Compile/setup/preflight failure is not RED |
| Local fixed | regression | Same aggregate and affected existing `fragment_import_numbering_maps_do_not_cascade_across_companions`, `fragment_import_numbering_style_links_keep_inherited_namespace_scope` | All24rows correct, actual full graph/current Source/artifact/profile/log binding and saved/reopen state |
| Local fixed | regression | Sequential meaningful compiled mutations in same tree, exact restored Source | Omit H/F seed, miss transitive list/style edge, skip style or number patch, cascade map, mutate reused part, drop Source context, replace old first error. Actual named semantic assertion failures, no compile/setup kills |
| Installed binding | regression | Proposed `test_fragment_selected_story_styles_and_numbering` in existing test_core.py | Same frozen General input through actual installed insert_document, parts/held/fresh/refusal state and exact interpreter/extension identity |
| Scoped | workflow | `/verify --scoped F-X380`, HLD/prose/adapters and actual independent microscope until0D0S0N | Only actual applicable evidence, exact Source restoration, prepare/integrate normally |
| Final integrated union | qualification | Original full F316/F318/F319/fragment controls, SDK3.0.1 Office2019/2021 MaxErrors0 and Word16.115, actual rendering, installed versions/typing/WASM/SemVer/F321 | No local graph/reopen surrogate for native/application/runtime outcomes |
| Final integrated union | qualification | Source/Field/resource/performance, hash49/seven samples, F286 NativeAll/PythonAll/quiet final RSS timing, authorized hosted CI, full verify/review | Every original acceptance and budget retained |

No execution is authorized by drafting. Later use Rust1.97.1, locked/offline/
jobs2, RUST_MIN_STACK8388608, exclusive per-tree target and bounded background
logs. Recheck compiler/Source ownership. No whole suite or final gate per row.
Run the mandated256tests/2skips policy after actual metadata status transitions
through INT. Do not borrow another tree's target or re-record baselines.

## Rejected alternatives

- Import every style/list/header. It hides missing selected closure and changes unrelated state/cost.
- Rediscover selected owners from destination names or a second copier. F378 supplies actual source identities before pruning.
- Infer maps from final IDs or allocate twice. Retain actual existing completed maps and old allocation prefix.
- Patch an equivalent old part in place. Existing users own that immutable shared content.
- Add source-default fonts or conditional-render semantics here. The registered defect is explicit selected dependency/map transport.
- Treat Generic None as both template branches or native reopen as Word parity. Each promised layer needs its own actual observation.

## HLD impact

- `docs/hld/03-architecture.md`: selected physical roster consumption, existing dependency/map owners and provider edge.
- `docs/hld/04-opc-and-packaging.md`: selected H/F explicit style/list closure, final maps and safe related-part reuse.
- `docs/hld/10-bindings-spec.md`: General/Python/rich/template closure and unchanged errors/signatures/atomic publication.
- `docs/hld/12-testing-strategy.md`: same-input24row discrimination, installed lifecycle and final semantic/application qualification.
- `docs/hld/14-development-backlog.md`: current F380/F378 provider contract and finite acceptance, no premature completion/history ledger.

Implement these intent changes before verification/completion.

## Risk routing

- Shared semantic consumers and current projections: composition guidance, actual selected physical source/owner and same-input General/Python/rich/template lifecycle.
- Parser/serializer/XML relocation: HLD04/06 namespace/schema/raw preservation, actual owned relationship authority and final schema/Word.
- Compatibility/order/grammar/empty: exact0/1/2copy, existing first errors/allocation prefix, simultaneous maps and reuse/no-reuse controls.
- Source/resource and public/PyO3 behavior: actual Some/None calls, no new credit, installed artifact/typing and final WASM/SemVer with standard binding test exclusions.
- Provider/evidence adoption: approved actual LOCAL provider gate, clean implementation review and integrated ancestor, metadata policy at real status changes.

No new dependency outside the concrete F378 provider, new API, feature, font,
unit conversion or performance allowance is selected. Risk riders add final
obligations without replacing local regression or original Source budgets.

## Hash harness

Expected unchanged for all49entries and seven samples. The selected H/F graph
repair is a separately labelled reviewed behavioral delta. Unexpected harness
change blocks completion. Never re-record a hash baseline.

## Implementation checklist

- [ ] Root reconciles F378 provider facts/edge, independent contract review and explicit approval before claim.
- [ ] Actual approved F378 LOCAL checkpoint completed/integrated, current input pins and ownership reauthenticated.
- [ ] Freeze24rows and qualify predecessor setup/admission/first cause before product Source.
- [ ] Extend selected dependency seed and retain actual maps through existing private seams, no separate copier/API.
- [ ] Prove simultaneous final edits, immutable reused owners, own relationships and unchanged Source/first-error policy.
- [ ] Complete actual fixed/mutants/installed cases, scoped HLD checks and independent microscope until clean.
- [ ] Prepare/integrate normally, retain full final native/application/runtime/resource/CI acceptance debt.

## Open questions

| ID | Scope | Recommendation and disposition |
|---|---|---|
| Q-S961-INT-118 | F380 all A-IDs, F378 physical roster provider | Adopt the bounded explicit selected H/F dependency/map repair and actual F378 roster provider edge. Root adopted this edge during drafting and will reconcile sole provider/HLD/trackers before approval. No absent-user question or Source/completion credit follows |

Unexecuted fixture admission, current negative behavior and Some/None
reachability remain actual qualification work. Any contradiction requires a
bounded sole-plan revision, not reduced acceptance or an invented success.
This draft supplies a proposed contract, not independent approval.
