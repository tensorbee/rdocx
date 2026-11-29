# F-X380, Keep selected fragment story styles and numbering owned

**Status**: approved
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression

Revised draft under `/run-sprint`, Q-S961-INT-118 and Q-S961-INT-124, addressing
independent contract1 D1. Root adopts the concrete F378 dependency and F374's
downstream provider edge. Only this sole plan is authored. No Source, runtime,
status, completion, policy, target, cleanup or execution follows this design.
The explicit prefix/suffix correction and genuine LOCAL provider contract below
require substantive independent contract2 and topological approval.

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

Do NOT feed H/F-only usage into the old allocator's initial union seed. First
retain the actual old closure selected by the integrated F378 importer from
main plus selected NOTE/COMMENT XML and its existing defaults. This is prefix P.
It includes transitive dependencies of those owners, even when they are also
used by a header. Preserve original first-definition style-ID selection,
physical order and existing fixed-point semantics at field.rs:7138-7241.

Keep the original prepared style/numbering definitions and actual source-owner
contexts available before destructive pruning. Compute the complete selected
closure from P plus the actual H/F roster against those retained definitions,
using the SAME existing dependency fixed-point logic. Suffix S is the full
closure minus P by original source style ID, numId and abstractNumId. Within S,
preserve original source physical order. This is set difference of actual
dependencies, not a second import or a global package scan. A definition
reachable through both belongs to P exactly once. Use selected basedOn/next/link,
style numId, numbering abstract/instance/override and numbering pStyle/rStyle/
styleLink/numStyleLink edges. Reuse finite seen sets for cycles and preserve
the actual existing malformed/unresolved outcomes.

Retain P and S as bounded selected-definition views in existing field.rs,
with original source keys and original reference values. Do not copy a second
Document/package or serialize a new Source to discover membership. Retained
models/byte ranges are real memory/work subject to existing resource limits,
not credit or evidence of a new reader call. Additional H/F-only pure discovery
may retain its Result, but its failure cannot bypass an earlier mandatory
prefix result. Old Source reads/writes remain actual operations at their old
positions. New effectful Source work waits for the suffix, as specified below.

This story adds H/F-only explicit dependencies, including style-induced list
references and list-induced styles. It does not invent implicit default-font
materialization or change the existing policy for absent, malformed or unresolved
definitions. Qualify those current outcomes before implementation and preserve
them unless an explicit same-owner amendment is adopted. F378 owns dependencies
of newly selected NOTE/COMMENT payloads. F381 owns modern comment metadata.

### Actual old prefix, new suffix and joined maps

Run the existing successful P pipeline once at its existing positions. Its
style collision decision at field.rs:7399 sees only P definitions and the
same destination as before, so newly selected S names cannot occupy its used
set at :7412. Preserve its actual selected MergeN names, equivalent-numbering
comparison/default policy, actual style/current-owner edits and all prior
mandatory Results. Extend its private result to retain that actual P style map
with its changed outcome, rather than predict names or rerun the helper later.
The old body/NOTE/COMMENT output is edited once by P's real map as before.

Keep the actual P numId AND abstractNumId maps from the existing allocation
loops in document.rs:52088-52145 and the installed results. The fragment call
at field.rs:6965 still performs its old body/style/numbering work and returns
the same actual old map. Preserve original abstract iteration, then instance
iteration, existing checked allocator errors and all prior allocations before
new S definitions can reserve any numbering ID. Retain P's already produced
body/NOTE/COMMENT results and Source operations through the last old mandatory
fragment stage. Do not insert, render, reopen or publicly publish a second
body fragment to obtain these facts.

Only after that old mandatory pipeline has actually succeeded, process S against
the completed unpublished destination. This suffix does not restart P or reserve
any P name/ID again. Use substantive private splits of the EXISTING collision
and numbering helpers in field.rs/document.rs, not a new allocator/copier:

1. Separate the style helper's real collision-choice loop from its existing
   reference-edit portion. Invoke that same choice logic for S styles in S
   source order, with completed destination names and S source IDs occupied.
   P's allocated names are now real destination collisions. Preserve the same
   reuse/rename/default decision. A bounded read-only comparison projection
   qualifies references to completed P definitions through their actual maps.
   It retains each original S key/reference separately and is never used as
   editable source or reapplied through another map. References to S still
   use their original source identity during this decision, as in the existing
   helper. Retain the actual resulting S style map.
2. Join P and S style maps by disjoint ORIGINAL source keys. Identity mappings
   and absent replacements have their ordinary identity meaning. An S source
   ID equal to a P destination ID is a collision, not the same definition.
   Prepare simultaneous edits from original S definition references and
   selected H/F style slots, including basedOn/next/link and existing numbering
   style-link fields. This preparation does not write H/F Source or install
   incomplete S definitions. Commit each S definition with its full final
   style/numbering references at step4, and each H/F owner once at the final
   publication step below. Never apply S's map to P's already installed
   destination definitions or already edited body/NOTE/COMMENT output.
3. Extend the existing internal numbering allocation result as concrete
   `FragmentNumberingImport { abstract_ids: HashMap<u32,u32>, num_ids: HashMap<u32,u32> }`
   in existing document.rs. Keep the
   original callers' exposed return behavior. Factor the existing substantive
   definition allocation/install work so the P call returns its actual result
   and S consumes that completed result as its seed. P uses an empty seed and
   its old iteration/comparison snapshot unchanged. S passes only genuinely
   new definitions/instances, with a completed-destination equivalence snapshot
   and P's actual abstract map. If an S instance uses a P abstract, use that
   existing mapped abstract directly, with NO fallback reservation. New S
   abstracts allocate first in S physical order, then new S instances in their
   own S physical order. Existing reuse_numbering and source-owned policies
   remain actual helper inputs. No empty second body insertion is needed.
4. Return only genuinely new S source-key entries from the seeded suffix
   allocation, retaining P's seed separately as the actual completed result.
   Join num/abstract maps by original source keys, reusing the exact P entries.
   Install only S-owned definitions/styles with final joined references, and
   append only the newly allocated S abstract/instance rows. The existing
   style-to-numId update remains confined to the new S source-owned style
   projection, with its old equality/admission checks. Never rewrite an old
   destination style merely because its name equals an S source name. Shared
   P definitions remain the actual completed objects/results.

The private helper splits perform the existing loops/edits, with two real
phase consumers, in their current files. They introduce no trait, generic,
shipping module/file, public method or generalized dependency scheduler.
Additional internal result retention is not a public API or a forwarding-only
wrapper. Old non-fragment/native insert callers retain their existing return
types, body edits and first errors. Reserve any newly required S style/numbering
bundle through existing checked bundle mechanisms only in S, without replaying
P reservation. Source-owned S numbering checks its ORIGINAL selected definition
projection against the actual owning destination before S style edits, using
the existing checked identity path rather than new reservation. Do not validate
a map-rewritten definition as though it were the original template-owned input.
No suffix failure licenses dependency loss or changes the completed prefix.

Apply the final joined style/num map ONCE to original H/F selected attributes
using existing qualified range edits and actual Source operation. P output is
never fed through the joined map again. A map such as A->AMerge1 and
AMerge1->AMerge1Merge1 is lookup by original source identity, not a replacement
pipeline. Similarly2->3,3->4 never cascades. Preserve level overrides, abstract
links, qualified aliases, foreign lookalikes and unrelated opaque bytes.
The transported H/F owner retains its already completed F378 bookmark/note/
comment/relationship edits. Use its actual current Source and tracked original
style/num attribute identities for these final edits, not a replacement of the
whole owner with stale original XML. No extra intermediate H/F serializer or
second application of any provider map is selected.

`source_owned_numbering=true` retains the actual checked identity map at
document.rs:52007-52043, including existing changed/missing definition errors.
Do not allocate new numbering for template-owned input, silently fall back to
Generic None, or replace an actual Source result with reconstructed model XML.
Style and numId maps are separate and are never applied twice through two
queues. In template mode retain P's actual identity-check result, then check
only newly demanded S definitions against the original owning destination
through the same helper with unchanged error types/messages. Do not replay
P's reads/checks to build S or call a missing S definition successfully owned.
De-duplicate by actual selected source owner and keep repeated-copy policy.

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
effectful Source call earlier merely to defer its error text. The chosen sequence
is P's actual old style decisions/edits, original relationships/ordinary companion
work, actual P numbering and remaining old required operations, THEN S checks,
style decisions, numeric allocations and final new-owner edits. Retain the
actual completed old imported-content/result before adding S metadata and
before the outer reopen/commit. A late S refusal leaves that unpublished result
and its prefix facts as evidence while publishing nothing. Never restart the
old importer to recover a Result, replay an allocator or replace old Source
calls with a typed snapshot. This resolves D1's known collision conflict,
rather than deferring a choice to implementation. Any different mechanism
requires a new explicit sole-plan revision before Source.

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
F378's sole provider contract before approval. Its complete current contract
has clean independent pass1, with approval and actual LOCAL implementation/
integration pending at this revision.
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
| F378 reviewed sole draft, including Q118/Q120 | 5c72764ef54cae69baba43b2830e9b63d845bb20c5cb5e889266e4f1b21f79d3 |
| field.rs | a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3 |
| document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| comments.rs | 793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf |
| Python document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |

## Acceptance criteria

| ID | Input/setup | Expected observation | Evidence |
|---|---|---|---|
| A1 | Selected header and footer each exclusively use pStyle/rStyle/tblStyle and numId absent elsewhere | Exact selected definitions/transitive chains retained and every physical reference resolves to its own mapped definition | G rows, Base admitted semantic RED and fixed saved/reopen GREEN |
| A2 | Absent/equivalent/conflicting definitions, reuse_equivalent/rename_all, old A versus new H/F-only AMerge1, interleaved new numeric definitions | Old actual P names/IDs and body references remain literal, S allocates against completed P, joined original-key maps never cascade. Unused definitions not copied | C rows and Q124 literal deciders below |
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
| C-EQUIV, C-CONFLICT, C-RENAME | Equivalent, conflicting and rename_all destinations. Literal expected IDs/default flags and exact unrelated definitions. C-CONFLICT includes Q124 old A->AMerge1 versus newly selected AMerge1->AMerge1Merge1, with actual unchanged prefix body/style result |
| C-CHAIN, C-NONCASCADE | Complete transitive style/list graph, basedOn/link/next/list links/overrides. Q124 interleaved abstract/instance source order and shared-P-abstract suffix instance, exact unchanged P IDs/body references and simultaneous S maps. Keep existing2->3/3->4 noncascade control |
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

### Literal Q124 prefix/suffix deciders within the same24rows

C-CONFLICT uses source paragraph style A selected by body and a different
destination A. Source also defines nondefault paragraph style AMerge1, used
ONLY by the selected header, absent from the destination, with basedOn A and
different formatting from source A. Exclude other names that could consume
these suffixes and qualify the default-style context. At the integrated F378
predecessor, assert actual old collision result A->AMerge1, body pStyle AMerge1
and exact installed source-A definition there. Fixed must retain those actual
values. New header-only original AMerge1 maps to AMerge1Merge1, its basedOn
maps to AMerge1, and original header A references map to AMerge1 rather than
AMerge1Merge1. The new header's original AMerge1 references alone map to
AMerge1Merge1. Inspect raw saved values and actual style definitions after
reopen. A complete output that changes old A to AMerge2 is a failure.

C-CHAIN/C-NONCASCADE use numbering reuse disabled and a host whose actual
occupied abstract maximum is10 and num maximum20, verified before the call.
Source physical abstract order is [40,41], instance order [6,7]. Body selects
instance7->abstract41. Header alone selects6->40, with distinguishable decimal/
bullet or literal level text so wrong linkage cannot look equal. The actual
old P maps must be41->11 and7->21. Fixed keeps them exactly, despite40and6
appearing physically first. S maps40->12 and6->22. Body numId remains21 and
header numId becomes22. Assert the actual allocator state and no earlier
number reservation rather than assuming a clean default fixture supplies it.

The shared-abstract bounded subcase adds header-only instance8->abstract41
after the listed source instances. With that same admitted state, its final
map is8->23 and abstract41 remains11, with NO new abstract13 for that instance.
Add a new S style/list chain pointing both to P and S definitions, including
basedOn/link and numbering styleLink/numStyleLink/level style references. Check
their actual qualified final targets, exact old P objects and one copy of every
required dependency. These are subcases, not extra rows or a new framework.

First qualify actual integrated F378 predecessor admission, old Results and
allocator/style observations. The literal values above define the chosen
fixture, not an invented execution result. If fixture setup has other occupied
IDs/names, correct and refreeze its setup before product repair. Do not replace
the literal predicate with equality to a newly generated union map, repin the
body to a renumbered result or call a prerequisite refusal semantic RED.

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
| Local fixed | regression | Sequential meaningful compiled mutations in same tree, exact restored Source | Omit H/F selection, restore initial union allocation, replay P for suffix, lose shared abstract seed, miss transitive edge, skip final map, cascade map, mutate reused part, drop Source context or replace old first error. Actual named semantic assertion failures, no compile/setup kills |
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
- [ ] Retain actual old P closure/results/maps, run existing prefix once and append only S work through existing substantive private seams, with literal unchanged prefix deciders and no separate copier/API.
- [ ] Prove simultaneous final edits, immutable reused owners, own relationships and unchanged Source/first-error policy.
- [ ] Complete actual fixed/mutants/installed cases, scoped HLD checks and independent microscope until clean.
- [ ] Prepare/integrate normally, retain full final native/application/runtime/resource/CI acceptance debt.

## Open questions

| ID | Scope | Recommendation and disposition |
|---|---|---|
| Q-S961-INT-118 | F380 all A-IDs, F378 physical roster provider | Adopt the bounded explicit selected H/F dependency/map repair and actual F378 roster provider edge. Root adopted this edge during drafting and will reconcile sole provider/HLD/trackers before approval. No absent-user question or Source/completion credit follows |
| Q-S961-INT-124 | A2/A3/A7, contract1 D1, F374 provider | Adopt actual P closure/old pipeline once, retain its completed maps/results, then S-only collision and seeded numeric allocation after old mandatory work. Join by original source keys without replay/cascade and require literal A/AMerge1 plus interleaved numbering deciders within existing24rows | Root adopts D1's correction, not an allocation compatibility change. This explicit revised mechanism and full LOCAL provider contract require actual independent pass2 before approval |

Unexecuted fixture admission, current negative behavior and Some/None
reachability remain actual qualification work. Any contradiction requires a
bounded sole-plan revision, not reduced acceptance or an invented success.
This draft supplies a proposed contract, not independent approval.


## F374 genuine LOCAL provider contract, Q110/Q118

F374 now formally depends on this actual selected-story style/list publisher as well as F378's roster/reference provider. Contract approval is not implementation readiness. The genuine LOCAL F380 prefix is the conjunction of the following actual passed evidence at the fixed Source:

1. The existing proposed Native selector document::tests::f380_selected_story_style_numbering_closure reaches all24named rows with correct actual selected owner/dependency/final-map semantics, saved/reopened graph and unchanged source/unrelated state. Include Q124's literal old style-name and interleaved numbering allocation-prefix subcases within the existing conflict/chain/noncascade rows. Setup/type/refusal before the decisive boundary cannot qualify semantic RED.
2. The actual installed Python test_fragment_selected_story_styles_and_numbering passes on the same frozen General input through public insert_document, with exact interpreter/extension identity and held/fresh success/refusal state.
3. The declared bounded existing numbering/style-map, equivalent reuse versus forced-copy and original first-error controls remain applicable or actually pass after affected changes. Actual template Some/None Source and source_owned_numbering results are required where named by the24row aggregate. No generated constant or Generic None call substitutes for the real template path.
4. Meaningful compiled semantic mutants fail at their named predicates, exact Source is restored, earned scoped checks and every HLD impact item are complete, and an actual independent implementation microscope reports0defects/0smells/0nitpicks.
5. Normal prepare/integration consumes the source-bound evidence and records an actual source ancestor of F374's Base. Only that completed LOCAL/integrated provider may unblock the formal claim. Reviewed status, draft map descriptions or unperformed Word/full gates do not qualify.

F374 retains its NativeInsert effective-defaults and NativeAppend destination-wins caller decisions and must prove those additional actual consumers itself. This provider does not introduce those future modes or claim their runtime passed. Its current maps/context must be real and preserve the selected ordinary semantics under its existing policies. Source/resource, full installed/schema/Word/rendering/hash49/CI/SemVer/F286 and integrated final gates remain explicitly due, with final delivery records written once. No oracle is waived or feature finally completed by this prefix. Independent revised contract review must assess this added provider contract together with Q124 remediation before approval.

The provider's actual private selected-definition membership, original-key
maps and completed P/S results must remain available at its existing import
seams so F374 can select its caller policy without allocating again. This
LOCAL qualifies current General/Python/rich/template consumers, not future
NativeAppend rename behavior. F374's later NativeAppend branch preserves its
already completed legacy reserve/merge_styles prefix and does not adopt this
General collision-renaming policy. NativeInsert retains its own insertion
defaults. Reconcile those concrete consumers against integrated provider Source
before F374 claim, retaining the actual old results/first errors rather than
silently treating all three caller modes alike. No modern transport or F381
completion is implied by either provider or consumer.

## Contract1 D1 remediation evidence, Q-S961-INT-124

This normal author revision reads the full independent `.claude/reviews/F-X380-contract-pass-1.md`, SHA-256 `c06e7ed5913ce56063a1f89b17ab8710669512032c1979fe419c5e57c85dc903`,1defect/0smells/0nitpicks, and Root's added genuine LOCAL provider contract. The reviewed initial plan SHA was `1766de085aee83bc2e2f6512912aa5d888426c0dcd2823808f1274694e102d17`. D1's actual used-name and physical-order counterexamples are accepted. The initial union-allocation premise is replaced by explicit retained P actual results followed by S-only existing-helper work, seeded abstract maps, joined original-source-key edits and literal style/numeric deciders within the same24rows. The substantive F374 LOCAL conjunction remains mandatory. No compatibility change, Source, script, runtime or provider completion is adopted. Return frozen for actual independent contract2 before approval.


## INT approval after independent contract2

INT approves this revised P/S allocation and selected-story map contract, including its genuine LOCAL provider conjunction for F374. Actual independent contract2 reports0defects/0smells/0nitpicks on reviewed plan9f1c9503, report .claude/reviews/F-X380-contract-pass-2.md SHAf904b1c66734131f8aaab5e6cf2e4c172936753cd3559947740c7143a90c67fb. F378's provider contract is already approved and its required policy suite passed, while actual implementation/LOCAL/integration remain pending. Earlier preparation-time pending statements above do not override these actual design states. Q118 and Q124 recommendations are adopted under the standing user ruling. No Source, fixture admission, runtime/allocator result, LOCAL pass, claim or provider completion follows approval. F380 cannot start before completed/integrated F378, and F374 cannot start before its actual completed providers. All final riders and delivery remain pending.


## Q-S961-INT-1358, F-X380 reuse the integrated dependency map carrier

Current F378 source at field.rs:5992 already supplies FragmentDependencyMaps with style, abstract-numbering and numbering maps, and document.rs:54281 has the substantive seeded allocator. Root adopts reuse of this concrete carrier and helper instead of the older F380 proposed FragmentNumberingImport result. Preserve existing callers, physical allocation order, Q124 literal prefixes and all original identity checks. The complete current-provider amendment and a different independent contract assessment are required before code. The existing S96.1 F-X380 story owns this finding.


## Q-S961-INT-1359, F-X380 completed prefix transport and suffix scheduling

Actual integrated F378 completes selected H/F publication at field.rs:8123 to8325 using original-key edits from final_fragment_owner_edits at8737. The approved F380 contract requires complete successful P before new S and original-key simultaneous mapping on the actual current owner. Root adopts an operation-local retained P transport handoff with actual source owner, chosen destination and parent association, current Source and checked original-coordinate edit receipt. Finish old P unchanged before S discovery or failures, preserve completed maps and owners, and translate only genuinely new S-required slots into current coordinates. Do not cascade current generated identifiers, rerun the P allocator or restore a whole original owner over P edits. Reuse checked fresh-copy and narrow repoint machinery where an old reused owner must diverge. Exact fields, lifetimes, error order, budgets and discriminating controls require an independently assessed complete amendment before code. Preserve the approved actual installed SAME-INPUT Python LOCAL gate before F374 dependency unblocking. The existing S96.1 F-X380 story owns this finding.


## Q-S961-INT-1364, F-X380 suffix bookmark references across completed owners

Independent full current-provider contract pass3 D1 finds that a style-only S change can force a previously reused selected header/footer into a fresh owner and new bookmark names after complete P. The concrete suffix contract lacks the actual cross-owner source/current reference handoff, map operands and publications needed for imported body, note, comment or other companion references to follow that new target while old destination users keep their prior target. Root adopts the smallest actual private original/current handoff with completed-P and new-S name maps, own-owner precedence, all real consumers and Source or Bytes publication and typed-refresh order. Preserve old P, real zero-name and alias behavior, genuine Source authority and existing budgets. Strengthen existing U-MAP and a source-qualified row without adding labels, with exact reopened fresh definition and imported/old-user reference targets plus an omission sensitivity. A different affected contract review must close this concrete mechanism before source implementation. The existing S96.1 F-X380 story owns this finding.
