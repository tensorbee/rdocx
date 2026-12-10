# F-X381, Preserve selected modern comment metadata during fragment import

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression

Draft under `/run-sprint` and Q-S961-INT-120. Root adopts the concrete F378
provider edge and will reconcile its sole contract and shared registration
before approval. This sole plan is the only authored artifact. No Source,
execution, target, status, completion, policy or cleanup follows. Independent
contract review and topological approval are required.

## Problem

Current General/Python/internal rich import transports selected comments and
commentsExtended but not their implicit commentsIds/commentsExtensible rows.
The fragment retains the original package, yet field.rs:5984-6000 selects
comment identities without a modern companion preflight. Its :6105-6162
relationship scan sees explicit comments XML relationships, not the modern
main-owner implicit relationships. The closure at :8785 follows only seeded
edges. comments.rs:1207-1299 allocates comment and paragraph IDs and copies
comments/Extended without transporting or refusing modern ownership.

The bounded witness is an internal full111 comment root, actual final comment
paragraph ID, relationship-resolved commentsIds row with valid eight-hex
durable ID and matching commentsExtensible row. The current modern ownership
reader is `crates/rdocx/src/comments.rs:4242-4333`, not an HLD10 location.
`crates/rdocx/tests/regression_test.rs:63481-63563` constructs relocated
/annotations/ids.xml and extensible.xml, including opaque payload, and calls
open/ownership validation. This design did not execute that fixture or the
import. Source-supported omission is not an observed public admission or RED.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X381/Q-S961-INT-120, complete selected modern ownership with exact maps, actual relationship authority, atomic unsupported cases and preserved unknown payload.
- `docs/hld/04-opc-and-packaging.md:1190-1197`, selective owned modern rows, final paragraph/durable linkage and unknown root/entry preservation. This removal contract supplies existing ownership facts, not evidence that transport already works.
- `docs/hld/10-bindings-spec.md:1840-1849` and :5203, General/Python companion closure and atomic publication.
- `docs/hld/03-architecture.md`, actual physical comment/source ownership and shared fragment importer.
- `docs/hld/12-testing-strategy.md`, native/binding provenance, semantic graph observations and final schema/application qualification.
- `.claude/plans/F-X378-design.md`, finite selected-owner roster and actual single-allocation comment/paragraph map provider. Its contract amendment and independent approval remain pending at drafting.

## Approach

Extend existing comments.rs ownership/row-span mechanisms and field.rs import
and identity edits. Use necessary existing document.rs private Source/part
publication seams. No new shipping module/file, trait, generic, schema framework,
copier, public Source API, comment API, raw grammar or Native transport policy.
F374's prospective Native-only refusal is not a General policy. F378 owns
ordinary note/comment closure, and F380 owns H/F-only style/list dependencies.

### Concrete actual allocator result from F378

The shared private result in existing comments.rs is proposed as:

```rust
pub(crate) struct FragmentCommentImport {
    pub(crate) source_owner: Option<String>,
    pub(crate) selected_comment_ids: Vec<i32>,
    pub(crate) comment_ids: BTreeMap<String, String>,
    pub(crate) paragraph_ids: HashMap<String, String>,
}
```

`import_fragment_comments_staged` receives the actual source comments-definition
part as an additional private input and returns this result. It retains the
maps produced by its one existing comment/paragraph allocation pass at
comments.rs:1224-1238. selected_comment_ids follows selected source definition
order, not HashSet iteration. comment_ids maps old decimal identities to actual
new IDs. paragraph_ids retains the exact existing HashMap keys, values, original
spelling, allocator order and lookup behavior. It is not normalized or regenerated
by F378. source_owner is Some of the actual comments-definition part whenever
selected IDs exist. Empty selection returns None and empty vectors/maps without
a new owner lookup/error or allocation of modern or ordinary parts. F381 builds
a separate bounded case-qualified matching view for its modern rows, rejecting
selected ambiguity under this story's policy rather than changing ordinary import.

field.rs uses comment_ids for its current main/note/H/F reference patching.
F381 consumes the same result and F378 selected physical roster. It does not
replay the importer, infer the map from output position or allocate substitute
paragraph IDs. A private return extension is not a new public API. Original
comment/paragraph allocation/error ordering and source definition order stay
unchanged. The result is temporary unpublished input, not a cache or read credit.

### Authoritative selected modern ownership

The result's source_owner is the actual comments-definition PART. Resolve
comments, commentsExtended, commentsIds and commentsExtensible relationships
from the separately retained actual source owning MAIN part, using the existing
relationship types and owner-local target resolution at comments.rs:3931. Do not assume
/word filenames, read another owner's .rels or equate identical rId spellings.
The two modern relationships are:

- `http://schemas.microsoft.com/office/2016/09/relationships/commentsIds`.
- `http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible`.

Qualified direct rows are cid:commentsIds/cid:commentId in
`http://schemas.microsoft.com/office/word/2016/wordml/cid` and
cex:commentsExtensible/cex:commentExtensible in
`http://schemas.microsoft.com/office/word/2018/wordml/cex`.
Use existing namespace-aware `comment_part_entries:3645` spans and ownership
linkage from `comment_owned_graph_at:4170-4347`, with a bounded private selected
projection if needed. Do not duplicate its graph interpreter in a new module.

Select only rows owned by F378's selected comment closure. commentsIds paraId
must resolve to the selected comment's actual final paragraph, as the existing
reader requires. commentsExtensible durableId must resolve through that selected
commentsIds row. commentsExtended parent links retain the existing actual
comment graph and F378 paragraph map, including supported older parent links
to another actual paragraph of the parent at comments.rs:2518-2535. Do not
reinterpret a modern terminal paraId as any paragraph with matching text.
Match hex identities case-insensitively and patch each original lexical spelling
by its actual expanded qualified attribute. Preserve row order from source.

Legacy absence remains absence. commentsIds without extensible is supported
when selected ownership is provable. Extensible without a matching selected
commentsIds durable linkage refuses. Missing rows are not synthesized to make
an incomplete selected graph pass. A present part may contain other complete
unselected rows. They do not become copied merely because the part is selected.
No modern parts are authored for zero selected modern rows.

### Comment, paragraph, parent and durable maps

Comment and paragraph maps are the actual F378 result. Parent links use the
same paragraph map, not a new independently reserved parent identity. Retain
existing comment model payload and paragraph order.

Build one temporary durable map for the selected source owner/identity. Reserve
all destination occupied durable identities from its actual relationship-resolved
commentsIds/extensible graph, including unrelated rows and earlier copies.
Visit selected commentsIds rows in source physical order. Preserve a valid
noncolliding source durable ID and its spelling. On collision, use existing
`allocate_para_id_from_occupied:3038` with this durable occupied set, preserving
its max+1 then bounded first-free positive fallback and uppercase08X formatting.
This is reuse of an existing numeric allocator, not a new public identifier
domain or claim that paraId and durableId are interchangeable. Its actual
Result remains fallible and disqualifying. Never call an unchanged equivalent
destination row a reused comment: the copied comment has its own actual new
paragraph identity and owned row.

Normalize lookup keys only. Numeric zero and FFFFFFFF are valid eight-hex
durable inputs under the current ownership reader. Preserve zero when free.
Allocation does not wrap. Case variants of the same u32 collide. Keep actual
new durable choices occupied across selected rows and repeated record copies.
Do not use random values, source comment numbers or rIds as durable authority.

Apply final para/parent/durable edits simultaneously to exact selected row
attribute ranges. Extend existing qualified identity patching at
field.rs:16884 only for the exact cex direct entry durableId case, or implement
the substantive row-local adaptation in existing comments.rs. No opaque
descendant-wide rewrite. Existing REF-f Extended/Ids consumers retain their
current behavior and controls. Two maps1->2,2->3 must not cascade. Foreign
same-local attributes and producer values equal to an old ID remain exact.

### Selected unknown payload and destination publication

Retain exact selected entry slices, including unknown attributes/children,
text and existing order. Namespace-close each selected slice using its actual
captured source scope before insertion, as existing REF companion extraction
does at field.rs:16642-16660. Modify only the proved owned identity values and
supported actual relationship attributes. A source wrapper alias, rebound
prefix or inherited namespace must not change selected expanded names.

Resolve each destination modern part through its own comment owner. An existing
valid relationship/part is the destination container. Append only selected
mapped rows before its qualified root end, preserving every preexisting byte,
row, root attribute, unknown sibling and relationship. Do not replace the whole
part with source XML, deduplicate equal rows or reuse stale source paraIds.
Handle a qualified self-closing destination root by the smallest root expansion,
preserving its existing attributes and unknown payload. Its owned meaning is
unchanged except appended selected rows.

If absent, reserve a preferred modern part name through the existing Identifier
allocator and establish the relationship on the actual destination owner with
existing checked allocation and content-type mechanisms. Use the source's
actual qualified modern wrapper and content-type entry, not a suffix guess.
Retain unknown source root payload in this new container while removing all
unselected qualified owned rows. The row-span selection must leave other raw
source bytes unchanged and retain source namespaces. Do not interpret foreign
same-local children as owned rows.

A source wrapper with opaque non-namespace root attributes or unknown direct
root children cannot simply donate them to an already different destination
wrapper. For append into an existing part, supported source envelope is
namespace-only with ordinary XML whitespace around owned rows, or an exact
equivalent preserved envelope after removing all qualified owned rows and
closing namespace scopes. Otherwise refuse atomically with Error::Other,
`document fragment modern comment root payload cannot be merged without changing ownership`.
This is the concrete conservative unproved-root-merge boundary under Q120,
not blanket modern refusal. Fresh-container opaque-root transport and opaque
selected entry transport remain supported positives. Existing destination
opaque root payload is always preserved. Never silently discard either root's
unproved payload to turn the merge green.

Discover explicit relationship references in selected row payload under that
row's actual source part owner. Use the existing OPC copier/part-local relationship
map and current General versus rich external policy. Missing/ambiguous targets
or unsafe embedded renamed targets refuse through existing checks. Unknown
payload without a supported relationship attribute is preserved, not scanned
for invented global IDs. Modern parts shared by two distinct comment owners
are ambiguous and refuse through existing ownership rules. Reusing an unrelated
destination leaf must preserve its current users, as under F378's copier policy.

### Refusal, first errors, Source and atomicity

New modern checks run only when selected modern rows or selected modern
relationships demand them. Do not validate or repair unrelated legacy comment
owners to manufacture a preflight. Prove selected linkage, and ambiguity of
keys that can affect it. Preserve unrelated destination rows byte-for-byte.
Unselected opaque payload is not a reason to reject an otherwise provable
selected row, subject to the explicit root-envelope merge boundary above.

Selected malformed XML/root/qualified attributes, external or duplicate implicit
owner relationships, missing targets, absent/ambiguous terminal para linkage,
invalid/duplicate durable IDs, unresolved parent links and cyclic selected
thread ownership refuse. Use existing Error::Other paths/messages where an
existing helper supplies the result. No valid ordinary full111 graph is refused
merely because modern metadata exists. General still does not adopt F374's
prospective point/pair or Native-only modern policy.

Preserve the existing import prefix and F378 actual allocation Results before
surfacing newly demanded modern failures. Old malformed bookmark/relationship,
partial-count or ordinary comment-parent failure wins over a competing modern
failure when it already has priority. Earlier pure discovery may retain its
Result, but may not move an effectful Source operation ahead of its original
point or replay a callback. Retain late modern allocation/publication errors,
including failures after ordinary comment allocation, without partial commit.
Characterize actual predecessor classes/messages before asserting RED or a
preserved first error. A current successful silent omission and a current
mandatory refusal are different observations.

Some template Source retains actual related source identity/read/preparation
and uses existing operation-owned source edits/publication. None retains its
actual Bytes path. Do not replace a modern Source read with an uncredited
model snapshot, increase quota, grant roles, reset errors or relabel a Source
failure as a semantic pass. Actual Source lineage and resource work remain due.
The owning context is passed through the existing importer, not reconstructed
from a package filename. F378 provider must establish the real roster/maps.

The outer candidate/reopen/single commit remains document.rs:40776-40826,
and Python uses publish_api_candidate at Py document.rs:14520. All refusal
paths leave source, destination package/model/identifiers and every pre-call
live owner unchanged. Independent rich output lists and shared section/template
candidates publish only under their existing success contract. Existing comment
editing/removal/terminal-paragraph publication laws remain unchanged, including
comments.rs:4153's refusal to rewrite imported commentsIds after a different
comment-paragraph edit. This transport story does not relax those laws.

## Consumer map and public behavior

| Consumer | Existing entry/policy | Evidence |
|---|---|---|
| General | Document::import_fragment(&mut self, &ContentLocation, &DocumentFragment, FragmentConflictPolicy) -> Result<()>, document.rs:40776 -> field.rs:5615/5843, current external policy | G and U rows, both conflict policies |
| Python | Document.insert_document(other, *, at, policy=None) -> None, Py document.rs:14491, actual General candidate | Same input installed test, held/fresh and refusal state |
| Rich independent | Document::mail_merge_rich(&MailMergeData, Option<&mut dyn FnMut(&MailMergeFormatContext, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>, field.rs:5190/5595, external=false | R-SEPARATE, every returned document |
| Rich sections/regions | mail_merge_sections_rich with same arguments -> Result<Document>, field.rs:5236, existing MailMergeRecord.regions and MailMergeValue::Fragment(Vec<u8>) | R-SECTIONS/R-REGIONS, each record occurrence |
| Template Source | template_import_repeated_blocks, document.rs:54050/54121, actual Source selection and Some evaluation/input | S-SOME and repeat rows |
| Template bytes | Actual Bytes selection/None at document.rs:54152 | S-NONE, not a Generic None substitute |
| Native insert/append | Existing body-only behavior remains separately owned by F374 | Old controls, no Native modern transport claim |

DocumentFragment::from_range(&Document, &ContentLocation, &ContentLocation,
bool) -> Result<Self> and all public legacy/grammar1/formatter signatures remain
unchanged. Python bool at TypeError, usize/location errors, empty-source no-op,
policy defaults, return None, staleness and publication policy stay current.
No public numeric unit, rounding, optional argument or error class is added.

## Dependency readiness and pins

F381 concretely depends on F378's selected physical roster and its single actual
comment/paragraph allocation result. Root adopts this edge under Q120 and will
reconcile HLD/records and F378's sole private-result/LOCAL contract. F378's
existing G/N/S LOCAL must assert source-owner identity, selected graph and
map-to-actual imported definition/paraId coherence even before modern transport
exists. Current provider is draft/pending. Approval is topological, and claim
requires the genuine approved LOCAL checkpoint actually passed, clean independent
implementation review/scoped HLD evidence, normal integration and a completed
provider ancestor on the consumer Base. No name-only interface or guessed map
unblocks implementation. F380's style/list maps are not consumed, so no F380
edge is selected. Shared-file overlap is exclusive scheduling, not a dependency.

Current preparation pins, SHA-256, reauthenticate integrated Base before Source:

| Input | Identity |
|---|---|
| comments.rs | 793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf |
| field.rs | a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3 |
| document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| Python document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |
| regression_test.rs relocated fixture | 4cf93e2bbce4829efc77698106565b8aea47b28d34f3ab729738b6c9f9590978 |

The F378 sole plan is being amended by INT during this draft. Its exact approved
hash and actual private result acknowledgment must be recorded before claim.
Do not substitute its earlier8a269c1e draft for the final provider contract.

## Acceptance criteria

| ID | Input/setup | Expected observation | Evidence |
|---|---|---|---|
| A1 | Internal full111 selected root with terminal paraId, commentsIds and matching extensible row, relocated parts | Selected comment/paragraph/durable graph transported completely through actual owner relationships, unknown selected payload retained | G rows, tests-only predecessor actual admitted omission RED and fixed saved/reopen GREEN |
| A2 | Zero/one/many selected threads, reply closure and unselected complete thread | Exactly selected definitions/modern rows, actual parent/paragraph maps, no unselected row leakage or blanket modern refusal | L/R rows, literal complete graph/row sets |
| A3 | Paragraph/durable collision, noncollision, case variants, zero/FFFFFFFF and repeated records | Single actual F378 paragraph map, deterministic durable choice without wrap/cascade, unrelated destination rows/owners exact | C rows, literal expected identities and original byte spans |
| A4 | Existing/fresh modern parts, equivalent/conflicting root envelopes, opaque selected entry payload | Existing container appended selectively, fresh wrapper preserves unknown payload, unproved root merge refuses atomically | U/X rows, exact source/destination root and entry slices |
| A5 | Rich independent/combined/nested-region and template Some/None repeat | R rows retain complete successful occurrence graphs. T/S original inputs that lose root0's last anchor while rows0/1/2 and Header reply1 remain require the proposed F407 final atomic refusal. Purpose-built conditional affected-success templates must prove coherent original ownership at111->001 without copying or widening selected admission. Rich and private repeated-append inputs retain their complete copied-graph/lifecycle obligations and original callback/first-copy/Source policy | R/T/S rows and the pending coupled Q1617/Q1625 amendment below, actual output/refusal and Source observations |
| A6 | Missing/ambiguous/malformed/unsafe and late allocation/publication, competing old errors | Exact old mandatory first cause retained, new demanded failures atomic with complete source/destination/live-state preservation | E rows, actual Base/fixed Result classes/messages |
| A7 | Actual installed Python same frozen General input | Public result/part graph and held/fresh policy correct, source/unrelated owners unchanged, atomic refusal | Existing test_core.py function below |

## Coupled F407 consumer amendment proposal, Q1617 and Q1625

This bounded active A5/T/S amendment is pending Root final adoption and different changed-contract review. The plan status remains approved for its closed General modern transport mechanism. This proposal grants no new implementation authority and does not silently approve the changed T/S expectations. The original approved1673edf5 plan and actual OLD51/af63 packet remain immutable historical evidence. The current original51 source bank is UNMODIFIED and may supply only interim qualification of actually reached predicates. It cannot supply final T/S acceptance until the real F407 finalizer and explicitly revised consumer bank are available and qualified together.

Root adopts the reviewed Q1617 prove-or-refuse policy direction: for unchanged Q1603 T/S inputs where root0 loses its last physical anchor but original definitions/modern rows0/1/2 and Header reply1 parented to0 remain, final publication must refuse atomically. Preserve all original rows and parentage, receiver/package/model/identifier/live-state custody and old callback/first-copy behavior. Do not GC, delete only0, reanchor, add rescue anchors, retain deleted template text or accept an orphan. Copy IDs3/4 then5/6 are real prefix allocations, not successful final graphs. No modern transport GREEN follows from an ownership refusal.

F407 owns the actual shared final prepare/reopen transaction after all old mandatory work, in both production public render and the genuine Source/Bytes removal helper. F381 owns selected modern transport inside its existing importer. Old parse/import/allocation/callback/writer/reopen errors still win before F407's new template-prefixed refusal. Some and Bytes keep their actual operation, lineage, source selection and work without new allowance. General/Python insert_document and rich modern positive promises, General111 admission, numeric/opaque maps and all installed/LOCAL/final gates remain unchanged.

The exact common private reader contract is the reviewed F407 revision2 at7379f273: the graph's selected Option is a logical projection, Some suppresses internal marker inventory, None retains old strict behavior, and both consumers reject selected/unselected paragraph/parent/durable ownership ambiguity. F407 separately owns before/final physical counts and affected closure. F381's Some import call neither supplies those counts nor becomes the finalizer. Either integration order must reconcile actual available comments.rs hunks and qualify both consumers, without duplicate grammar, an assumed pending provider or an invented formal dependency cycle. F378 remains the only formal edge in this plan.

The source-feasible public affected-success domain is a separately authored conditional-removal input, not repeated-copy success on the Q1603 bank. Author main body items in this exact order: an own-paragraph `{% if enabled %}` marker, a paragraph containing the sole qualified rangeStart0 and rangeEnd0 around ordinary text, an own-paragraph `{% endif %}` marker, and a surviving paragraph with the sole qualified commentReference0 outside the conditional. Keep the genuine preauthored Header reply1 parented to root0, its original physical markers/payload/relationship and the qualified definitions/modern metadata. Fix this topology before any render or output. Original root0 counts are111, disabled conditional yields001, enabled conditional yields111. Both are coherent under the existing ordinary ownership law. This is not an added rescue anchor: the separate input has exactly one reference from initial authoring, and the Q1603 input is untouched.

Source closure: template.rs4241-4281 requires control syntax on its own paragraph, parse_block_level4333 constructs If independently of For, evaluate_program_blocks1443 omits its disabled body, and replay_program_blocks1739-1760 retains the actual outside Item. Only ExecutedBlock::Repeat at template.rs1953/2040 enters the fragment importer, so this conditional positive does not split a selected111 triple or widen General admission. Existing template_nonemitting_repeated_scalars_do_not_produce_text5715 demonstrates both public legacy and grammar1 conditional routes. comments.rs4495-4502 permits equal zero start/end with one reference, and an unanchored reply with parent0 remains nonroot. Finalizer proof must still detect the decreased components and validate retained ancestry. A valid scalar-only/no-removal control is separately required but is not this affected-success discriminator.

Prospective existing-carrier public cases use Document::render_template and render_template_versioned(...,1), plus the existing native formatter method with an optional persistent outside scalar for actual callback observation. Python uses the existing public render_template with legacy/default and grammar_version=1 on the exact same package. Freeze qualified physical111/001 counts, original Header parentage, complete modern rows and payload, immediate/reopened ownership and source/held/unselected bytes before OLD/FIXED. These are source-derived prospective cases, not a claimed fixture, admission or runtime result. No successful destructive public repeat is promised: original Q1603 repeats have the adopted final refusal contract. All actual first-copy allocation and copied modern-graph promises remain in their real rich/private importer domains.

The existing actual F381 repeated-append Source/Bytes helper is genuine private producer-lifecycle evidence: it retains original owners and tests current related Source reuse over two copies. It is not public render parity, does not remove the original template anchor and cannot replace F407's final boundary, the public T positives or the original-bank refusal. Q1615's actual OLD Source constructor/imported.source Some passed before its unnecessary late-publication counter failed. Corrected nonvacuous Header and current modern execution remain separately pending until actual observations qualify them.

## Test matrix

Use one proposed aggregate in existing document.rs cfg(test), selector
`document::tests::f381_selected_modern_comment_transport`. Its exact28named
rows below form the finite local roster. Freeze actual inputs/calls/expected
identity vectors and positive membership before product Source repair.

| Labels | Bounded setup and deciding observation |
|---|---|
| G-DEFAULT, G-RELOCATED, G-RENAME | Full111 root, ordinary and relocated implicit targets, reuse_equivalent and rename_all policies. Exact paragraph/durable graph and selected opaque entry attrs/children |
| L-ZERO, L-LEGACY, L-IDS, L-MANY | Zero selection makes no modern parts, legacy absence preserved, valid Ids-only graph, two selected threads plus one unselected thread. Exact row sets and source order |
| C-PARA, C-DURABLE, C-CASE, C-BOUNDARY | Host paragraph/durable collisions, noncollision partner, mixed-case keys, zero/FFFFFFFF source values. Qualify allocator max+1 and first-free fallback using small occupied sets with MAX present, no fabricated full-space exhaustion |
| U-FRESH, U-APPEND, U-ROOT-REFUSE | New modern containers preserve source root/entry unknown payload. Existing opaque host container with clean source appends only selected rows. Unequal opaque source envelope refuses with full state unchanged |
| R-SEPARATE, R-SECTIONS, R-REGIONS | Two independent records, two combined section records, two nested-region occurrences, reply graph and complete own modern maps in every output |
| T-LEGACY-0, T-LEGACY-1, T-LEGACY-2, T-GRAMMAR1, T-FORMATTER | Original Q1603 inputs retain their exact historical results. Proposed fixed consumer expects final F407 atomic refusal whenever root0 loses its last anchor with original rows0/1/2 and reply1 retained. Allocation-prefix, first-copy and callback observations remain, without successful-publication credit. Distinct purpose-built conditional111->001 public positives remain separately due, not an unproved repeated-public-success promise |
| S-SOME, S-NONE | Actual Source and actual Bytes operands, selected owner and completed maps remain. Same original orphaning input requires proposed final F407 refusal after the genuine import/preparation prefix, without Source invention or mode substitution. Q1615 OLD SourceSome passed before the unsupported late-counter premise, corrected Header/current modern runtime remains due. Repeated-append private lifecycle control is separate from public render parity |
| X-ALIASES | Alias/namespace-closure and foreign same-local attributes, same literal rId in distinct owners. Only qualified owned identity attributes patched, actual row-part resources follow their own .rels |
| E-LINKAGE, E-OWNER, E-OLD-FIRST | Independently invalid/duplicate durable, absent terminal linkage/parent cycle. Missing/duplicate/external implicit owner relationship. Old bookmark/ordinary parent failure versus new modern failure. Actual first cause and entire state |

The28labels are membership, not28tests or observed passes. E-OWNER includes
a genuine late checked relationship/part allocation or publication failure after
earlier ordinary allocations, preserving candidate/identifier/live-state snapshots.
No compile/setup/preflight failure can stand in for the semantic omission in G.
L-MANY includes commentsExtended replies using the actual accepted parent law.
Malformed source controls must first qualify actual predecessor admission/error,
then assert the chosen new unsupported behavior without claiming it already
refused. Do not simplify away a root/owner failure to obtain a green row.

For successful outputs, saved/reopened validate_comment_ownership proves the package graph at its
actual relationship-resolved owner. For the proposed final T/S refusal, assert complete
original receiver/held custody and its saved/reopened graph, not a committed refused candidate. Also compare complete selected and unselected
row sets, raw payload and exact imported comment/paragraph/durable maps. A
validator pass without preserved modern rows is insufficient. Reopen is not
native Word/schema compatibility or held alias evidence.

## Test plan

The one test gate is **regression**. Existing document.rs/comments.rs lib tests,
existing regression_test.rs and test_core.py are the carriers. No new test file,
shipping file or integration binary.

| Timing | Category | Bounded work | Evidence |
|---|---|---|---|
| Tests-only predecessor | regression | New exact28row aggregate on actual integrated F378 provider Base | Real full111 admission and silent modern loss, actual setup/refusal classification and complete artifact/source/log identity |
| Local fixed | regression | Same aggregate and affected existing relocated removal/REF-f/comment publication controls, with the separately adopted F407 T/S consumer bank | Each qualified row matches its success or exact final refusal contract. Original51 is interim only until the changed bank and real F407 guard exist. Selective removal/last-paragraph publication policy unchanged |
| Local fixed | regression | Sequential meaningful compiled Source-restored mutants | Skip Ids/extensible copy, wrong paragraph/durable map, cascade IDs, global filename/rId lookup, lose unknown payload, replace old root/first error or early commit. Actual named semantic assertion failure, not compile/setup kill |
| Installed binding | regression | Proposed `test_fragment_selected_modern_comment_metadata` in existing test_core.py | Same frozen General source, real insert_document, installed extension/interpreter identity, complete parts and held/fresh/refusal state |
| Scoped | workflow | `/verify --scoped F-X381`, HLD/prose/drift, actual independent microscope until0D0S0N | Exact restored Source, normal prepare/integrate, no design-stage completion |
| Final integrated union | qualification | Full original comment/F316/F318/F319/fragment controls, SDK3.0.1 Office2019/2021 MaxErrors0 and Word16.115, installed Python versions/typing/WASM | Real modern metadata native/application/binding outcomes, not inferred from XML |
| Final integrated union | qualification | Source/Field/resource/performance, hash49/seven samples, F286 NativeAll/PythonAll/quiet final RSS timing, authorized CI, three-host SemVer/F321, full verify/review | All original acceptance and budgets retained |

No execution is authorized here. Later Rust1.97.1, locked/offline/jobs2 and
RUST_MIN_STACK8388608 use an exclusive per-tree target and bounded background
logs under actual Source/compiler grants. No tests/policy/compiler overlap,
target reuse, quota increase or hash-baseline re-record. INT runs prescribed
256tests/2skips policy after real metadata status transitions.

## Rejected alternatives

- Drop modern parts or globally refuse modern metadata. The existing shared transport promises selected companion closure.
- Adopt F374 Native refusal as General policy. It is a different caller contract.
- Rebuild paragraph maps from ordinals or run comment import twice. Only the actual allocator result has authority.
- Copy entire modern parts over host containers or scan package filenames. This loses unrelated owners or uses the wrong relationship authority.
- Rewrite every ID-looking opaque string or reinterpret unsupported root metadata. Preserve actual qualified owned payload, refuse an unproved merge.
- Extend a general schema/Source framework or relax existing comment editing laws. Existing finite ownership and row-span mechanisms suffice.

## HLD impact

- `docs/hld/03-architecture.md`: selected modern ownership transport and actual F378 allocator-result consumption.
- `docs/hld/04-opc-and-packaging.md`: direct selected modern rows, unknown payload/root merge boundary and atomic actual owner publication.
- `docs/hld/10-bindings-spec.md`: shared General/Python/rich/template modern closure and precise unsupported/first-error behavior, unchanged APIs.
- `docs/hld/12-testing-strategy.md`: exact28row old/fixed/installed discrimination and final modern schema/application/Source qualification.
- `docs/hld/14-development-backlog.md`: F381/F378 provider contract and current finite intent, no premature history/completion entry.

Implement these intent changes before verification/completion.

## Risk routing

- Shared semantic behavior/current projections: composition guidance, actual source-owner/comment/para/durable maps and same-input consumer lifecycle.
- Parser/serializer/relocation: HLD04/06 qualified direct row grammar, real namespace scope and unknown payload, original schema sequence and final native oracle.
- Compatibility/order/empty/versioned grammar: legacy absence, modern Ids-only/full,0/1/many threads/copies, explicit unsupported roots and unchanged mandatory first errors.
- Source/resource/PyO3: actual Some/None reads and publication, no new role/credit, installed artifact/typing and final WASM/SemVer with standard binding exclusions.
- Provider/evidence adoption: approved actual LOCAL provider checkpoint/integrated ancestor and policy on real status changes.

No new public API, font/layout work, feature flag, numeric conversion, modern
schema framework or performance allowance. Final riders add obligations and
do not replace existing Source/resource thresholds or local regression.

## Hash harness

Expected unchanged for all49baselines and seven samples. Selected modern
transport is a separately labelled reviewed behavioral delta. Unexpected hash
change blocks completion. Never re-record baselines.

## Implementation checklist

- [x] Root reconciles concrete F378 map/roster contract and edge, independent closure and topological approval.
- [x] Actual approved F378 LOCAL completed/integrated ancestor and current pins acknowledged before claim.
- [x] Freeze28rows, exact modern source/owner graph and actual tests-only predecessor admission/first cause.
- [x] Consume one actual allocator result, select/patch qualified modern rows and safely append/create actual owned parts.
- [x] Prove unknown payload, old root/rows, original Source/errors/identifiers and live state preserved on success/refusal.
- [x] Obtain Root adoption and different changed-contract assessment of the coupled F407 T/S amendment, then author/qualify its real consumer bank and guard. Preserve original51 as historical/interim, no final T/S GREEN from unchanged expectations or private repeated-append evidence.
- [x] Execute fixed/mutants/installed/scoped HLD gates and independent microscope until clean. Prepare is separately authorized, integration remains pending.
- [ ] Keep final schema/Word/runtime/Source/resource/hash/CI/SemVer/F286 acceptance pending until actually performed.

## Open questions

| ID | Scope | Recommended resolution/disposition |
|---|---|---|
| Q-S961-INT-1617 / Q-S961-INT-1625 | A5 T/S and shared reader, coupled F407 | Root has adopted the policy direction and requested this exact crosswalk. Affected amendment remains pending Root final adoption and different changed-contract review. Original51 stays historical/interim, source-feasible conditional111->001 positive literals/runtime and actual F407 guard/consumer bank remain due. No new Source/code authority or formal cycle |
| Q-S961-INT-120 | All A-IDs, F378 provider | Adopt selected modern row transport with the actual single-allocation comment/paragraph result, deterministic durable collision map and the explicit unsupported root-envelope/ownership boundaries above. Root adopted the concrete F378 edge and will reconcile its sole provider contract before approval. This plan requires actual independent review and grants no Source/status credit |

No product choice is deferred to the absent user. Actual fixture admission,
Source reachability, predecessor errors and final application behavior remain
unperformed qualification. If existing facts contradict this bounded mechanism,
revise this sole plan under INT rather than silently weaken the roster or
record an invented success. This author draft is not independent approval.

## INT topological contract approval

INT adopts Q-S961-INT-120 under the standing user ruling and approves this
contract after full closure and independent contract pass1
`58d8351234eb24cfbb2fe20d6cb2441b59db1337e4f7aa91ac7d7d97267fde58`,
0defects/0smells/0nitpicks. Reviewed preapproval plan SHA256 is
`9de90798065d3ce11fcc107bf42670093e83bb6b1ff6c3885681cc91fdd8b670`.
F378 is now contract-approved at
`4017ed3e0f7a3eb32f1b99eeb70026bd8c204d92b2fee686b1ec902c050132f2`,
with its actual allocator result, unchanged ordinary map spellings and genuine
LOCAL barrier adopted. Earlier draft/provider-pending statements record their
preparation time. This final disposition controls readiness. The modern
transport mechanism,28row contract, atomic root-envelope refusal, Source work
and all local/final evidence remain unchanged. Implementation still requires
actual completed LOCAL, scoped evidence, clean independent microscope and an
integrated F378 ancestor. No F380 dependency, Source fix, RED/GREEN or provider
completion is inferred. Shared-file writers remain exclusive.


## INT adoption of the coupled A5 amendment, 2026-11-30

Q1634 and the coupled Q1617/Q1625 mechanism are adopted after independent F407 contract pass3 reports0defects,0smells and0nitpicks. This adoption supersedes the preceding proposal and pending-adoption wording. Original destructive T/S inputs require final atomic refusal when retained root ownership would be lost. The separately authored conditional111to001 affected-success topology and enabled111 partner retain genuine public success coverage. Private repeated append proves importer lifecycle only. All existing General, Python and rich modern transport, exact original-bank custody, installed LOCAL, Source and final acceptance obligations remain. F407 is an approved contract with implementation still pending, not an available provider. The active F381 owner must acknowledge this canonical revision and its limited affected-consumer scope before continuing.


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


## Current local readiness and sprint-final-acceptance preparation

This current readiness paragraph supersedes historical draft, Source10 and unexecuted-at-design wording only for the implementation/local gate. The approved normative selected transport, coupled F407 finalizer and selection-role contracts remain unchanged. Status stays approved. No provider completion, final acceptance, integration or delivery status is claimed. Historical worker1673 and canonicalb98 beforeimages are retained in Root F-X381-prepare1-20261130. Worker adopts the sole current canonicalb98 mechanism with these factual local readiness/checklist updates, not an older plan or second tracker.

The feature is implemented on actual claim Baseac8, with completed F378 provider0b79 in its ancestry. Actual OLD Native2af63 gave genuine publicOk then missing modern rows. Current Source12 Native2857f15 passed12bodies and all51 cases, installed314ebe4 passed8cases with16criticalmemberagreement, all14 source-restored compiled alternatives produced independently dispositioned named semantic failures, and fresh finalGOOD72 84991263 passed all3bodies/all51 on actual artifact0973d0ee. No arbitrary101 or unvisited tail is credited. Source13 changes only three equivalent test-only let-chains, production and predicates unchanged, qualified by workingpass3 29ceb6a3 with fullworkingpass2 302dd213 applicability. Actual Source13 scoped63 090e8431 passedFMT/strictClippy/PROSE/ADAPTERS with fullguards. Root independent scoped evidence confirms the local implementation gate for preparation/integration as reviewed, not final completion. These old binaries retain their own source epochs, not Source13 build identity.

All five current-intent HLD files were implemented and reviewed, with no source/HLD changes after verification. Existing progress preserves all failed epochs and actual source/applicability. Prepare uses the sprint-final-acceptance checkpoint, ownercodex, known implementation Head plus a handoff-only successor commit, actual handoff validation and cheap prose/diff checks. Root retains sole ownership of shared delivery records, integration and status policy.

- [x] Accept the validated handoff and reconcile batch integration source as reviewed, with all final rider debt retained.
- [ ] Execute actual final comment/F316/F318/F319/fragment acceptance, SDK3.0.1 Office2019/2021 MaxErrors0 and Word16.115.
- [ ] Execute Source/Field/resource/performance/growth/RSS, F286 NativeAll/PythonAll/quiet timing and installed versions/typing acceptance.
- [ ] Execute expected unchanged49baselines/sevensamples, compatibility/WASM/package/authorizedCI/three-hostSemVer/F321 and finalfullverify/sprintreview.

No hash baseline was recorded. Intentional selected modern metadata preservation and coupled destructive-template ownership refusal are declared behavior changes, with successful domains preserved and exact old-first/atomicity controls retained. All49baseline/sevensample expectations remain unchanged until the actual final integrated harness.


## Root batch integration checkpoint

Independent integration pass1 is clean. Actual canonical Root finite14 passed CHECK, fresh LIB, all five exact catalogues and bodies, including all51 complete original cases, role/work and retained F407 controls. This source commit adopts the validated worker implementation as reviewed with its approved local evidence. INT records the actual integration commit in the existing sprint run state after creating this source commit. Final acceptance, delivery ledgers and formal provider completion remain pending. The plan stays approved and every named final rider remains due.
