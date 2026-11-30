# F-X333, Credit template range header copies in the scoped Field work ledger

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329, F-X353
**Test gate**: regression

**Design closure**: the restored canonical consumer contract has an independent clean assessment, with later selected Q560 producer-classification work and Q1667 current-caller reconciliation requiring affected review. F353 is still draft and pending, and its complete producer coverage is not closed. This consumer is not approval-ready. Source qualification, actual provider completion and all final acceptance remain unperformed. This is the ONE canonical F333 plan. Historical HOME draft8922b340 and partial review7c27342b are immutable evidence, not a second active plan or an approved implementation.

## Problem

Copied header/footer scalar-plus-Field cases retain F329's interim atomic refusal at crates/rdocx/src/template.rs:3091. The former provider copied an interval by byte search and pooled its credit per part. It cannot guarantee exact source image, physical reference slot, actual materialization uniqueness or ownership of the later debit. F353 owns that provider repair. F333 must adopt its real producer/copy/activation interfaces in the existing Native pipeline without narrowing any copied-story render promise.

The actual first copied-note composition at document.rs:41946 precedes the wrapper rewrite at field.rs:8129, so a later producer cannot retroactively fund that first copy. The fragment loader also catches every old source_notes failure at document.rs:30314. New metadata must have the selected separate typed channel, preserving old fallback instead of swallowing it or guessing its class from an I/O kind.

## Spec reference

- docs/hld/04-opc-and-packaging.md, staged rich/template fragment transaction and shared expansion identity allocation at lines2188 through2252, plus retained completion affected-source accounting and synchronous current/frozen correspondence at lines2910 through2955.
- docs/hld/10-bindings-spec.md, Native template grammar/public routes and formatter identity at lines2959 through3025, Rust opaque operation/current/source roles at lines5700 through5800, and existing Python dict/optional grammar dispatch.
- docs/hld/14-development-backlog.md, F-X333 at line9582, exact S size, F329/F353 dependencies and regression gate. F331 precedes F333 and is already integrated, not a new incomplete provider.
- Current canonical Native document.rs/field.rs/template.rs at HEAD2e9bbe80838a1dde35ec82f78f3187d45359286f. Supporting current consumer packet b3939103 and its independent pass1 bind the actual source/caller facts. No historical runner is adopted.

## Approach

F333 changes only existing Native document.rs, field.rs and template.rs, tests in existing entrypoints and the HLD impact below. F353 owns seven selected additive lower callables after Q560, plus its existing core capture generic, exact per-key materialization/demand and G3/G4. The earlier governing provider image d259dee443a090d2289f9b60da0f9d30390835a2eab7304f15a6cdb93c471037 is historical. The current-source checkpoint below binds its actual sole draft successor and the remaining producer closure. These are proposed contracts until implemented, not available methods inferred from prototypes.

The next seven sections are the current concrete consumer contract. Q432 and Q433 replace their earlier supporting proposal's unadopted choices. Names of new private structures/helpers are proposed substantive data/operations in the existing files. No source implementation, hidden public call, second design or claimed runtime is implied.

## 1. First copied note selection and actual retained binding

Current actual first selection is fragment_note_dependency_in ND:41911. It resolves note_story, story_source_and_owner and story_namespace_scope_at before the composition at :41946. That composition precedes close_source_namespaces, Arc wrapping, repeat_source and finish_source. Supplying roots only at NF:8129 is too late to seed that first actual copied interval. Preserve the complete original story/scope/part/range error schedule.

At successful scoped footnote refresh ND:33282, the actual source_notes result becomes installed self.footnotes Arc and the actual Source returns to the related entry. Recommend the following concrete Native-private existing-entry shape:

```rust
struct TemplateRelatedSource {
    package: Arc<Vec<u8>>,
    source: Arc<ScopedWordSource>,
    retained_notes: Option<RetainedNoteBinding>,
}
struct RetainedNoteBinding {
    notes: Weak<CT_Footnotes>,
    package: Weak<Vec<u8>>,
    source: Weak<ScopedWordSource>,
    direct_fields: Vec<DirectNoteFieldLocation>,
}
struct DirectNoteFieldLocation {
    note: usize,
    paragraph: usize,
    run: usize,
    content: usize,
}
```

These are proposed private types in existing Native code, not current or public types. The binding holds no strong notes/FieldSource/model graph. A direct location is the single direct-Run case of an accepted physical address, not a fabricated AcceptedRunPath. Enumerate actual installed notes/paragraphs/direct runs/content and retain direct Field references only through those current physical slots. Lower validates accepted supported root/image/facts eligibility, so offering a reference cannot make a deleted/wrapped/unproved Field eligible. Do not traverse private lower slots or construct AcceptedRunPath's private segments. Broader accepted paths remain a separately reduced domain if a required positive actually needs them. Direct R1/R2 and actual projection controls must demonstrate this subset qualifies, not all become Unknown.

This fixed direct locator avoids allocating a new accepted_run_paths Vec simply to collect this finite subset. All new locator/index/reference Vec growth uses checked lengths/element widths/isize and actual try_reserve_exact before each needed growth under the F353 policy. Store no Field clone or previous-generation list. Locations are lookup only under the exact installed model/package/Source join. No note ID or ordinal creates authority.

At ND:41946 validate all three binding Weak identities against the CURRENT actual self.footnotes Arc, actual package get_part_shared Arc and stored parent Source Arc using Weak::ptr_eq with downgrades. Do not upgrade an old model into the alleged current model. Resolve physical locations against the actual immutable installed generation into a bounded temporary Vec<&Field>. Hold those real borrows through the synchronous call:

```rust
operation.compose_sources_with_retained_note_fields(
    &[(Some(parent), owner.full.clone(), &[])],
    Some((parent, retained_fields.as_slice())),
)
```

This replaces the ONE existing composition, not an extra warmup. Lower actual collector identity and source-local intersection decide which offered root bytes were really selected. It may receive all supported bound roots in that part. No extra XML scanner/parser/writer or whole-byte copy is introduced. No parent-mask, equality search or locator manufactures an initial image. Keep the original close/repeat/finish sequence after the successful call and forward the actual annotated selected Source through NF:6189 into NF:8129.

Missing/stale/foreign OPTIONAL binding supplies no added relation and uses the ordinary existing composition behavior, without a new mismatch refusal. Actual locator allocation/geometry failure is Pending, not absence. Required supported R1/R2 must retain real qualifying bindings. If absent binding or unsupported scope causes a required nonzero-credit positive to fail, return that exact row to design. Do not call another reader, refresh or writer solely to manufacture credit.

## 2. Binding birth, invalidation and caller census

| Actual site | Proposed duty |
|---|---|
| TemplateMainSources default/related ND:11029 | Replace related tuple with concrete entry, default no binding. Same stored package/Source identities keep ordinary related_source policy |
| put_related_source ND:11083 | Generic new/replaced Source entry starts without a note binding. A substantive private note-specific insertion accepts the actual just-installed notes Arc at successful refresh, stages locations and stores its exact binding |
| refresh_related_story_caches_in ND:33272 | Birth only after successful actual source_notes and installing its real Arc. Failed/unscoped readers get no new binding. Replaced model/package/Source drops the old binding |
| from_fragment_read ND:11105, actual importer NF:5879 | Receive the actual &Arc<CT_Footnotes>, not merely &CT_Footnotes, and carry only a proved loader-success association for those exact package/Source/model Arcs. The actual scoped loader at ND:30314 has an explicit success versus malformed-empty fallback. Never stamp a fallback or unrelated model from nonempty bytes alone |
| take_related_source ND:11186 | Removing the entry consumes/drops its binding. A successful later refresh may birth a NEW actual generation. Returning Source alone does not preserve model custody |
| fragment handoff/source constructors | Transfer an existing binding only with all actual model/package/Source Arcs and successful generation. Existing constructors without that proof use None, not a fabricated read-history token |
| template_note_identities ND:53776 | Its temporary source_notes model is NOT the installed self.footnotes. Do not bind it or replace the current owner solely to get credit |
| other successful model installs ND:18089/:32831/:42185 and package publication | Retire stale entry unless that exact existing producer supplies the real new installed pair. No implicit COW lineage from the old generation |
| field preparation/COW | A changed installed notes Arc invalidates the old triple. R2 rebinds only at its genuine existing successful refresh. No extra refresh, strong old snapshot or equal-model transfer |

The loader success observation must originate at the actual source_notes success branch and survive to the real installed notes Arc. If current private loader return organization cannot supply it, factor that SAME existing branch/installation handback in document.rs. Do not invent a post-hoc public token, latest-read query or second parse. It is a concrete private caller obligation, not an already implemented proof.

fragment_note_dependency_in currently receives &TemplateMainSources. For new Native Pending storage, propose its scoped parameter receive &mut TemplateMainSources, adapting the actual Some caller at NF:6189 from fragment_sources.as_ref to as_mut. Ordinary callers keep None. End entry/model borrows before recording pending and reborrow the actual parent for the old path. This is a crate-private signature change, not new lower/public API. Actual borrow feasibility and every existing test constructor remain source qualification.

## 3. Shared semantic selection and exact physical recipe

Keep body_identity_values NF:15232 and body_identity_edits NF:15736 as the actual Native event schedules. Identity validation precedes reference work at each old event. Preserve selected attribute iteration/UTF-8/entity errors, Simple changed-target span predicate and exact old Error::Other payload. Inventory Text decodes before the collecting-frame check, remap Text only inside it, and their CData guards remain distinct. Ordinary hyperlink anchors remain Native with relationship-id exclusion and map-presence span checks even for same-name mappings. No general Field/parser admission is broadened.

Native inventory calls F353 bookmark_reference_instruction_target at the old field-name insertion points. The one lower lexer/selector owns REF/PAGEREF/NOTEREF/GOTOBUTTON, TOC/INDEX b, XE r and reviewed F360 HYPERLINK option/filename/UNC semantics. Native does not retain a fallback selector. Unsupported or ambiguous instructions remain opaque Option None. Tooltip/display/cache strings are not reference operands.

For remap, keep the old event walk and validate references in place, then obtain actual Field-only edits from bookmark_reference_edits after that old walk succeeds. A private BodyIdentityEditPlan can retain native identity/anchor edits separately from lower Field recipe edits. Its merged sorted view serves ordinary existing callers, while its non-Field edits serve consuming Source rewrite. This is substantive old validation plus two real edit consumers, not a new decoder or forwarding layer. The shared provider recipe may be recomputed by the consuming authority path as already disclosed in the selected Native schedule contract. Count both scans/storage, never claim free work.

No-edit and same-name behavior stays based on actual edit vectors, not comparing output bytes or Source addresses. Only real changed Field targets produce nonempty Field recipes. Preserve every actual body_identity_edits consumer, old clipping/reverse-apply/no-op check and error conversion. The earlier seven-site list NF:6872/6905/6943/7848/8134/15728/15876 is historical. Q1667 below binds the current nine real production consumers and their distinct ordinary versus consumed-recipe dispositions. No obsolete whole joined instruction replacement remains in Native. Split Text/GeneralRef/CData targets use physical atoms and keep empty containers, nested boundaries and unrelated lexical bytes.

## 4. Consuming rewrite at real allocation

allocate_copied_story NF:7696 returns the real BodyIdentityRemap created by allocator state and existing reserved IDs. Use its actual BTreeMap bookmark_names, not copied_story_renames pairing names by position or a raw search for a claimed interval. The existing import/destination allocation records at ND:54041 and NT:2957 retain source/destination provenance. Generated destination names never create Original authority.

At NF:8129 keep the actual prefix/copied-middle/suffix wrapper composition and its old errors FIRST. Keep the full Native event validation and real edit/no-edit decision next. If edits are empty, preserve the current immediate return, with no new consuming rewrite or crop/repeat. Otherwise call exactly one provider rewrite_reference_source consuming the actual wrapped Source, its real rename map and only the non-Field identity/anchor edits. Do not supply already computed Field edits again as other_edits. Lower recomputes/verifies its one semantic physical recipe against that actual annotated Source and owns the one fresh destination transaction. No XML search, name ordinal, counter-only copy receipt or retrospective credit call qualifies it.

Then retain actual crop composition, repeat_source, finish_source and source replacement NF:8143 through :8154. Wrapper, rewrite, crop, namespace and later transport remain distinct real producers/copies. Native adds no blanket credit after the story-import drawing loop. It never counts a function call, preparation, same-name request, final catalog or destination name as an earning event. F353's actual reserved/materialized destination and complete exclusive image determine G, exact demand determines C, and residual is B+G-C. Actual intermediate/pruned qualified buffers retain their once-earned disposition, abandoned/failed/prepared/no-copy paths do not earn. Old repeat/cache materializations stay real paid work with no extra Native grant call.

The bytes-only/legacy import arm at ND:54158 stays in scope. Unscoped bytes get no invented Source or producer relation. Every mandatory legacy render still must pass through its actual available scoped producer where required, or succeed using genuine base work. If a required bytes-only note/import needs nonzero new entitlement with no current supported producer, that is a specific unresolved consumer custody gate, not an all-Unknown pass or permission to reinterpret the fixture.

## 5. Exact expanded-original activation

Use the real allocation provenance, not current.part. NT:2910 seeds original program associations, and :2960 through :2989 follows actual source/destination allocation records, including nested copies. Expanded binding resolution at :3163 already chooses the actual original program/execution or a copied program. Retain its checked original provenance through copy_bindings so both branches can resolve the genuine frozen original part.

After that real resolution and BEFORE this owner's formatting/replay/publication, call enter_template_story(Some(actual_original_part)). Unknown/generated/unbound original selects None. Clear with enter_template_story(None) after the normal owner boundary, including a no-change publication. An error abandons the existing private candidate and operation. Do not add a public RAII token or an independent authoritative Native active-part state. The setter only filters exact-key spending under the provider's one normalized ledger. It never grants, parses or enrolls input.

Place no implicit activation around structural work or unrelated imports. A genuinely new structural earning copy is still qualified by the provider independently of the spending filter. A generated nested story does not become a new original through its name or ancestor chain. Actual copied-owner lookup and note ID maps determine callback/provenance only, not Field ownership. All malformed/missing allocation provenance errors remain before activation, not converted to an empty original.

## 6. Selected public-provider and typed receiver boundaries

There is no hidden cross-crate Pending join. Under the adopted Q560 signatures, retained-note composition, consuming reference rewrite and classified repeat return Result<Result<ScopedWordSource>>. Outer Err is ordinary or selected new metadata failure. Only the actual producer-classified normalized-work refusal is Ok(Err(old_error)), and completed Source is Ok(Ok(source)). No temporary Source plus Pending is returned. If the lower public root returns metadata Err, Native cannot continue later old work from a Source it never received. Retrying ordinary composition would duplicate old reservation/spend. No extra public carrier, error payload, second writer, decoder or retry is proposed.

Q432 selects the smallest callable boundary: each new public provider call completes its entire reachable old lower owner first, retaining old Source/map/range/sticky/admission/work and old I/O failures. Its new Allocation/Size error may then precede unvisited later Native operations. Preserve all old-versus-old ordering. This explicit selection is separate from the registry getter exception and is not a universal whole-Native-old-error promise. Supporting consumer pass1 assessed Q432, while this restored canonical draft still needs independent review and provider contract readiness.

| Actual call boundary | Old work/errors that still precede its metadata result | Later Native work that may be unvisited on new Err |
|---|---|---|
| First note composition ND:41946 | Actual note story/owner/scope and complete lower composition's old checks/reservation/refusal | close_source_namespaces, repeat/finish at :41949 onward, later dependency/import/identity operations, callback and publication |
| Consuming rewrite at NF:8134 after old Native validation | Existing wrapper composition, old Native event walk, provider's complete old assembly/admission/demand and actual selected transaction errors | Crop composition, repeat/finish and Source replacement at :8143 onward, later parser/owner binding, formatter and publication |
| Lower physical recipe after Native old event success | All existing Native XML/identity/reference errors at their original event positions | Later actual edit application/admission/copy and higher caller errors, with new lower errors kept Error::Oxml rather than flattened to old Other |

An old generic writer I/O failure reached INSIDE the actual lower owner wins over its new metadata Pending. An I/O error from a later unvisited Native producer is not preflighted to simulate priority. Payload-free new Io(OutOfMemory/InvalidData) is not relabeled as the historical normalized-work refusal. Qualifying G4 failure commits no new grants/debits/input/emitted transaction deltas. Its separately adopted pending old-only route can retain actual old spend before metadata refusal. No Native rollback/retry or larger allowance is introduced, and prior genuine materializations keep their provider disposition.

Q432 supplies that boundary choice. A different cross-crate continuation would require a separate design revision. No private lower method, hidden Source/Pending return or retry is implied.

The existing fragment loader is a distinct exact receiver frontier: ND:30314 catches every source_notes Err and substitutes Default after its old reserve_template_text_copy(0) check. Its old reader errors/fallback must remain, but a new producer-metadata failure cannot silently become an unbound empty note model. No finite proof here excludes matching old Io kinds. Do not classify new metadata by old Result's Io kind or message, and do not allocate a private error marker after OOM.

Q433 selects the following typed receiver as the sixth additive lower callable. It remains a design signature, not an available canonical API:

```rust
impl ScopedWordOperation<'_> {
    pub fn source_notes_with_producer_metadata(
        &mut self, source: &ScopedWordSource,
    ) -> Result<(crate::footnotes::CT_Footnotes, Result<()>)>;
}
```

The outer Result contains only the complete old source_notes Result, including old I/O errors. Inner Result carries ONLY the new producer-metadata disposition after old success, using the existing OxmlError payload-free mapping. No public frame, failure enum, token, Source/Pending carrier or allocation marker is added. The old and new readers share ONE substantive actual read/registration/install body. No second parse, extra model or normalization occurs. The existing source_notes adapter can keep its selected public-root finalization, while this receiver-specific entry returns the actual old successful model and separately typed metadata result. Q433 explicitly selects this public signature and typed channel. Governing F353 d259dee4 includes it. HLD/API/SemVer and actual source qualification remain due.

For this loader, outer Err follows EXACTLY the old zero-text-check/Default path. Outer Ok installs the SAME actual notes returned by that call, regardless of inner metadata status, while staging inner failure in the actual Native call owner and withholding any successful new producer-qualified binding when Pending. The model is the real ordinary read result, not a warmup or graph retained solely for credit. Typed inner failure can be merged as metadata without reclassifying any old I/O error. Old registry/read-fact/parser partial effects remain exact, and no qualified Read row is published from Pending.

A concrete Native-private optional output borrow on the existing ScopedDocumentRead can carry actual note-read completion/pending from this loader to its immediate fragment caller. That caller already creates the scoped loader at NF:5860 and receives the actual Document. It then stages the binding from the real installed fragment.footnotes Arc in from_fragment_read NF:5879. The private output contains only this actual call's success/source/package identity and metadata scalar, not a model clone or a public attachable token. Other constructors pass None and keep their existing path. Exact borrow/constructor scope must be qualified in existing Native files. No pending data is silently stored in an unrelated Source or inferred from a nonempty fallback model.

Q433 chooses the typed channel, and the bounded supporting consumer review assessed it. No old-I/O classifier proof is claimed or required by this selection. The restored canonical plan still requires its own independent assessment, exact source/borrow qualification and provider readiness. No hidden handback, retry or whole-Native continuation through an Err-only Source result is claimed.

## 7. Native-only metadata and public named refusal

New Native locator/reference storage can use an owned private Allocation/Size scalar in TemplateMainSources, with Size dominance. It is not a second ledger, lower frame, TLS or public Source carrier. On actual storage failure retain pending, stop disposable metadata construction and run the old unqualified Native path. Do not silently treat it as stale/unsupported. Private fragment Sources hand their scalar back to the actual evaluation.sources before drop on BOTH old outcomes. Actual existing old Err wins. A successful complete Native render selects its Native metadata failure after all old fallible work and BEFORE commit_template. The old no-change return selects it at that actual completion too. Candidate/package publication must not occur after this pending failure. Actual callback effects already reached are not rolled back.

Q-S961-INT-560 withdraws the proposed public render-entry error classifier. Equal error variants/text can originate from a user callback, so the historical named refusal requires an actual producer-classified operation boundary. The shared typed repeat proposal below covers only its identified call, not all writer/refusal paths. Preserve unrelated and callback errors unchanged, all original named-refusal obligations and the remaining producer inventory. Public error behavior and hidden lower APIs still require HLD10/F321/three-host SemVer review. No patch-level compatibility classification is assumed.

Keep original public route/count/formatter/error/held-state promises and Python dispatch, with no added binding method. Exact required tests are the original A IDs and crosswalk. No current success or all-binary/oracle/resource/hash result is claimed.


## Concrete private receiver and callables

These are proposed Native-private additions in the existing document module, not new public APIs or available types. The state separates no observation, actual old fallback and actual successful returned-read provenance. Its incomplete bit remains after metadata delivery so draining an error cannot grant a binding.

```rust
#[derive(Default)]
enum ScopedNoteReadState {
    #[default]
    Unobserved,
    OldFallback,
    Read {
        package: Weak<Vec<u8>>,
        source: Weak<rdocx_oxml::document::ScopedWordSource>,
        producer_complete: bool,
    },
}
#[derive(Default)]
pub(crate) struct ScopedNoteReadCompletion {
    state: ScopedNoteReadState,
    metadata: Option<NativeProducerMetadataFailure>,
}
enum NativeProducerMetadataFailure { Allocation, Size }
```

Existing ScopedDocumentRead keeps its three lifetime parameters and gains the private field `note_read_output: Option<&'operation mut ScopedNoteReadCompletion>`. Only the actual successful typed note-read branch records Read, with actual matched package/Source handles and complete status from that call. Old outer Err records OldFallback and retains its existing zero-text/Default behavior. Other constructors use None. Existing Native document.rs literals and the actual field.rs:5864 constructor stay within the three-file scope.

```rust
impl TemplateMainSources {
    pub(crate) fn observe_note_read_metadata(
        &mut self, completion: &mut ScopedNoteReadCompletion,
    );
    pub(crate) fn from_fragment_read(
        package: &OpcPackage,
        main_part: &str,
        footnotes: &Arc<rdocx_oxml::footnotes::CT_Footnotes>,
        input: TemplateFragmentSources,
        note_read: ScopedNoteReadCompletion,
    ) -> Self;
}
pub(crate) fn named_ledger_refusal(error: Error) -> Error;
```

The observation is substantive delivery/merge before carrier loss. It does not change a pending Read into producer_complete. Match the known two-kind contract ONLY on the separately typed inner new-metadata channel, never an old I/O Result. Keep Source/package provenance from the actual loader and consume it only against the actual returned fragment's installed footnotes Arc and current package pair. No public or latest-read constructor supplies it.

At the actual fragment import, end the scoped loader borrow and observe this output into the actual evaluation.sources on BOTH outcomes before applying the unchanged invalid-document-fragment map/return. On success, pass the remaining completion to from_fragment_read. That constructor stages its actual direct locations only for a complete current reader/package/Source generation, retaining pending failure rather than inventing absence. Any metadata scalar is delivered into the actual enclosing Native owner before fragment sources drop, including error and no-change paths. Full source/borrow/lifetime qualification remains required.

The code above defines proposal shape, not an implementation strategy framework. Unknown metadata in the typed inner channel is a protocol violation to report at source qualification, never an old-error kind guess or silent success. The new lower method's implementation must prove that only its contracted Allocation/Size mapping reaches that channel.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Actual copied Source earns and spends only its own Field key | Native render_template, render_template_versioned and render_template_with_formatter | F353 actual compose/rewrite reserve/materialize transaction, real original activation | First copy, later/nested copy, formatting, saved parts, REF evaluation and reopen |
| First copied note has genuine current producer | fragment_note_dependency_in and from_fragment_read/refresh_related_story_caches_in | Exact installed model/package/Source Weak join and live physical fields | Initial read, preparation/COW, refresh, fragment handoff, copy and invalidation |
| Shared target and physical edits | body_identity_values, all seven body_identity_edits callers and consuming Source rewrite | One lower quote-aware selector/recipe, old Native event validation first | Collection, remapping, generated reference image and ordinary application |
| Public lower errors have their actual owner | New compose/rewrite/recipe and typed note reader | Q432 lower old Result first, Q433 old outer versus new inner metadata | Old Err, old success/new Pending, complete Native candidate and precommit |
| Named normalized-work refusal | The three Native render entries | Exact existing budget cause only, unrelated errors unchanged | Public returned Error and unchanged caller/package/held state |
| Existing Python dispatch | rdocx-py/src/document.rs:13818 render_template(data, *, grammar_version=None) | Dict conversion, None legacy/1 grammar1, actual Native path and existing template_render_pyerr | Held/fresh snapshots, count, serialization, prepare/commit and error conversion |
| Unaffected interfaces | WASM/CLI have no new template entry, Python has no formatter callback | No new binding/stub or data/units/defaults | Existing output preservation and final union |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Public Native render | Existing signatures and grammar behavior stay. Return actual occurrence count. Invalid version refuses before candidate publication. Callback order and actual original paragraph location stay | canonical document.rs:53335-53355, template.rs and HLD10 template paragraph | A5-A21, real old-source RED then fixed GREEN pending |
| Lower/public source behavior | Six F353 additions are public Rust despite doc-hidden. No Native public method, binding API or new carrier | governing F353 plan/Q425/Q433, current consumer contract | Actual API presence/consumer compilation and final three-host SemVer/F321 pending |
| Binding errors | Existing Python template_render_pyerr maps invalid-template and unsupported-version Other to ValueError. Other errors retain existing shared conversion. No new metadata-to-template-budget remap | canonical rdocx-py/src/document.rs:13818 and18988 | Installed Python render and atomic refusal final union pending |
| Input roles and credit | Actual successful materialization earns once even if later intermediate/pruned. Preparation/replay/failed/no-copy earns zero. B+G-C is exact-key residual, active part only a necessary filter | F353 complete-image/scalar/G3/G4 and selected current contract | A1-A4 plus mixed same-origin B/Unknown controls pending |
| Names and XML | Actual BTreeMap allocator remap, full physical target atoms, prefix/namespace context and schema child order retained. Cached/display/tooltip/unknown siblings unchanged. No general schema validator is introduced | current field.rs shared selection/event sites and HLD04/10 | A2/A8/A18/A20/A21, Text/GeneralRef/CData and atomic malformed controls pending |
| Numeric/storage | Existing counts remain usize. New locator/reference count/width/isize checked, actual fallible growth before copy and Size dominance as provider. No new units, float/tie/default conversion or quota | selected F353 M2/Q427 plus Native locator contract | Actual capacity, allocation/copy/peak and large A10 work control pending |
| Transactions | Private candidate/package commit once after old work and new metadata checks. Reached callback effects/work are not promised rollback. Invalid source/target/model remains atomic for the original document | template.rs:3216-3242, current typed receiver and G4 | Held model/source/relationships and before/after package controls pending |

## Dependency readiness

- F329 is done, F331 is done, and F360 is done in current BACKLOG. Their source is in canonical HEAD2e9. F331 remains a sequencing/semantic requirement and F360 supplies current hyperlink policy.
- F353 is pending with draft contract d259dee4 and supporting reviewed selections. F362 is pending and its genuine LOCAL gate is still required transitively before formal F353/F333 claim. Its current failed PAGE evidence is not completion.
- Drafting can use proposed in-sprint provider contracts. Approve F353 before this consumer. Formal claim/start requires actual integrated provider completion and the required ancestor/prefix checkpoint. F353 does not depend on completed F333 code.
- Recheck all source/contract pins at approval/claim. A clean supporting review is neither an implemented API nor formal dependency readiness. All14 prior global drafts remain under the sprint design barrier until reconciled.

## Acceptance criteria

The following A1-A21 table preserves each original input and observable promise. Its Current contract column supersedes only rejected pool/search/API and joined-instruction implementation assertions. Literal complete historical rows remain immutable in the reviewed crosswalk. No test/expected value below is current runtime evidence.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence | Current contract |
|---|---|---|---|---|---|---|
| A1 | One copy renamed `Loop` to `MailMerge1`, then a second to `MailMerge2`, and one kept copy | Admitted bytes equal the interval. Credit `derived_field_work` of the renamed interval, greater than its raw length, then twice that. The kept copy credits the unrenamed interval | Ledger | `template_story_copies_are_credited_with_their_ingress_work_once_each` | none | Keep one/two/kept real-copy coverage and exact derived ingress work. Replace the part-pool API assertion with actual authenticated complete Field images, real reserve/materialize events, exact OriginalFieldKey G increments and independently expected C. Stored unused balance is B+G-C, so do not assert twice an unused part total when earlier real demand spent it. Preparation/replay/dropped packets grant zero. |
| A2 | Origin `REF AVeryLongBookmarkNameIndeed \h` renamed to `MailMerge1`, and a cached result reading `Loop` | The shortened interval's work, and the cached-name copy credited with its result unchanged | Ledger, D4 | `template_story_copy_credit_follows_shortening_renames_and_cached_names` | none | Retain shortened and cached-name inputs. Compute current/work from the actual allowed reference-derived image and shared parser under initial inherited context. Cached result bytes remain unchanged. No raw-length ratio or whole-name search supplies credit. |
| A3 | Unadmitted origin, a copy holding a different name, a copy of `/word/header1-merge-1.xml` | Credit 0 in all three | Ledger, fail closed | `template_story_copy_credit_needs_an_admitted_held_interval_of_an_original_part` | none | Retain unadmitted, underived/wrong-held-image and unbound generated-origin negatives as G=0. Construct the actual missing producer/facts/image premise, not just a different part string. A generated copy never becomes new Original ingress. Legitimate transport of an existing original witness is separately validated by F353 and cannot be disabled merely to make this negative pass. |
| A4 | A credited operation emitting the shared allowance plus one byte with no part active, with another part active, and with its part active | Refuses, refuses, then admits an emission of the free allowance plus the whole credit, spends the credit, and refuses one more byte. A refused ledger takes no credit | Ledger scope and stickiness | `template_story_copy_credit_is_drawn_only_while_its_part_is_published`, `a_refused_ledger_takes_no_template_story_copy_credit` | none | Retain no-active, wrong-original, spent and sticky refusal obligations. Replace arbitrary extra raw-byte spending with actual same-key Field publication/demand. Add same-origin Field B and mixed A+B with exhausted base: A surplus cannot fund B or Unknown output. Active part alone grants nothing, and the old arbitrary payload unit is not a current entitlement contract. |
| A5 | X8, versioned, legacy and formatter | Renders 4. Section 0 names `header1.xml` (`ref Loop own`), section 1 `header1-merge-1.xml` (`ref MailMerge1 own`), the final section `header1.xml`. Both parts `[TITLE \|ref\|jump]`. `REF Loop \h => Resolved("one")`, `REF MailMerge1 \h => Resolved("two")`. Formatter calls `item #0`, `#1`, `header1.xml title #2`, `header1-merge-1.xml title #3` | Three routes | `template_range_header_copies_render_scalars_beside_fields` in `crates/rdocx/tests/integration_test.rs`, after F-X331's test | none | Preserve every literal render count, section-part target, TITLE/ref/jump value, resolved REF and formatter order/location in this row across all three public routes. Require actual scoped copies/current emitters and exact-key spending where needed, not a part-pool substitute. |
| A6 | X8 `loop-only`, 1 item and 3 items | `loop-only` renders 4, section 0 `header1.xml`, section 1 `header1-merge-1.xml`. 1 item renders 2 with no copy. 3 items render 6, copies `header1-merge-1.xml` and `-2.xml` | Routes and counts | Same | none | Preserve loop-only/one/three-item counts and exact section/copy names. One item with no real copy grants no new materialization credit. Loop-only cannot establish credit consumption by an original that is not published. |
| A7 | X8c and G4, three routes each | Renders 4. Copied header or footer `[TITLE \|1\|ref\|jump]`, REFs as A5 | Unrenamed PAGE, footers | Same | none | Preserve PAGE and footer render/value/reference outcomes across all routes. A kept/non-reference Field image may qualify by actual unchanged bytes and current producer, never by renaming cache text or an unrelated REF subsidy. |
| A8 | R1, R2 | Renders 4. R1 keeps `L` in the first copy, R2 `AVeryLongBookmarkNameIndeed`, and the later copy holds `MailMerge1` | Lengthening and shortening renames | Same | none | Preserve actual kept L/long-name and later MailMerge1 identities and render counts. F353 computes actual longer/shorter derived work and physical target edits, without rebuilding other instruction bytes. |
| A9 | C1 three routes, C2, H1 | Renders 4, 4 and 6. C1 parts `[TITLE \|cref]` with resolved complex REFs | Complex fields, several intervals, both story kinds | Same | none | Preserve all C1/C2/H1 counts and resolved complex references, including multiple Fields and both story kinds. Adjacent or same-part Fields retain distinct keys, and ordinary isolated Complex positives must demonstrate complete images rather than all Unknown. |
| A10 | L40: plain REF header on v1, legacy, formatter and `loop-only`, X8b formatter, X8 on v1, legacy, formatter and `loop-only`, 40 items | Plain header renders 40, X8b 80, X8 80, every `loop-only` leg 40 and 80. Marks `Loop`, `MailMerge1` to `MailMerge39`. N7-picture-plain-80, a picture header holding `REF Loop \h` and an anchor with no scalar, 80 items, v1: renders 80, marks `Loop`, `MailMerge1` to `MailMerge79`, the picture header copied for every copy. It refuses `scoped capture exceeds original source work` under N7, the discriminator Q-F333-4 keeps | Large ranges, pass 1 D1, pass 3 D1 | Same | none | Preserve every 40/80-item count, bookmark sequence and picture-header ownership, including N7-picture-plain-80. Current provider improvements may change the old mutation failure point, so retain the original fallback requirement for a real redundant per-copy origin preparation counter if needed. No hidden source preparation per copy or new budget is allowed. The historical isolated N7 kill is not current evidence. |
| A11 | F4c, F4, F4d | Each refuses `invalid template: a rendered field needs more work than the template admitted`, document unchanged | Fail closed, named error | Same | none | Retain the exact named normalized-work refusal and unchanged caller state for the F333 component where these actual unqualified/base-insufficient paths remain. New metadata Io errors are not renamed into it. F336 owns its separate source-owner-range repair and any later intentional cross-story change, which must be reconciled explicitly rather than deleting these controls. |
| A12 | F1b, N2 | F1b renders 6, the F1 header and an X8c footer both copied. N2, groups `[["a1","a2"],["b1"]]`, renders 6: `Inner=[a1]`, `MailMerge1=[a2]`, `MailMerge3=[b1]`, the inner copy of the second outer copy named `header1-merge-2-merge-1.xml`. On r5 the superseded outer copy `header1-merge-2.xml` stays in the package unreferenced and unrendered. F-X329's widened S2 removes it, and the implementer pins the part list after that widening | Credit per origin, nested copies | Same | none | Preserve F1b/N2 counts, exact Inner/MailMerge references and correct nested header ownership, cleanup and no unreferenced/unrendered stale part. Follow actual allocation provenance to original programs, never copied-name position. Generated nested owners do not acquire new Original ingress from their names. |
| A13 | F1, three routes and 3 items | Renders 4 (3 items: 6). Parts `[TITLE \|Loop]`, REFs resolve per copy | D4 end to end | Same | none | Preserve cached Loop display, actual REF results and 2/3-item render outcomes across all three routes. The cached value is not a semantic target even when its spelling equals the bookmark. |
| A14 | G2, K1 | Render 4 and 3, as with F-X331 alone | Controls | Same | none | Preserve G2/K1 old controls and counts. An uncopied or unspent original is not proof of materialization credit, and it gets no speculative Native grant. |
| A15 | Existing controls | Same outcomes. F-X329's refusing A12 legs (X8 on four routes, X8c, G4, G5, header and footer table cells, header block control, scalar beside a field inside a text box) become renders, which this story's implementer rewrites by running F-X329's test | Existing F329/F333 Native render controls | template_range_copies_get_their_own_header_and_references plus new F333 integration function | Final integrated union | Retain all pertinent existing controls and widened F329 render cases, including table cells, block controls and textbox depth. Remove the interim guard only with actual qualification of these public promises. Do not blanket-decline their Field output or keep an obsolete blanket failure expectation as a hidden shortcut. |
| A16 | T1 `{{ title }}` beside `REF Loop \h` in a header table cell, T2 the same in a footer table cell, T3 in a header block control, each on v1, legacy and formatter. T4 `{{ title }}` beside `PAGE` in a cell with the REF in its own paragraph, three routes. T1 with 3 and 40 items, T3 with 3 items. T5 a cell holding only `{{ title }}`, v1 and formatter | Every leg renders: count 4 (T1 3 items 6, 40 items 80, T3 3 items 6). Section 0 and the final section name the template part with `Loop`, section 1 the `-merge-1` copy with `MailMerge1`, parts `[TITLE \|ref\|jump]` (T4 `[TITLE \|1\|ref\|jump]`), both REFs resolve. Formatter calls `item #0`, `#1`, then the template part `#2` and its copy `#3`, at `TableCell:/word/header1.xml`, `TableCell:/word/footer1.xml` or `Header:/word/header1.xml` as the leg holds. On F-X329 alone T1 to T4 refuse with F-X329's template error and T5 renders 5 | Depth cases, F-X329's widened A12 (pass 2 D1) | Same | none | Preserve all literal T1-T5 routes/counts, section references, TITLE/PAGE/REF values, TableCell/Header formatter locations and occurrence ordering, including the 40-item case. Use actual containing scopes and existing producer/transport paths. The historical predecessor T5 count is not its required corrected consumer count. |
| A17 | PX: a picture header holding `{{ title }}` beside `REF Loop \h`, v1, legacy and formatter, 1 and 3 items, `loop-only`, and the paragraph in a table cell. PXC the same with an unsplit complex REF, and PSPLIT with the complex REF's instruction split as ` REF ` and `Loop \h ` across two `w:instrText` elements, v1 with 2 and 3 items and formatter | Renders 5 on each route (1 item 3, 3 items 7, `loop-only` 4, table cell 5). The picture header is copied for every copy, so section 0 names `header1-merge-1.xml` (`ref Loop own`), section 1 `header1-merge-2.xml` (`ref MailMerge1 own`), the final section `header1.xml` (`ref Loop other`), all `[TITLE \|ref\|jump]`. Formatter calls `item #0`, `#1`, `header1-merge-1.xml title #2`, `header1-merge-2.xml title #3`, `header1.xml title #4`. Without the credit call every leg but `loop-only` refuses with the named error (N1 on the composed tree). PXC and PSPLIT render 5 (PSPLIT 3 items 7), parts `[TITLE \|cref]` and `[TITLE \|sref]`, `REF Loop \h => Resolved("one")` and `REF MailMerge1 \h => Resolved("two")`, PSPLIT's formatter calls as PX's. On F-X331 alone PSPLIT refuses with F-X329's template error, and with revision 3's per-element read it refused with the named error | The credit in the landing order (pass 2 D2), split instructions (pass 3 D2) | Same | none | Preserve all PX/PXC/PSPLIT picture/part/count/formatter/reference outcomes and one/three/loop-only/depth variants. Picture relationships must still drive actual first-copy behavior. Shared recipe changes target physical atoms only, with no whole joined instruction reserialization. Required nonzero-credit rows must exhibit an actual current original producer and complete image. |
| A18 | PS: a picture header holding `{{ title }}` beside `GOTOBUTTON Loop Loop`, then `HYPERLINK \l "Loop" \o "Loop"`, and the unit test with the same two instructions | PS renders 5. Copy 2 holds `GOTOBUTTON MailMerge1 Loop` and `HYPERLINK \l "MailMerge1" \o "Loop"`, the display text and tooltip unchanged. The unit test credits each copy with the ingress work of exactly that interval | Reference slot only (pass 2 Nitpick 2) | `template_story_copy_credit_renames_only_the_reference_slot` and the probe test | none | Preserve GOTOBUTTON display and HYPERLINK tooltip exactly while changing only their actual reference operands. Reconcile the unit to derived image/per-key work. Another REF in a part cannot fund the wrong hyperlink or conceal a semantic selector error. |
| A19 | PD: X8's header, with the range's bookmark also defined before the range, so no copy keeps it and the relationship-free header is copied for the first copy too. v1, legacy, formatter and 3 items. NB1: a relationship-free header holding `{{ title }}` beside `REF NoteMark \h`, where `NoteMark` is a bookmark in a footnote whose reference sits in the range, v1, formatter and 3 items | Renders 5 (3 items: 7). Marks `Loop=[outside]`, `MailMerge1=[one]`, `MailMerge2=[two]`. Sections 0 and 1 name `header1-merge-1.xml` and `-2.xml` (`ref MailMerge1 own`, `ref MailMerge2 own`), the final section `header1.xml` (`ref Loop other`, resolving to `outside`). On F-X329 alone and with F-X331 alone it refuses with F-X329's template error. NB1 renders 5 (3 items 7). A note's bookmark is renamed in every copy, so no copy keeps a name: `footnotes.xml` holds `NoteMark`, `MailMerge1` and `MailMerge2`, sections 0 and 1 name `header1-merge-1.xml` and `-2.xml` with `REF MailMerge1` and `REF MailMerge2`, the final section `header1.xml` with `REF NoteMark`, all three `Resolved("nm")`. Formatter calls `item #0`, `#1`, `header1-merge-1.xml title #2`, `header1-merge-2.xml title #3`, `header1.xml title #4`. On F-X331 alone NB1 refuses with F-X329's template error | The renamed credit in the landing order, the legs N2 kills, NB1 the well-formed one (pass 3 S1) | Same | none | Preserve PD and NB1 counts, all exact header/footnote bookmark names, outside target, resolved nm values and formatter order. Seed the actual first footnote composition from installed model/package/Source binding. There is no kept-name shortcut or new parser solely for credit. |
| A20 | NB2: NB1 with the REF's instruction split as in PSPLIT, v1, formatter and 3 items. T1S, T2S and T3S: A16's T1, T2 and T3 with that split REF, v1, and T1S with 3 items | NB2 renders 5 (3 items 7), parts `[TITLE \|sref]`, the three REFs `Resolved("nm")` as NB1. T1S, T2S and T3S render 4 (T1S 3 items 6): the template part and the `-merge-1` copy `[TITLE \|sref]`, `REF Loop \h => Resolved("one")`, `REF MailMerge1 \h => Resolved("two")`. Every leg refuses with F-X329's template error on F-X331 alone. The unit test `template_story_copy_credit_joins_a_split_instruction` credits a renamed and a kept split copy with the ingress work of the joined interval the importer writes | Split instructions with no kept name and at depth (pass 3 D2) | Same and the unit test | none | Preserve NB2/T1S/T2S/T3S counts, nm/one/two results, part identities and split-target semantics. Supersede ONLY the old joined-element implementation/credit expectation: use the shared physical recipe, preserve empty instrText/CData containers and unrelated spelling, and compute work from that actual canonical derived image. Do not restore the rejected concat/re-escape algorithm. |
| A21 | PHX and PHX3: a picture header holding `{{ title }}`, then `HYPERLINK "appendix.docx" \l "Loop"` or `HYPERLINK \o "C:\library\Loop" \l "Loop"`, then `REF Loop \h`, v1 | Both render 5. PHX's link keeps `\l "Loop"` in every copy, PHX3's second copy names `\l "MailMerge1"` with the tooltip unchanged, as F-X331's A17 and A18 rule, and the credit finds both copies | F-X331 revision 4's slot rules in the credit read | Same | none | Preserve PHX external appendix filename/local-location behavior and PHX3 actual tooltip/local operand policy, render counts and exact unchanged tooltip. Reconcile to the reviewed current F331/F360 lexical roles, including UNC as positional filename versus switch operand. A separate REF cannot subsidize a wrongly classified hyperlink key. |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Genuine one/two/kept/intermediate/pruned copies versus request/replay/drop/failure | Actual per-key G and C, unchanged unrelated fields | N1 no earning, N3 raw-only formula, replay-only counter |
| C2 | Short/long names, cached/display/tooltip match, same-name map | Only actual target physical bytes change | N2 underived image, N6 cache rewrite, N10 every token |
| C3 | Split Text/GeneralRef/CData and nested Field boundaries | Complete expected semantic reference and preserved unrelated containers | N11 first instrText only, concat/re-escape or crossed boundary |
| C4 | Same part Field A surplus versus B and Unknown with exhausted base | Only genuine same-key demand can spend | N5 part pool or parent mask |
| C5 | PAGE/footer/Complex/multiple Field plus direct/table/control/textbox contexts | All A7/A9/A15/A16 promised outputs and atomicity | Blanket unsupported/Unknown or shallow guard deletion |
| C6 | Actual first refresh, no refresh, stale/foreign/equal-independent storage and R1/R2 continuation | Only real installed model/package/Source binding qualifies required producer | Latest-read getter, current ordinal alone, forced refresh or retained graph |
| C7 | 1/3/40/80, picture relationships, loop-only and nested cleanup | Exact original A10/A12/A17 counts/parts/callbacks | N7 per-copy source preparation or stale unreferenced part |
| C8 | Exact old note read failure versus typed new inner failure, old later Native error and no-change completion | Old outer fallback unchanged, new metadata not swallowed, complete-owner checks before commit | Io-kind/string guess, retry, missing Pending handback |
| C9 | Refused ledger, old generic I/O, new metadata, old range/descendant error | Exact old-versus-old order and selected Q432/Q433 boundary | N9 reset sticky, error flattening or silent metadata success |
| C10 | Public versioned/legacy/formatter/Python | Same relevant counts/values/ownership with actual context | Adapter omission, wrong grammar/default or formatter reordering |

The matrix is risk-based, not a Cartesian expansion. Native formatter has no Python equivalent. Ordinary no-copy and unmodified inputs are controls, not evidence of new entitlement. Unavailable actual producer/native evidence stays pending and cannot become a reduced success claim.

## Rejected alternatives

- A per-part pool, arbitrary raw-byte draw or larger allowance permits unrelated Field B to consume A's credit.
- Byte search, name-position pairing or guessed ordinal cannot prove an actual copied image or live owner.
- Joined-instruction reserialization changes non-target spelling and container ownership.
- Credit after a final catalog cannot pay an earlier copy, and request/destination counters do not prove a materialization.
- Extra source reader/model/refresh/writer solely for credit adds work and invents ownership.
- A private cross-crate join or Err-only temporary Source handback does not exist. Q432 selects the real public boundary instead.
- Shared I/O kind/message classification or an allocated OOM marker cannot preserve the loader's old error domain. Q433 supplies the explicit typed channel.
- Public hidden status does not remove Rust API/SemVer impact.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing rdocx integration_test entrypoint, template_range_header_copies_render_scalars_beside_fields with labelled A1-A21 cases | Actual claim-Base RED and fixed GREEN for every Native public promise, exact XML/REF/formatter and atomic held state |
| local scoped | regression | Existing lower document.rs test module, genuine copy/debit controls owned by F353 and composed here | Real per-key earning/demand, replay/drop/foreign/unadmitted/no-copy/sticky and mixed B/Unknown behavior |
| local scoped | regression | Existing Native unit modules, actual retained-note binding/catch/Pending/activation branches | Real source/current joins, old outer fallback, typed inner failure ownership and no commit on metadata |
| local scoped | regression | Current assertion-killing N1-N12 equivalents with exact source hashes and restoration | Semantic/resource wrong behavior, never a compile/setup-only RED. N7 needs its real80-copy discriminator or the original counted redundant-preparation fallback |
| local scoped | integration | Affected F329/F331/F353 controls bound to actual integrated provider Base | Intentional F329 refusal-to-render expectations reconciled, no unrelated behavior change |
| local scoped | gate | /verify --scoped F-X333, applicable strict checks and independent microscope | Existing feature workflow gates. No whole suites/oracles per worker |
| final sprint | risk rider | /verify --full plus exact49 harness, installed Python/SDK, family packaging and three-host SemVer/F321 | Final integrated union once, no re-record of49 baselines |
| final sprint | native/oracle/resource | User Word16.115 session and existing sprint Source/schema/oracle/resource/NativeAll/PythonAll/RSS/timing riders | Real identified build/input/version and actual native outcomes, not self-generated parity |

Test gate: regression. Historical 126-leg/7-unit/mutant/binary logs remain their old source epochs. Their partial review's missing N1/N2/N3/N6/N11/N12/N5/N10 outcomes, PHS/PDEL/PXP/PSN classifications and whole binaries/harness are not current passes. Restore fixtures from literal Rust/XML and acceptance, never run old controllers/probes/apply scripts. Batch actual relevant local bodies in an existing binary while preserving each real RED/GREEN result. Full and external runs are final integrated work.

## HLD impact

- docs/hld/04-opc-and-packaging.md, staged template-copy transaction, installed related-story producer custody and actual source/current role boundary. Coordinate with F353's per-key accounting text, without a second rule or delivery history.
- docs/hld/10-bindings-spec.md, remove the interim copied scalar/Field refusal only after implementation, document actual named budget versus metadata behavior and current Native/Python dispatch. Account for F353's selected Rust coordination API and typed loader receiver.
- docs/hld/14-development-backlog.md, reconcile F333 consumer role and preserved scope with F353 provider ownership and actual dependency/readiness. Keep size S and regression gate unless an explicit later revision changes them.

The HLD set describes current implemented intent before feature verification, not an account of design attempts. Final qualification remains in delivery records. No AS_BUILT or SPRINT_TRACKER edit comes from a draft.

## Risk routing

- Shared semantic behavior and grammar/scope/empty collections: differential-testing composition rules, actual legacy/versioned/formatter/Python context and zero/one/many/depth controls. Compare relevant consumers on the same genuine input.
- Parser/serializer and raw XML boundaries: HLD04 plus applicable06 preservation/ordering. Keep qualified physical targets, unknown bytes and existing schema child order. Include lexical/entity/namespace and malformed atomic controls without inventing broad validation.
- Cached read facts/projections: actual birth/install/COW/source/package/refresh/direct replacement and held/fresh/reopen checks. Trace all binding invalidations, not only one mutator.
- Performance/bounded edit: actual original126-leg and40/80-copy workload, existing resource limits, no per-copy source preparation and deterministic real work counter beside final timing. Pin final sampling/profile before measurement, actual successful build first.
- Public published-crate API and compatibility: F353 selected seven additions/core generic after Q560 and F333 named Native error behavior. Final three-host SemVer/F321, publish dry-run/artifact-size assertions in the integrated union. No publication/tag/patch-compatibility claim here.
- Existing Python binding is an affected consumer with no new method. Final installed Native/Python template rows, SDK/type/transport union and required WASM workspace check run once as applicable.
- Completion/capability metadata: run affected policy/status checks after actual lifecycle changes. Unperformed or failing policy evidence is not green metadata adoption.

No new crate/module/source file/trait/type generic/flag, unit conversion, theme/font/layout or PPTX semantic change is proposed by this consumer. The F353 core generic has two real reader consumers and is owned there. No new private wrapper that merely forwards or speculative extension is authorized.

## Hash harness

Expected unchanged, all49 entries required on final integrated source with deterministic font mode. Never re-record them. Any unexplained or forbidden delta blocks integration/final delivery and returns to the exact affected behavior/contract. Historical hash passes are not a current final result. Intentional refusal-to-render changes remain a labelled F333 behavior commit through the workflow with Tests, and Harness, trailers.

## Implementation checklist

- [ ] Independent contract review of this ONE restored draft, reconcile any finding under the next sprint Q-ID.
- [ ] Approved provider contract before consumer approval, exact actual dependency/prefix completion before claim, no F333 completion cycle.
- [ ] Acknowledge exact current canonical plan, source/inputs/provider pins and legitimate Base before source work.
- [ ] Actual retained-note/loader successful generation, private entry and all ctor/invalidation/Pending handoffs, no extra prep/parser/writer.
- [ ] One lower semantic selector/physical recipe, all seven old Native event/caller schedules and actual consuming allocation.
- [ ] Genuine original-part activation and clearing, no independent Native ledger/grant or name-position authority.
- [ ] Q432/Q433 exact old/new error channels, named normalized-budget mapping only, complete no-change/precommit metadata checks.
- [ ] A1-A21 actual old/fixed local results, meaningful mutants/restoration, Source/copy/peak/resource and held-state controls.
- [ ] Update exactly the HLD impact before feature verification, scoped/strict gates and independent microscope to zero.
- [ ] Normal prepare/integrate/checkpoint, retain named final rider debt and worker branch, no push except the final Q36 gate.
- [ ] Final integrated full49/native/schema/oracle/Word/Python/resource/CI/SemVer/version/review/close evidence before whole-sprint completion.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-43/Q-S961-INT-45 | F333/F329 copied scalar plus Field | Every original copied story route renders, including PAGE, and interim refusal goes | Answered by user standing sprint scope, original acceptance retained |
| Q-S961-INT-65-C1 | F353/F333 actual copy lifecycle | Actual qualified materialized buffer earns once, intermediate/pruned included, request/replay/failed/no-copy zero | Adopted INT recommendation under standing ruling, current F353 governs |
| Q-S961-INT-425/Q-S961-INT-426/Q-S961-INT-427 | F353/F333 callable/storage | Exact selected public surface, actual HashMap/checked fallible growth and correct additional count | Answered Root selections and independent corrected semantic assessment |
| Q-S961-INT-432 | F353/F333 all public-provider consumers | Complete old reachable lower root then new metadata, explicit later Native work may be unvisited | Answered Root standing-ruling selection, independent current-consumer pass1 zero |
| Q-S961-INT-433 | F353/F333 note loader | Sixth typed note-reader old outer/new inner Result, actual immediate receiver, preserve old fallback | Answered Root standing-ruling selection, independent current-consumer pass1 zero |
| Conditional required producer/image coverage | All21 plus F353/F336/F339 | Any actually required nonzero-credit unbound note/endnote/import or inside-root inserted byte needs its real producer contract | Exact source/coverage gate, no proved contradictory required fixture or product choice is invented. Never all-Unknown a mandatory positive |
| Provider and canonical draft readiness | F353/F333/F362 | Approve provider first, actual integrated LOCAL before claim, independent restored-plan review | Pending evidence/readiness, not a request to the user or an implementation grant |

## Contract closure

All21 original IDs are present with complete inputs/outputs and current annotations. Existing public Native/Python calls retain their signatures/default dispatch and all render/count/formatter/REF/depth/held-state promises. Six proposed lower callables are explicitly owned by F353, with exact receiver/error choices Q432/Q433. Native private producer/binding/source/semantic/edit/activation paths have real current callers, one operation and actual old Result boundaries. No imported-state narrowing, second lexer/ledger/source input or historical success is implied.

This restored canonical draft still needs independent whole-plan review, provider contract approval, exact conditional required-coverage resolution if established, current source/type/borrow/cost/error proof and normal implementation/formal/final gates. New public API hidden status is not SemVer exemption. No source readiness or approval follows from template completion or answered choices.


## Native metadata result mapping selected, Q-S961-INT-434

INT selects the concrete F333 complete-Native-owner metadata mapping. Actual Native locator/reference Allocation/Size and the ONLY-new metadata inner channel of source_notes_with_producer_metadata feed a private Native Allocation/Size scalar, with Size dominance within that actual joined Native owner. After the old complete Native Result succeeds and before commit, expose it as Native Error::Oxml wrapping payload-free lower OxmlError::Io(OutOfMemory/InvalidData). Preserve old Native Err and selected public-provider Q432 error boundaries. No new public error variant or allocation-backed marker is added.

Only the new typed inner channel may use its contracted two-kind mapping. No old outer/ordinary I/O error is classified by kind/string. Preserve a persistent incomplete status after moving/merging the scalar so an already delivered failure cannot accidentally qualify a note binding. A public lower Err under Q432 is not converted into this deferred joined scalar or retried. No universal Size precedence across independent owners or hidden Source/Pending carrier is selected. Root adopts this exact error mapping under the standing ruling, subject to independent canonical-plan assessment. No implementation or formal status change. NextQ435.


## Q-S961-INT-560, render-entry error cause collision

Register the F333 design assertion at former line159 that a public render-entry catch can identify an actual normalized-work budget cause from an InvalidValue or Io(Other) payload. Native render_template_with_formatter accepts an arbitrary Native Result at document.rs53349, and template.rs1609 propagates that callback Result. Native Error::Oxml and Error::Io are publicly constructible at error.rs6. A callback may therefore return the identical variant and text without a lower budget refusal. Exact message matching at the outer render boundary cannot preserve the promised callback error class. This is a draft-contract defect, not a changed or executed product behavior.

Adopt producer-classified transport at the actual lower operation boundary, with no public-entry message or sticky-state fallback. F353 owns one additive repeat_source_with_work_outcome method and the shared classified copy core. F333 consumes the typed channel. F336 owns its part-qualified related-repeat message. Preserve every original named-refusal acceptance criterion, and keep other actual normalized producers explicit until their own typed boundaries close. Do not silently drop those paths or claim this one repeat method closes all render errors. Obtain a different combined assessment before selecting the exact extension.


## Shared producer-classified repeat outcome proposal

F353 owns this proposed seventh additive lower public callable, with no new public type or binding. F333 and F336 consume its actual channel. Existing repeat_source retains its signature. These two methods use one substantive private repeat body, not another copy, reservation or retry.

```rust
impl ScopedWordOperation<'_> {
    pub fn repeat_source_with_work_outcome(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<Result<ScopedWordSource>>;
}
```

Outer Err contains every non-normalized failure, including membership, registry-origin refusal, map/range/arithmetic/size, allocation and selected new producer metadata. Only a producer-identified local constructor/output normalized-work refusal becomes Ok(Err(old_error)). A genuine completed copy is Ok(Ok(source)). Legacy repeat_source flattens either error channel without changing its actual payload. This is a typed call result, not error-text classification or another Source role.

Existing state already records the distinction. Do not add a provenance field. A crate-private PublicationRefusal with NormalizedWork and Registry variants replaces the single substantive Boolean policy: check the local resource_refused flag first, then the normalized-output refused flag under its existing mutex, then registry source_resource_refused under its existing mutex. Retain old short-circuit, guard destruction, lock order and poison panic strings. Existing resource_refused returns whether this actual decision is present. Actual producer assignments are text.rs2665/3767/4184/4267/5335/6160.

Use crate-private SourceCopyFailure::NormalizedWork(OxmlError) and Other(OxmlError) between one repeat_source_classified core and one reserve_source_publication_copy_classified core in existing document/text modules. Preserve check_source first. At the existing first refusal gate retain its actual classified cause, then still execute unchanged writer_error as the actual second check and keep that error payload. The second check does not replace the first gate's classification. No after-failure sticky query, extra lock, new state or error-string match is selected.

The reservation core preserves its existing initial refusal check. Map slicing, original-union and checked arithmetic failures remain Other. At the actual reached output-allowance exhaustion branch retain the old refused=true update and classify its original error as NormalizedWork. Preserve successful union, allowance, input/emitted updates, materialization and actual Source-field order. Existing other reservation callers flatten the private error. A local/output refusal wins when multiple flags are present under the same old local/output/registry evaluation precedence.

Apply this classification only at the actual reached producer in F353's selected G3/G4 transaction. Do not hoist a historical capacity refusal ahead of qualified credit preparation or metadata merely to classify it. Reached old failures retain their selected priority. New producer metadata after the required old successful boundary is Other/outer Err and never sets old refusal flags or becomes a normalized-work result. The prepared-buffer commit, old-only pending route, debit/effect rules and no-postcommit-Result contract remain authoritative.

At the direct Native related-part repeat call before template_import_repeated_blocks, F336 matches only the new inner error. Use its actual checked physical story and current.part, never a filename guess, as owner context. Select the existing template_error prefix and exact reason with a part suffix: a rendered field needs more work than the template admitted (part {actual_part}). Thus the returned Native message is invalid template: a rendered field needs more work than the template admitted (part {actual_part}). This is an intentional F336 consumer error-text change. Outer errors retain their actual conversion. No import, replay or formatter callback runs after that refusal. Base F333 paths keep their exact historical reason where its actual classified producer is covered.

The common repeat branch can serve other physical stories. Only the actual related-story owner selects the F336 suffix. Main/other paths do not infer related ownership by part spelling. No broad render-entry catch survives. Other normalized producer sites, including writer failures outside this repeat call, still need complete producer/caller reconciliation before F333's named-refusal contract is approval-ready. Preserve all A1-A21 and F336 A1-A9, including callback-lookalike, same-text registry refusal, membership, metadata/old error competition, exact paid-copy success and legacy-adapter equivalence controls. These are future discriminators, not execution claims.

This adds one public F353 method, two crate-private enums and substantive shared cores, with zero new stored fields. Reconcile HLD03/04/10/14, all three plans, public error behavior and three-host SemVer/F321. F353's nine existing provider files and F333's existing Native document/field/template scope remain prospective. No new module, budget, eligibility, grant or authority is selected. Actual source/borrow/lock/error/public-call qualification and provider completion remain open. Different independent assessment precedes exact extension selection.


## Q-S961-INT-561, new plan prose correction

Register the actual prose gate's six semicolon violations in newly added tracked F336/F346/F353 and shared sprint text. Adopt full-stop punctuation and matching sentence capitals, including the same new sentence in untracked F333 and mirrored progress records. The saved exact replacements change no signature or contract meaning. Preserve code punctuation. Rerun prose and obtain a different finite correction assessment alongside the affected contract review. No product, status or runtime acceptance changes.


### Q560 typed repeat direction selected

INT fully read the different combined Q560 assessment, zero defects, smells and nitpicks, and verified identical common proposal text in all three plans. Select repeat_source_with_work_outcome and its existing-field classified guard/shared cores. F353 now has seven selected added public callables in this inventory: two free functions and five operation methods, including this new method. Its separate existing core generic capture change remains separately counted. No public failure enum or stored provenance field is added.

Select the exact F336 part-qualified message only at its actual checked related-repeat producer boundary. Withdraw public-entry payload classification and preserve callback errors with identical variants/text. Q560 resolves that concrete classifier defect at contract level, while other actual normalized producers and all original named-refusal criteria remain explicit obligations. Governing HLD/API/error and compatibility records must implement this selection. No source, runtime, complete provider or formal approval follows.


### Q561 punctuation correction accepted

INT fully read the different finite correction assessment. The twelve mirrored literal replacements change only three prose sentences, preserving signatures, identifiers and contract meaning. Six actual tracked prose errors and twelve mirrored replacements are distinct counts. The failed tool output is attributed as a verbatim tool-result preservation, while the current directly redirected gate exits0 with zero violations and empty stderr. Q561 is resolved as punctuation only, with no product, status or runtime result.


## Q560 compose and rewrite outcome extension proposal

Extend the two already selected additive F353 methods below to carry the same producer-classified work outcome as repeat_source_with_work_outcome. This changes two proposed return contracts and adds no callable or public type. The seven-callable F353 inventory remains unchanged. Different independent assessment precedes selection and governing signature replacement.

```rust
impl ScopedWordOperation<'_> {
    pub fn compose_sources_with_retained_note_fields(
        &mut self,
        pieces: &[(Option<&ScopedWordSource>, std::ops::Range<usize>, &[u8])],
        producer: Option<(&ScopedWordSource, &[&crate::text::Field])>,
    ) -> Result<Result<ScopedWordSource>>;

    pub fn rewrite_reference_source(
        &mut self,
        source: ScopedWordSource,
        renames: &std::collections::BTreeMap<String, String>,
        other_edits: &[(std::ops::Range<usize>, Vec<u8>)],
    ) -> Result<Result<ScopedWordSource>>;
}
```

Outer Err retains ordinary membership, registry, map/range/arithmetic/admission and selected metadata errors. Only an actual producer-classified local/output normalized-work refusal becomes inner Err. Nested success contains the genuinely completed Source. Reuse Q560's substantive private classified guards and reservation core, with no error-text or later-sticky inference. Legacy compose_sources flattens the same actual core and retains its public signature. Reference rewriting carries classification through its own real edit/materialization core, never recovers it from a flattened legacy call.

For composition preserve actual source assembly and its earlier failures, then the old refusal gate and actual second writer_error check, original admission/coverage work, selected F353 credit/preparation/reservation at its reached frontier and genuine materialization/completion. No historical capacity failure is hoisted before potentially qualifying credit or metadata. Reached old failures retain the selected G3/G4 priority. New producer metadata after required old success remains outer Err, with no false normalized flag, retry, second buffer or postcommit Result gap.

Actual Native consumers are nested replay assembly at template.rs1872, range assembly at2020 and owner replacement at document.rs53974, whose legacy compose reaches lower document.rs7348/7364. Actual source edits at Native document.rs7379/7407 migrate to the selected rewrite producer. Use producer=None for ordinary composition with no retained-note eligibility or credit. Carry the inner typed outcome through any actual crate-private Native helper to its immediate known story caller rather than flattening it and reclassifying by message. The exact affected private helper/caller signatures remain a source-qualification inventory, not fabricated APIs.

F333 maps the actual inner error at those identified producer/caller boundaries to its exact historical template reason. F336 part qualification applies only where its checked related owner is genuinely available under its selected contract. Preserve actual callbacks and other errors unchanged. New public-entry catches or message-matching fallback remain forbidden. Retain every original named-refusal acceptance row.

This extension does not cover close_source_namespaces at lower7524/7603, format_paragraph at8087/8176, model/notes/comments writer roots and leases, or reserve_template_text_copy's separate text-copy budget. Those are distinct mandatory boundaries. finish_source performs membership/move and is not itself another normalized budget producer. Broader writer/error transport and their complete actual Native propagation remain open. No claim is made about which producer fails a historical fixture before its actual execution.

HLD03/04/10/14, F333/F353, actual return compatibility and three-host SemVer/F321 must reconcile these two contracts if selected. This adds no state, grant, quota, source role, callback framework or provider availability. Actual source/borrow/old-error/new-metadata/transaction tests and full provider/formal/final qualification remain required.


### Q560 compose and rewrite returns selected

INT fully read the different two-return contract assessment, zero defects, smells and nitpicks, and selects the nested work outcomes for the two already proposed compose/rewrite methods. The governing F353 signatures now agree with that extension. No callable, type or stored-state count changes. Actual Native private helper propagation must retain the typed inner result rather than flattening and guessing its cause. Source/borrow/error/commit qualification remains required.

Namespace completion, paragraph formatting, model/story writers and the independent text-copy budget remain separate unresolved boundaries. All original F333 named-refusal acceptance remains mandatory, and no full render-error or provider closure is inferred.


## Proposed private composition refusal classification slice

The next bounded Q560 feasibility step can reuse the adopted typed-repeat private SourceCopyFailure and fixed reservation/guard implementation on literal Tree2 source. It needs no additional public callable. Public compose_sources_with_retained_note_fields and rewrite_reference_source retain their already selected signatures and nested Results. Their positive missing providers must not be replaced by stubs merely because their public parameter types compile. This proposal is classification of existing ordinary composition only, not implementation of those full methods.

Factor the actual existing compose_sources body at canonical lower document7348 into one substantive private classified core returning the existing private SourceCopyFailure. Legacy compose_sources flattens that same core, preserving its public signature and payloads. Preserve source_assembly and all earlier foreign-piece, generated/source, range, map and arithmetic errors as Other before the refusal gate. Retain the first producer refusal decision, then the actual second writer_error query and its unchanged error payload. Admission, coverage/copy arithmetic, the shared classified reservation and one actual materialization retain their existing order. Preserve the fixed repeat reservation core's mutex-release schedule. No error text, public variant or later sticky state supplies classification.

Genuine ordinary composition corresponds only to the proposed producer=None route. In existing unit modules, require real admitted Source/pieces and actual operation constructors/work producers for successful composition, an actual normalized-work refusal and ordinary foreign/range/admission failures as reached. Test earlier ordinary errors versus the later classified gate only where real constructors reach both. Do not assign quota, registry, Source or refusal internals, fabricate callbacks/faults, add an allocator experiment or claim unexecuted branches. A predecessor without a changed observable defect may supply characterization rather than invented RED. No new public typed compose adapter is added just to test the private core.

The full retained-note Some path still requires real producer Read/forwarded facts, current-coordinate images, collector/Weak validation and validated_forwarded_facts. Actual derived measurement/frame/context, PreparedSourceCopy and G3/G4 preparation/completion, prepared-chunk generic capture and measured reference rewrite remain missing substantive providers. Existing Field/ScopedWordSource parameter types do not supply those facts. No historical capacity failure moves ahead of potentially qualifying credit/preparation, no metadata error becomes normalized-work, no second reservation/copy or postcommit Result gap is authorized. Literal-base ordinary classification cannot qualify the future positive transaction.

rewrite_imported_source at lower document8296 is not a stand-in for rewrite_reference_source. Its scalar payload parent/prepayment contract differs from selected rename mappings/raw edits. Never manufacture scalar metadata to bridge those contracts. Native typed propagation, related-owner qualification, namespaces, formatting, writer-root leases, text-copy budgeting and complete F333/F353/provider/formal/final evidence remain open.

A different finite assessment precedes any source selection. Prospective source is existing isolated Tree2 with adopted docbb07925c/text7bde447b and saved129/130 intact. Its finished target was legitimately deleted, so any later execution recreates only its unique target. Source preparation, if later selected, changes existing lower document/text only, protects all prior typed-repeat/guard/old assertions, seals complete source/proof and ends before different review/Cargo. At most two source writers and one sequential Rust lane remain binding. No source lease is issued by this proposal.


### Private ordinary composition source slice selected

INT fully read the different private ordinary composition contract assessment, zero defects, zero smells and zero nitpicks. Select only that bounded private classification factoring on the adopted isolated Tree2 docbb07925c/text7bde447b, preserving its fixed guard/reservation and all prior typed-repeat/guard/old tests. It adds no public callable or retained-note Some/provider stub. Full seven-callable inventory and selected signatures stay unchanged.

One author may change only existing lower document/text files. Share the actual old compose body through one private classified core, flattening it for legacy public callers and retaining exact earlier ordinary errors, first producer classification plus actual second writer_error payload, old admission/coverage, shared reservation and one materialization. Genuine tests must use actual constructors and work producers, retain exact legacy success/error behavior and classify only real reached private outcomes. Characterization needs no invented RED. No quota/registry/Source/refusal assignment, fake Field/provider, new module/file/framework/global/callback, additional public adapter or rewrite_imported_source substitution.

Seal complete before/prepared images, identities, diff/inverse, protected tests, source-backed outcome/ordering/cost proof and genuine controls, then end for a different source review. No author Cargo/target access. Root recreates only the unique Tree2 target if later execution is elected after source review. No canonical product, formal claim, Native error propagation, metadata/G3/G4/copy funding, full provider or final acceptance follows. At most two source writers and one sequential Rust lane.


## Q-S961-INT-578, composition admission error conversion

Register actual all-target check98069 exit101 on private prepared document63cb3bf0 at document.rs7367. Two E0277 emissions, for lib and lib-test, report that SourceCopyFailure has no From<WordSourceFailure>. Two failure-note compiler messages are also retained. No strict, LIB compilation or body ran. This is a compiler failure, not intended runtime RED. The original four-test source packet, clean static review and complete failed streams remain immutable.

The old untyped compose question mark used the existing From<WordSourceFailure> for OxmlError at private document312. That conversion extracts the actual Input or Resource OxmlError payload unchanged. The new private return type cannot implicitly chain that conversion with its existing From<OxmlError> for SourceCopyFailure. Adopt a local explicit map_err(OxmlError::from) at that same admission call, followed by the existing question mark into Other. Preserve admission's old location/error payload and its ordinary category, with no message classifier or new broad From implementation.

Authorize only this bounded existing Tree2 document correction by the assigned author. Whole text7bde447b and all767 prior plus four new controls/assertions stay byte exact. No new test, API, provider, helper, admission/policy/metadata change or lint suppression. Seal a focused before/fixed image, exact diff/inverse and updated extraction proof, then end for a different source assessment before rerunning affected checks. The earlier two-replacement extraction proof remains historical. This successor adds the explicit same-payload conversion, without a new execution or provider/final readiness claim.


### Private ordinary compose finite runtime adopted

INT fully read the different actual ordinary-compose runtime assessment, zero defects, zero smells and zero nitpicks. Adopt corrected check/strict/LIB0 and twelve actual selected passes from saved141: four new ordinary composition characterizations plus eight prior repeat/guard controls. The actual paid-copy/work/byte/map parity, generated refusal and later producer gate, earlier ordinary range precedence and foreign/conflicting/malformed Other outcomes reached their assertions. Other1348 catalogue tests remain unrun. Original firstcheck101/E0277 and source metadata interruption130 remain distinct preserved failures, neither semantic RED.

Q578 is resolved only at this private local-conversion source/compilation/characterization scope. The same old admission OxmlError payload becomes Other with unchanged sequencing. One private substantive core and legacy adapter are qualified, without a new public typed compose adapter, retained-note Some facts, PreparedSourceCopy/G3/G4, generic capture/reference rewrite, Native error routing, funding or full provider/formal/final acceptance. All141 saved mappings and exact reconstruction remain retained. The unique finished Tree2 target may be cleaned only after retaining those artifacts and direct pre/post hash checks.


## Current-source bounded reconciliation, 2026-11-30

This is a normal planning checkpoint, not an independent review, approval, source implementation or provider completion. The sole plan stays draft. Earlier source line numbers, custody/prototype outcomes and private Tree2 runtime remain tied to their original epochs. The custody directory s961-f331-f333-design-1 exists and contains no HANDOVER file. No missing handover or prototype API is inferred.

Root sprint/s96.1 HEAD3fd73d47feeae544e7ded24a159a8db82b9292c7 has no uncommitted product source in this checkpoint. Its existing F407 HLD and Root question/status edits remain independent. F329, F331 and F360 are done. Formal F333 dependencies remain exactly F329 and F353 from HLD14. F353 and its transitive F362 provider are pending with draft contracts. The approved F405 design supplies no implemented Body/account API or F362 LOCAL. Provider contract approval must precede consumer approval, and real integrated provider completion precedes claim/start. Nothing here introduces a completion cycle.

| Actual current primary source | SHA256 | Relevant callable fact |
|---|---|---|
| crates/rdocx/src/document.rs | a166573a7d84cc941e104134be06debcff119e40824405c992c676090c5fe9c3 | TemplateMainSources12111, generic put12165, fragment-read12203 and take12287 retain their current forms. First note dependency44225 still composes at44250 before namespace closure/repeat/finish44251-44253 |
| crates/rdocx/src/field.rs | 9a7d8f62a7f60b2b9bd05ee80172ddf8ab22faf6fccf3fea8b2d5ff63e73f397 | Actual body identity inventory20812, edits21329 and first scoped note-dependency caller6636. Allocator11079 and companion publishers below remain substantive current code |
| crates/rdocx/src/template.rs | 834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6 | Actual scoped closure1871, formatter1894 and repeat2030/2226 are separate current producers, not one classified public render-entry Result |
| crates/rdocx-oxml/src/document.rs | 05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c | Ordinary compose7497, namespace completion7673, source notes7877, formatter8236 and repeat8559 exist. The selected retained-note compose, typed metadata notes reader, reference rewrite and repeat-outcome additions are not present |
| crates/rdocx-oxml/src/text.rs | 558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51 | Current normalized writer/Field machinery is source, not evidence that the proposed F353 accounting and classified-call additions are available |

Current sole F353 draft is f26e5cc32713449f5f372f9a4d12346048759d89a450605897eef8f1f2662ff0. Current F362 draft is d3d18ac5f2ec62a040f368bbe6564fc2bd647c7a279cb8fa7e471ff79b017fbe. Recheck these exact contracts and actual callable source before any later adoption. A private ordinary composition characterization does not implement the retained-note Some path, per-key credit/preparation or consuming reference rewrite.

### Q-S961-INT-1667, complete current identity-edit consumers

Root registered Q1667 in both canonical question ledgers and adopted the complete actual census. The earlier seven-call list is not complete on this integrated source. All nine current production calls below share one lower semantic selector/physical Field recipe after their existing Native event validation. No constructor, rename map or copied story name creates Source entitlement. Their old errors, no-op behavior, clipping and ordering remain.

| Current field.rs caller | Actual role | Required disposition |
|---|---|---|
| import_fragment_content_with_state7308 | Phase-A comment remap on actual fragment bytes and optional actual fragment Source | Ordinary merged identity/anchor/Field edits. Current comment map has no new bookmark names, so the Field recipe may be empty. Preserve actual apply_fragment_xml_edits and ordinary General/Bytes behavior, with no added grant |
| import_fragment_content_with_state7341 | Actual changed model serialization or genuine scoped source before remap | Same ordinary merged view and real scoped-versus-bytes producer. Do not fabricate a source or template-only credit from typed serialization |
| import_fragment_content_with_state7443 | Phase-A complete identity remap before later dependency publication | Ordinary merged view with the actual current allocator map and old event errors. Any genuinely source-consuming Field rename must use the actual selected provider at its owning transaction, not duplicated Field replacement edits |
| final_fragment_owner_edits10198 | Final companion edit planning after actual numbering/note edits | Ordinary merged view, retain exact wrapper bounds and old owning-plan order. No retained-note offering or earning event is inferred from a plan |
| remap_rich_record_companions11253 | Rich-record companion rename with reverse application and wrapper clipping | Ordinary merged view and existing rich-import behavior. No template active owner or Source credit is manufactured |
| prepare_fragment_suffix_story11515 | Real suffix-story edit preparation, with its existing reference-validation operand false | Ordinary merged view with that actual false operand and existing drawing/remap/coordinate order. Count actual provider recipe work if reached, without turning preparation into credit |
| remap_fragment_companion11794 | Actual scoped wrapper, edit decision, consuming rewrite, crop, repeat and finish | Obtain non-Field edits separately after the complete old Native walk. The proposed consuming lower reference rewrite receives the actual map and only non-Field other_edits, with its own recipe recomputation. Keep the exact empty-edit immediate return and ordinary bytes fallback. Only an actual qualified materialization can earn |
| patch_body_identity_attributes21318 | Ordinary byte patch with optional actual edit receipt | Merged edits, preserve actual receipt clone and reverse application. Receipt bytes do not supply an Original image or grant |
| patch_bookmark_source21502 | Ordinary scoped bookmark-ID patch with no bookmark-name map | Merged edits, preserve existing Source/map ownership and actual edit application. No named-reference rename or new earning is inferred from a numeric-ID-only map |

The shared private plan must expose its merged sorted edits to all ordinary callers and its non-Field edits to the one actual consuming rewrite path. A Field recipe is never applied twice. Complete call/constructor/invalidation re-census is mandatory at the future worker Base, including intervening F378/F380 and any integrated provider changes. These dispositions preserve all original A1-A21 rather than adding an unrelated General or rich-import feature. Required same-input controls pair the actual scoped consuming route with its unchanged bytes/ordinary counterpart, empty/name-preserving maps, late old event failure and allocator maps. Existing Native and binding public signatures, units/defaults, callback behavior and inherited namespace/physical target law remain unchanged.

### Known Q560 producer closure remains hard

Q560 is not closed by this census. The selected nested outcomes on three operation methods distinguish only their actual producer refusals. Current namespace completion at lower document7673, paragraph formatting8236, model/notes/comments writers and their real leases, and independent template text-copy reservation6541 remain separate named-refusal boundaries. Their ordinary, callback, registry, metadata and normalized causes must be classified at real producer/caller boundaries before the complete F333 named-refusal acceptance is approval-ready. No message, public variant, later sticky flag or outer render catch supplies that distinction.

Next planning priority is the sole F353 provider contract and its actual caller/producer closure, not more F333 consumer rewrites. A material wider public or private provider signature/ownership change requires explicit provider-plan reconciliation and different independent assessment. All original test matrices, twenty-one acceptance rows, HLD impact, risk riders, actual OLD/FIXED/source/work/callback discrimination, full LOCAL and final49/Word/schema/installed/resource/CI/SemVer/F321 obligations remain unchanged and unperformed here. No product, status, progress, Cargo, tool probe, target, commit or publication action occurred.
