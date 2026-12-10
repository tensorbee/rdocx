# F-X365, Return original qualified paragraph locations from template formatting

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X364
**Test gate**: regression

Canonical complete revision3 draft adopted by the INT after full candidate/HANDOVER read and actual qualified-source custody authentication. The private candidate remains immutable evidence. The INT owns approval, dependencies, status and claim. This normal designer qualification is not independent review or implementation completion. Corrected F342 composition uses actual reviewed source644b3f7f, text77b779b1 and paragraph-properties66decbf9, without an unapproved lower bridge. Formal implementation must use actual integrated provider source and its normal lifecycle, not a whole prototype Native file.

## Problem

Public queries return a checked canonical paragraph identity while first template inventory can retain raw q XML. Existing formatter delivery at the actual Native format_program_execution sends that raw internal fingerprint, so a successful render returns a stale location on the unchanged initial document. The preserved original public witness and fresh actual Base both demonstrate this. On the current corrected342 provider, the identified original Native Base binary still has2wPASS2qFAIL, including primed and independent unprimed documents. Both q values render correctly but full original equality/lookup fail. Compile failure or new-private-API absence is not this RED.

## Spec reference

- docs/hld/14-development-backlog.md, F-X365/Q-S961-INT-95 original public qualified formatter identity and unchanged Source/resource roles.
- docs/hld/10-bindings-spec.md, Native template formatter original-paragraph contract, physical order, paths/occurrence and staged callback failure.
- docs/hld/04-opc-and-packaging.md, checked story identity, actual read/writer factories, opaque/namespace preservation and Source authority.
- Actual F331 source71b2cb7d/LOCAL891151da and F364sourcef42f75d3/LOCAL7baf0ca2. Actual own BOM/local-k caller consumes modeled namespace-owner physical spans, independently of prospective363table-child work.

## Approach

Keep every TemplateProgram.story and TemplateProgramItem.location as its existing internal Source/edit identity. Build an operation-local HashMap from COMPLETE internal original ContentLocation to COMPLETE actual public original ContentLocation. Only TemplateFormatContext.location delivery reads this map. No fingerprint is zeroed, no stale validation is weakened, and no Source is derived from the map.

In render_grammar, after the existing frozen ScopedWordOperation inputs and actual clone_for_staging, capture the original's CURRENT MainBodyScans before first ingress, only when formatter is Some. Run the existing first scoped program factory. After it succeeds and before staged normalization, collect projection metadata from the actual immutable original document argument and its paired actual candidate, Source handbacks and first programs. Validate all original program keys before installing the formatter. Use the current public writer on the isolated cache snapshot. Drop its temporary XML/cache results, retain only location metadata.

The actual proposal does not add an original_document field to TemplateWordLineage and does not clone a whole Document. The existing render parameter and exact clone/factory call establish the original object relation. The lineage retains its existing producing Source responsibilities. The local cache snapshot supplies only the exact pre-ingress read-view memo, never input membership or writer permission.

Exact private seams in existing document.rs. The first method belongs to TemplateMainSources and the next two belong to Document:

```rust
pub(crate) fn capture_callback_view(
    &mut self,
    document: &Document,
) -> Result<()>;

pub(crate) fn template_callback_locations(
    &self,
    initial_candidate: &Document,
    initial_sources: &mut TemplateMainSources,
    original_programs: &[crate::template::TemplateProgram],
) -> Result<HashMap<ContentLocation, ContentLocation>>;

fn serialized_main_part_with_scans(
    &self,
    scans: &mut MainBodyScans,
    template: Option<&mut TemplateMainWriter<'_, '_>>,
) -> Result<(Vec<u8>, Option<MainPartBlocks>)>;
```

The last method contains the substantive existing writer and cache policy. Existing serialized_main_part_in retains its actual resource validation and live-cache lock and delegates there. Metadata validates the original model and supplies its private snapshot. Both use the same actual writer, namespace and memo checks. The no-record public span fallback uses the same lower write_part(Whole) producer, with marks affecting positions only. No publication Source, read receipt or quota comes from this helper.

capture_callback_view refuses a second still-present snapshot. The collector consumes it once. formatterNone does neither capture nor collection. Actual render invokes collection once. Internal correspondence failure is Error::Other and propagates before formatter installation, not a raw-location fallback. No new public or doc-hidden API, binding, default, unit, enum variant, crate, module, shipping file, trait, generic parameter or feature flag is added. MainBodyScans and immutable location data introduce no new public layout or Send/Sync constraint. Published Source/WordSourceMap types remain untouched.

## Concrete factory and physical join

The first main Source comes only from the existing actual first factory. Its original-part arm already validates the current complete model against the exact opened package input and consumes the actual initial part binding. Its current-model arm uses the existing checked current writer and actual returned-reader facts when present. Metadata does not replace either proof with string, model-value or byte equality. The caller is the actual original clone operation, not a cross-document matcher.

The collector additionally checks the complete current main model and main part name against that actual initial candidate. Existing scoped numbering publication explicitly retains the live model space. A changed candidate model must refuse even if an old Source still exists. The actual private consumer negative proves this, and its guard mutant compiles and fails that assertion.

Public main bytes come from the original current public writer on the captured CURRENT cache. Related public sources are the actual original package members selected by the same relationship and missing-part policy as related_story_sources. Factor that concrete selection into related_story_source_parts, preserving existing order, dedup and missing-member errors. Skip comments before payload copying, as formatter admission already does. The raw side uses the actual first main Source and paired related handbacks. Existing unscoped fallback remains explicit rather than inventing a Source. Related original/candidate member allocation identity is checked, not recovered from equal text or a name.

Both rosters use the existing qualified Native owner and range-paragraph readers. A private TemplateCallbackOwner stores checked StoryId, full physical range, parent-owner index, optional actual main body-slot/physical-cell route and paragraph location/range metadata. The ordered owner sweep establishes nesting without copying a path for every depth. Validate kind, owner index, physical parent, model route and direct/control paragraph grouping before installing full keys. Paragraph ranges must remain inside their actual owners. Every actual original program paragraph must have a complete mapping.

For modeled main cells, reuse modeled_main_cell_routes and the existing physical_table_cells walker. The latter accepts its existing concrete PhysicalCellNode root, so Table and actual block-control roots use the same physical row/cell traversal. Its old callers still pass Table roots. Count each model body slot once. Grid-span and vMerge grid aliases cannot select the first equal-looking cell. Two body slots sharing the SAME table Arc remain distinct physical occurrences. Existing qualified unmodeled paths retain their actual identity rule, no guessed model route is created.

An absent physical paragraph never acquires an origin from CT_Tc::new's synthetic default. Exact missing-p tc is a preexisting nonadmitted render witness, established separately on original Base and fixed, not positive coverage. The actual authored/default-empty sibling is admitted and correctly maps the nonempty second cell. Do not generalize the exact refusal to other imported states.

## Transport through normalization and allocation

Existing retain_original_template_locations and canonical_root_base keep full internal original keys through preparation and raw refresh. Body/row repetition uses those original programs. Notes keep actual note_origins keyed by kind, part and checked note ID. Never replace that with part-only or sorted-ID recovery.

Copied Header/Footer programs are parsed from actual allocated parts. Extend metadata only through the actual allocations and story_origins relation, after existing parsing, copied-Field refusal and numbering validation, before copy formatting. Chosen private helper in existing template.rs:

```rust
fn inherit_template_callback_locations(
    original: &TemplateProgram,
    copied: &TemplateProgram,
    locations: &mut HashMap<ContentLocation, ContentLocation>,
) -> Result<()>;
```

It validates actual paired root kind/owner, range cardinality, table-row context, item kinds and child hierarchy. Each copied full internal key maps to the already-qualified original public value. Validate the pending batch and conflicts before installing any entries. The caller obtains original only from the actual registered allocation chain. The actual copied-header/footer and genuine copy-of-copy tests prove original public part/fingerprint transport. A copied-key mutation compiles and fails both tests. Source bytes, rename policy, named Field refusals and credit remain unchanged. Newly proposed F339 late producers remain an explicit final composition rider, not an invented completed proof or dependency cycle.

## Source, cache and bounded work

No temporary public XML is passed to with_template_word_inputs, source_part, source_current_word_record or a producing factory. No metadata entry or retained snapshot is registered as Original/current/Field input. The snapshot is consumed and dropped. Map values have no registry, callback authority or Source capability.

This isolation has actual necessity evidence. Replacing only the snapshot reader with the live public cache compiles and makes one Field block record identity change, while the other3blocks and the same opening remain. Both current/next-operation controls fail exact input-set retention. That negative did not execute later budget continuation, so it does not prove allowance growth. Fixed isolated reads preserve exact same-operation record identities and two successive operations each retain1paid Field copy before sticky refusal, with and without metadata. Ordinary32copies and foreign-operation refusal also pass.

Account explicitly for one temporary canonical main Vec, cloned cache head/tail and record frames, Arc slot vectors, two qualified location rosters and complete key/value strings and index-path capacities. The map retains no XML or program clones. Actual memory logs report entries, HashMap capacity, entry struct size, key/path payload capacity, public main capacity and snapshot frame capacity, excluding allocator overhead. Related payloads borrow actual members. The1MiBunrelated part is not inventoried for callback metadata.

The join is an ordered owner/paragraph sweep plus complete-key hashing, with no document, part or owner rescan at callback delivery. Hash cost includes actual key bytes. Existing Native readers retain their own excerpt, namespace-snapshot and admitted nesting costs. Do not describe those inherited readers as an unproved single whole-file event pass or claim overall O(NlogN) independent of namespace context. Namespace/scanner temporary work is distinct from final map metadata. Existing qualified depth/admission limits stay unchanged. Source/Field ledgers do not fund metadata with extra credit. Actual zero/one/32callbacks show one metadata factory per render, not one per expanded callback. Final integrated RSS/timing/resource union stays due.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
| --- | --- | --- | --- |
| Original qualified identity | Document::stories, story_items, story_range_paragraphs, story_range_paragraph_snapshot | Actual original public current writer and checked owners, complete ContentLocation | Before render, callbacks, original lookup |
| Frozen first ingress | render_grammar, TemplateWordLineage::clone_for_staging, template_programs_scoped | Actual initial Source/member handbacks and complete current model, no metadata authority | Freeze, first factory, collection |
| Current main read cache | serialized_main_part_in and serialized_main_part_with_scans | Shared existing concrete writer, snapshot only for metadata | Unprimed/primed, current mutation, next operation |
| Body and table repetition | retain_original_template_locations, canonical_root_base, evaluate/replay programs | Internal original keys retained through preparation and expanded copies | Legacy, versioned, formatter, save/reopen |
| Header/Footer allocation | actual allocation drain, story_origins, inherit_template_callback_locations | Checked actual source/destination chain, not part-only recovery | Simple copy and real copy-of-copy |
| Notes | template_note_identities, note_origins, existing bindings | Actual kind/part/noteID, original program | Repeated notes and actual current supported replay |
| Delivery | format_program_execution, TemplateFormatContext | Map lookup only, path/occurrence/value/property policy unchanged | Actual final physical callback order |
| Other surfaces | render_template, render_template_versioned, formatterNone | No capture or map for None, same existing publication/error gates | Output bytes and atomic errors |

## Behavior contracts and evidence

Existing public Rust signature remains Document::render_template_with_formatter(&Value, &mut dyn FnMut(&TemplateFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>) -> Result<usize>. TemplateFormatContext keeps location/path references and usize occurrence. Existing story_range_paragraph_snapshot(&ContentLocation) -> Result<StoryItemSnapshot> resolves the original location on the unchanged original document. No Python formatter callback, WASM or CLI operation is added. No storage units, numeric conversion, schema placement, collection default, setter or SemVer surface changes.

Both callbacks from one repeated physical original must return that SAME complete original key. Distinct originals remain distinct even with identical text, fingerprints or shared model Arcs. Expanded output owner/index never replaces original owner/index. Callback ordering, expression spelling, values, properties and atomic document publication retain existing behavior. Map collection validates original program coverage before enabling formatter. Actual allocation correspondence is validated before each copied program can format, with no raw-key fallback.

Preserve existing admitted XML variants and the exact existing refusal boundaries. Prefix aliases, local declarations, opaque payload, multibyte text, meaningful interior FEFF and a single leading mark keep their qualified read/writer rules. An absent physical paragraph never receives synthetic origin. Current scope/shape is checked through actual model/source factories, not an opening token, equal text or arbitrary old/current package bytes.

Default namespace evidence is deliberately exact. Under corrected342, the3remaining mark/declaration forms were actually executed for modified and no-tag input, both ordinary and formatter. All12full observation lines equal a distinct pre-F365 Native Base composed with the SAME corrected342. Each preserves qualified2paragraph read/save, returns the same first default-shadow render error, has0callbacks, and preserves complete saved before/after bytes. The earlier plain/no-declaration4observations remain separately pinned historical evidence. This closes the former unexecuted-form qualification, not a blanket unsupported policy. No successful Base no-tag render was converted into a metadata refusal. Any newly admitted provider state must retain admission, never inherit an unrelated refusal by message text.

The precise missing-p tc and current-tab-with-unrelated-CUSTOMField witnesses are separately established old-Base/fixed refusals, not desired successful output or general limits. The authored/default-empty sibling is admitted and retains actual original owner1. Current fieldless tab/break/direct assignments prove held stale, fresh valid and complete fresh public callback identity. Actual reached Field copies and cache-input roles are tested separately. Current cached-Field and copied-Field/new-producer acceptance follows actual admitted provider behavior, with named final composition riders retained. F365 cannot remove an existing guard or introduce blanket refusal to close one of these rows.

## Dependency readiness

F331 and F364 are actual LOCAL providers. The own-prefix BOM/local-k gate uses nested_modeled_namespace_owners -> modeled_owner_piece_spans -> namespace_owners_from_spans on physical original bytes and passes independently of prospective363. The364edge is actual source/caller/positive evidence, not a newly executed provider-negative claim. No reverse363dependency.

This qualification uses exact reviewed F342 source644b3f7f, text77b779b1 and pPr66decbf9, after independent microscope pass2zero. Its canonical integration and LOCAL status remain INT-owned and must be rechecked before actual claim. Only those2lower files were composed, no Core/Field/Source API/quota changes. Future worker must inherit actual current integrated342 source and all intervening canonical work, not overwrite it with an old Native file. F342 composition is a required current-prefix/risk qualification, no claim of delivery from the prototype.

F363 owns the complete public consumer on actual integrated365 later. Current prospective72evidence uses separately recorded exact3line363table-child delta with unchanged fixtures, then removes it before the own-prefix gate. F353/F362/F333 and proposed F339 behaviors are separately owned, no readiness shortcut or dependency cycle. Design review and approval do not imply implementation readiness.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
| --- | --- | --- | --- | --- | --- |
| A1 | Exact q/w public OPC input, independent expected doc, primed/unprimed | q defect RED on actual Base, fixed full equality and original lookup, count2/value parity | Public main callbacks | fx365_unprimed_q_callbacks_are_checked_original_locations and three paired controls | Reproduce on actual claimed Base |
| A2 | Duplicate/nonzero cells, nested tables, grid/vMerge, SAME table Arc in two body slots | Each physical original remains distinct, no grid/value/pointer-only join | Main cell callbacks | fx365_physical_distinct_cell_and_default_controls, fx365_shared_model_arcs_keep_distinct_original_physical_slots | Actual Native integrated union |
| A3 | SDT block/cell/row, opaque neighbors, empty sibling, namespace/decl/mark/default forms | Existing admission and full original identity, exact read/save/refusal boundaries, no fake synthetic origin | All admitted first-factory owner shapes | fx365_admitted_control_and_opaque_contexts_preserve_original_owners, fx365_actual_current_main_namespace_forms_have_full_original_identity, fx365_r3_default_three_forms_public_parity, empty controls | No broad default or imported-state inference |
| A4 | Actual typed tab/break, direct assignment retaining scope, current Field/provider state | Actual current public original, held stale/fresh valid, no old opening substitution, preserve provider admission | Current main factory and callbacks | fx365_admitted_fieldless_current_edits_use_fresh_original_locations, exact current-Field refusal control, Field/cache tests | Current cached-Field and changed-provider composition in final Source/Native union, no acceptance dropped |
| A5 | Real Header/Footer remap copies, nested copy-of-copy, original notes and checked IDs | Full original part/owner/fingerprint through actual chain, not new copied key | Allocation drain, note bindings | fx365_actual_copied_header_footer_and_notes_keep_original_public_locations, fx365_nested_actual_header_copy_chain_keeps_checked_original_identity | New339late producers and copied-Field providers remain named final composition riders |
| A6 | Frozen Source/Field input, ordinary, reached Field, foreign and exhausted operation | Exact input identities, same budgets/roles, sticky refusal, no metadata promotion | Actual factories and operation continuation | fx365_metadata_preserves_same_and_next_operation_field_budget_and_authority, fx365_metadata_does_not_renew_field_work_in_a_later_operation | Final generated/Source/resource native matrix |
| A7 |0/1/32expanded callbacks, false/empty controls, formatter changes | Counts, physical order, path/occurrence and values/properties unchanged | Legacy/versioned/formatter | fx365_repeated_delivery_and_error_keep_original_identity_and_atomicity, seven-owner and72controls | Final full Native/binding union |
| A8 | Changed candidate model, missing program key, callback second error, invalid source/data | Checked refusal before unproved map use, atomic model/package, original locations remain valid | Collection and delivery | fx365_first_factory_correspondence_requires_complete_model_and_program_coverage and callback error test | Formal worker staged/error checks |
| A9 | Same admitted input with/without no-op formatter, opaque/unrelated bytes | Same saved bytes, None collects no metadata, context alone changes | Nonformatter and save/reopen | Physical/current/copy byte comparisons and1MiBunrelated case |49hash check on final integrated source, no baseline write |
| A10 | Plausible wrong delivery/owner/view/copy/cache/model/coverage variants | Actual compiled semantic kills, exact restore and final positives | Shared map/factory guards | M1-M7, fresh current342M1/M6, bounded five-mutant applicability | Rerun affected mutants after implementation changes |
| A11 | Actual current canonical claim and reviewed bytes | Strict scoped floor, listed HLD intent, independent microscope0D0S0N, reviewed integration before363 | Formal worker/INT | Exact fresh worker and normal lifecycle, not this draft | All final debt retained until actual sprint acceptance |
| A12 | Repeated callbacks, unrelated1MiBpart, complete key/cache capacities | One original main capture per formatter render, no per-callback XML scan, explicit existing-reader/cache cost, no new quota | Metadata factory and map lookups | Actual factory/capacity logs and Source/cache discriminators | Final quiet-window RSS/timing/resource union |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
| --- | --- | --- | --- |
| Preserved semantic RED | Exact public constructor, q/w, independent expected, both callbacks | Base q staleness versus fixed complete original | Raw delivery/zero fingerprint |
| Physical equality trap | Equal-looking cells and identical shared model Arc, nonzero owner | Distinct actual keys and original lookup | First equal cell, pointer-only or grid alias |
| Current state | Held/fresh, actual tab/break/direct edit, same scope | Callback follows fresh current public original | Old package/opening metadata |
| Namespace | w/q local-k plus mark/decl pairs, all4default forms with exact paired Base attribution | Accepted forms keep locations, exact refused forms keep full error/atomicity observation | Prefix normalization or blanket default refusal |
| Copy | Simple Header/Footer6callbacks, nested9callbacks/3headers/3footers, note5callbacks/3notes | Actual complete original through logged copy chains | New copied part key or part-only note origin |
| Roles | Field1copy before sticky refusal, ordinary32copies, two successive operations, foreign | Metadata changes no enrollment or budget | Live cache input churn or borrowed authority |
| Work/errors |0/1/32callbacks plus unrelated member, second callback error, model/program mismatch | One collection, byte parity, staged atomic refusal | Per-callback scan, fallback or partial publication |
| Consumer composition | Unreduced48body+24related across legacy/versioned/formatter, loop-only and scalar, plain/marked | All72current-provider cases pass full assertions, no exclusions | Example-only fix or reduced callback checks |

No unavailable Word/oracle performance evidence is replaced by internal agreement. No new input schema, default, field capability, Source eligibility or quota is chosen. Future provider changes invalidate affected evidence and must rerun exact composition. Compilation failure is never a semantic RED or mutant kill.

## Rejected alternatives

- Deliver raw key or normalize/zero its fingerprint. Violates actual public original lookup and stale validation.
- Choose first equal text/cell or infer Original from a part name. Distinct physical and actual allocation tests reject it.
- Mutate internal TemplateProgram keys to public view. Those remain actual Source/edit coordinates, so a delivery-only projection is required.
- Clone a whole Document or every original program XML. Retains unnecessary models/payload and complicates Source/cache ownership.
- Read through the live public cache. Actual M6 replaces a Field block input identity, despite same cardinality, so use isolated CURRENT snapshot and shared substantive writer.
- Reinitialize cold/default cache or grant read XML Source membership. Public current read-view policy and frozen enrollment must remain exact.
- Repair Source budgets, default admission, Core/Field grammar or proposed producer work here. Separately owned providers and named final riders remain, no allowances or blanket unsupported fallback.

## Test plan

**Test gate**: regression. Add source-bound tests to existing Native document/template modules, no new shipping binary/file. Private prototype evidence is not a claimed implementation. Formal worker reproduces actual current-Base RED and fixed GREEN and uses exact test names above with strengthened complete identity/lookup assertions.

| Timing | Category | Test | Asserts |
| --- | --- | --- | --- |
| local scoped | regression | cargo test -p rdocx --lib fx365 | All21qualified own-prefix cases on actual corrected342, complete original and refusal boundaries |
| local scoped | regression | Exact preserved q/w Base four controls | Actual2wPASS2qFAIL on current-provider Base, fixed4PASS |
| local scoped | Source/resource | Two Source/Field/cache tests | Exact records,1/1paid copy, two operations, sticky/foreign, no XML enrollment |
| local scoped | mutation | M1raw delivery, M6live cache | Fresh actual current-provider compiled kills, restore and positive |
| local scoped | mutation | M2/M3/M4/M5/M7 | Reuse only exact unchanged boundary evidence or rerun affected variants, never a compile kill |
| local scoped | strict floor | check -p rdocx --all-targets, clippy -p rdocx --all-targets --all-features -- -D warnings, fmt --all --check | Actual current source, no inherited lower-lint waiver |
| local scoped | policy/prose | prose_check.py,26adapter check, git diff --check on claimed worker | Source/plan discipline, no generated adapter drift |
| final sprint | prospective consumer | F363strong48+24 on actual integrated365ancestor | No exclusions, full original callbacks plus all existing values/order/namespace/save-reopen |
| final sprint | composed providers | Actual Field/current/copied-Field and new339producer paths | Preserve all original acceptance, no provider falsely credited from prototype |
| final sprint | risk/oracle | /verify --full and accumulated Native/Python/bindings/Word/Source/resource/RSS/hash49/CI/three-hostSemVer union | Successful identified final source and all mandatory riders, once |

Scoped commands use required locked/offline/jobs2,8MiBstack and pinned toolchain. Semantic opt1 prototype evidence is not default-profile timing or native Word parity. Final hash49remains unchanged and due. User's Word session and release/push authorization rules are not altered.

## HLD impact

- docs/hld/04-opc-and-packaging.md, actual original/public physical correspondence and read metadata versus Source/writer authority.
- docs/hld/10-bindings-spec.md, complete qualified original formatter context, current/allocation lifetime and unchanged binding surface.
- docs/hld/14-development-backlog.md, actual F331 and F364 dependency ownership, with no reverse F363 edge.

## Risk routing

| Trigger | Local obligation | Final integrated rider |
| --- | --- | --- |
| Cached projection and fact-changing publishers | Exact current model/source correspondence, held/fresh invalidation, live-cache necessity and two-op enrollment | Source/native mutation and resource union |
| Shared semantic consumers | Main/cell/related/copy/note, actual caller contexts and both full callback locations | Actual363and provider composition on reviewed ancestors |
| Parser/serializer and namespace/default grammar | Preserve opaque bytes, qualified owner ancestry, accepted variants and exact refusal atomicity | Native/Word roundtrip and full risk union |
| Bounded read work | Actual capacities, inherited reader costs and one collection per render, no extra Source budget | Quiet-window RSS/timing and required Source resource ratios |

Read risk-routing, differential-testing composition guidance, HLD04/06 parser discipline and HLD10 public formatter semantics. No new public API, crate graph, unit/font/feature flag or binding change. Public API/packaging/SemVer final union remains due where the sprint requires it, no per-story whole suite repetition.

## Hash harness

Expected unchanged. F365changes only delivered formatter location metadata. Same callback behavior keeps model, package and saved bytes unchanged. No source byte or nonformatter route alteration is intended. Actual paired output assertions support the expectation, final integrated49check remains mandatory. Never re-record a baseline.

## Implementation checklist

- [x] Actual current-provider public semantic RED, fixed original identity and qualified lookup.
- [x] Exact corrected342composition and all3remaining default forms with distinct paired Base/fixed source and12full observations.
- [x] Physical/current/allocation/notes/roles/cache/work/error local discriminators at named pins.
- [x] Fresh current-provider strong72and M1/M6, exact restores, bounded other-mutant applicability.
- [x] Final own-prefix restoration, check, strict Clippy, own21, formatting, adapters and qualification source freeze.
- [x] Independent different-author contract closure and INT approval, no self-review.
- [x] Actual completed providers inherited by fresh claimed worker/target, formal implementation/HLD, independent microscope and scoped local gate.
- [ ] Reviewed integration and actual final consumer/sprint union, no completion from this candidate.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
| --- | --- | --- | --- |
| Q-S961-INT-95 | F365A1-A12, F363original context | Use smallest Native physical-original projection with no Source authority or broad cache | Answered by standing user/INT ruling and actual bounded prototype evidence |
| Q-S961-INT-95 dependency | F365/F364/F363 | Include actual331+364, no reverse363edge | Answered by INT after actual own BOM/local-k caller gate |
| Q-S961-INT-95 qualification | F365A3/A6/A9,342/363 | Complete exact corrected342and3defaultforms before eventual approval | Authorized and executed, actual result records retained |

No unanswered product choice or new API authorization is requested. This draft is complete for independent contract consideration only after the final qualification freeze below. It is not approved, claimed, independently reviewed or LOCAL. Deferred actual canonical lifecycle, consumer/provider composition and final native/oracle/resource/Word/hash/CI/SemVer riders are explicit acceptance work, not omitted scope.

## Qualification evidence and limits

Exact producer identities, actual outcomes, source358guards, binary hashes and command/profile are in qualification-r3 receipts. Corrected342provider text77b779b1/pPr66decbf9 is pinned independently of Native metadata. Current-provider Base q/w2PASS2FAIL, fixed own20/21PASS, all12remaining default observations exact equal, strong23/72PASS and fresh M1actual14PASS9FAIL/M6actual0PASS2FAIL are retained separately. M6negative proves record-identity churn, not unexecuted allowance growth. Five other mutants have unchanged11Nativefunction/fixture boundaries and actual unchanged copied/nested context vectors, not a claim that all lower behavior is unchanged.

Old R2archive5405files/abed6817and all its prior failures remain immutable. New qualification does not relabel old Source/interpreter/artifact evidence. No F320expectation adjustment was needed by the focused gates so far. If formal current-source checks require it, inherit the exact reviewed18rows/comment from actual342integration while retaining actual364and365code. No whole Native transplant.


Final qualification source phase ENDED on 2026-11-15 at04:14:20Z. All product/test ownership returned to INT. Exact final own prefix has no prospective363patch or fixtures. Check0, strict rdocx all-target/all-feature Clippy0,21PASS0FAIL0IGNORE, workspace fmt0,26adapters in sync and changed-Native whitespace clean. All358source hashes exactly match each final Cargo receipt and read-only gate. FINAL-OWN-SOURCE/source358.json hashes4c05d0f0. NativeDoc e2f16238 and Templatefe5af81c remain separate from reviewed342text77b779b1/pPr66decbf9. F365-only-native.patch excludes lower provider changes and prospective363. No F320expectation rows were changed. SOURCE-LEASE-ENDED-R3.json is the explicit ownership receipt.

R3 is complete as a private candidate for independent different-author contract closure. This is a proposed contract supported by prototype evidence, not formal implementation readiness or a claim that deferred final acceptance has run. Parent reconciles actual integrated provider/dependency identities before approval and a fresh claimed worker. Current/source edit plus cached-Field paths that refused equally on original Base retain their exact admission limits and future provider-composed acceptance, never a successful intended-output substitution. Actual363on actual365ancestor owns its strong72shipping gate. NativeAll, PythonAll, Word16.115, final Source/resource/RSS/timing, all49hashes, hosted CI and three-host SemVer union remain final integrated riders.

## INT qualified revision3 adoption and genuine LOCAL gate

The INT fully read all240 candidate lines and HANDOVER1211c592. Immutable138file
qualification manifest30c94671 and all358live source identities authenticate.
Complete5546file durable custody checkpoint manifest
`6ecd0405e56a7a6254547a34b146997ed0afac31c05b214c9f80c53632378d7a`
preserves the whole current private source and old evidence. This draft records
proposed intent, not independent closure or API/implementation approval.

Actual F342 source0b24731d is now reviewed and genuine LOCALdone at7d43e84e,
with all24 canonical focused assertions and both256test/2skip policies passing.
Actual F331 and F364 providers are likewise LOCALdone. The qualified private
producer e2f16238/fe5af81c uses exact342lower77b779b1/66decbf9. A formal claim
must inherit these actual ancestors and every later canonical change, re-pin
current factories and Source/cache/physical readers and use a fresh worker and
exclusive target. No whole old Native transplant or old target reuse.

For F363 and any formal consumer, the proposed genuine LOCAL provider gate is
the actual claimed-Base compiled semantic q/w identity RED, fixed own21 complete
original-identity/refusal assertions, physical/shared-Arc/current/read-cache/
header-footer/note/allocation/atomicity and exact Source/Field two-operation
controls, precise shipping mutants with exact restoration and rebuilt GREEN,
required HLD04/HLD10/HLD14 intent, affected strict scoped checks and independent
implementation microscope until0defects0smells0nitpicks. Consume only exact
applicable prototype evidence and refresh changed current/provider boundaries.
The current qualified prospective72 and five old-mutant scopes retain their
actual attribution, not fictional claimed-source execution.

Only actual reviewed integration and earned focused interaction checks, passed
status policies and this source ancestor in the consumer Base can set dependency
state completed/done with active owner cleared. The plan remains approved at
that future checkpoint, with A4/A5 named changed/cached/copied-Field and new339
producer composition, actual F363 strong72on actual365ancestor and all final
Source/resource/schema/binding/Python/CLI/WASM/Native/Word16.115/hash49/hostedCI/
three-hostSemVer/RSS/timing/risk/full verification/review/delivery still pending.
Delivery ledgers wait for actual final acceptance. No oracle-only gate, candidate
pass count or reviewed status substitutes for this LOCAL implementation gate.
This section requires independent contract closure and explicit INT approval
before it can be used. It supplies neither by its presence.

## INT approval after independent contract pass1

The INT fully read independent nonauthor report
`fa58b3f88dcb19db3e36f8b82863ceae8bb2fb82cef9ceed01e349d946857515`,
which reports0defects0smells0nitpicks. It independently authenticates138qualified
files,5546durable files and all358final source inputs, inspects the complete
Native/Template production and test diff, and replays genuine current-provider
Base2PASS2FAIL, own21GREEN, strong48+24, paired12default observations, freshM1/M6
and allfive historically scoped mutants. Evidence boundaries remain exact.

The INT approves this complete revision3contract and its explicitly named
genuine LOCAL original-callback provider gate. This closes design only. The
actual claimed current Base, fresh worker/target, committed semantic RED/fixed
GREEN, Source/cache/physical and applicable mutation proofs, HLD04/HLD10/HLD14,
strict scoped checks, independent implementation microscope and reviewed
integration remain mandatory. F365is not claimed or implemented by approval.
The actual canonical prefix must include current342/364and any intervening360
or other providers, with affected qualification refreshed rather than old whole
Native replacement. No public API, Source authority or numeric allowance change.

Keep every A1-A12and named cached/current/copied-Field/new339/actual363strong72
composition and final Source/resource/binding/Native/Word/hash49/CI/SemVer/RSS/
timing/risk/verification/review/delivery gate. Only the actual approved LOCAL
implementation route can later complete dependency status. This plan remains
approved through that checkpoint and final delivery records wait for final
acceptance. Approval-state policy follows this metadata transaction.


## Formal implementation closure and sprint-final-acceptance preparation

The formal worker inherited actual completed331/364/342/360providers at claimed
Base0d1092e4963390240d415c9e8a637f7bb9d693ed. Its tests-only commit is6b7092d0,
and reviewed source head is3c298ab84da9dc4842571c4171e1cc11253b8cf7. These are
actual formal implementation results, separate from the historical qualified
prototype and its candidate-readiness statements above. This plan stays
approved. No delivery completion or consumer-unblocking status is set here.

Actual unchanged-product public4compiled with2wPASS2qsemanticFAIL on complete
original identity and lookup. Fixed own21and exact-restored rebuilt21each pass
with0failures0ignored. All7precise mutants freshly compiled and failed their
expected semantic assertions. Check, strict all-target/all-feature Clippy,
formatting, prose,26adapters and diff gates pass on final358source inputs.
HLD04/HLD10/HLD14intent was implemented before source freeze and review.
No product source or HLD intent changes follow that reviewed source head.

Independent nonauthor implementation microscope pass1reports0defects0smells
0nitpicks, reportec649022348673cf93aac293dc0040693ec88e4b5f008b8c82d32391379a3f50.
It authenticates all136evidence files,5010tracked files and358compile inputs,
examines all affected callers and independently replays BaseRED, fixed/restored21
and all7fresh mutants. The two preserved wrapper failures remain orchestration
observations with authenticated supplemental actual outcomes, not hidden product
failures or substitute test results. Review is separate from design closure.

Final Native7d30bfdd/Templatefe5af81c and allother356claimedBaseinputs remain
unchanged. Source358manifest6e5657a3, trackedmanifest39e5dc54 and evidence
manifest3e5e3469bind that reviewed state. The49entry baselinea15fbb00is unchanged.
No fresh Cargo, hash, Word, oracle or resource campaign is run for preparation.

Local implementation checklist is closed. Reviewed integration, focused
interaction checks and any genuine LOCAL provider decision belong to INT after
actual integration and status-policy success. A1-A12remain intact. Keep A4
current/cached-Field and A5copied-Field/new339composition, actual F363strong48body
and24related on actual365ancestor, all final Source/resource/schema/F286/
NativeAll/Python/bindings/CLI/WASM/Word16.115/RSS/timing/hash49/hostedCI/three-host
SemVer/risk/fullverify/sprintreview/delivery riders pending. No pending intended
output is replaced by a refusal control. Delivery ledgers, completed plan status
and final acceptance claims wait for the actual final union.

## Actual integrated genuine LOCAL original-callback provider

Actual integrated source58ba4556is byte-exact on all358compileinputs to independently reviewed formal3c298ab8. Existing formal compiled Base2PASS2FAIL/fixed21/restored21/sevenfreshsemanticmutants/strictscopedgates remain applicable, no unnecessary rebuild or target sharing. Thirteen new focused inherited342360364/F320writer/cache/physicalowner assertions pass using the authenticated exact-source executable1533dc27. Independent implementation microscopeec649022has0defects0smells0nitpicks. Reviewedstatuspolicy actual256tests2skipped0 in79.943s, elapsedprovenanceonly, no performanceclaim.

The approved genuine LOCAL gate is satisfied. Dependency status may complete with activeowner cleared and this planremainingapproved, actualsourceancestor required before F363claim. No final acceptance follows. Actual F363strong48body+24related execution, A4current/cachedField/A5copiedField/new339and all final Source/resource/schema/F286/NativeAll/Python/bindings/CLI/WASM/Word16.115/hash49/hostedCI/three-hostSemVer/RSS/timing/risk/fullverification/sprintreview/deliveryremainpending. Final checklist and deliveryledgers wait for actualfinalunion. Completedstatuspolicy is separately recorded.
