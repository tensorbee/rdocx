# F-X354, Write generated note items with only destination-missing namespace bindings

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X342
**Test gate**: regression

Private DOC-ONLY reconciliation proposal for the sole existing F354 plan. Original author text and exact canonical plan remain preserved in this packet. Read actual original s961-f342-design-1/HANDOVER.md and the current approved F342 provider. This candidate corrects stale provider/source facts and states a concrete prospective final-bound assembly route. It is not authoritative until INT adoption and remains draft. No product source, prototype, Cargo, target, canonical status or commit change occurred. A different actual agent must review the proposal.

## Problem and actual evidence

Original numeric source citations below are historical pins. Current callable inventory and exact current input hashes are in the reconciliation section and packet.

F342's F1-footnote-pict witness adds a new footnote to a part holding retained VML picture content. The new wrapper redundantly closes Word/relationship bindings already held by its actual destination root. The actual witnessed part is1214bytes/hash eedf41d4, two redundant generated footnote declarations, saved/reopened on both historical Base/prototype. The fixture is custody probes/fx342_probe.rs:585-595 and original logs/proto-probe.log:1333-1341. This is inherited observation, not a new current-source execution, endnote result or fixed GREEN.

Current Native document.rs:18225 serialized_note_fragment writes one note inside a synthetic full notes part, reads that source-root scope and closes it onto the selected item at18241. The additive footnote publisher32663-32705 later appends it under a different actual destination root. The scoped companion18245 uses actual model/source/lineage producers, selects an item and closes its source scope too. Existing generated endnote/special-item callers share the ordinary helper. Existing producer note XML is outside the removal rule.

## Spec reference

- docs/hld/14-development-backlog.md:9807-9819, registered Q-S961-INT-66, S/F342/regression and ordinary/scoped additive plus endnote helper coverage.
- docs/hld/04-opc-and-packaging.md, namespace scope/preserved XML and scoped publication around2940-2978, plus existing note identity/additive publication contract.
- Approved canonical F342, emitted-scope-only retained-run/pPr publication, Source-role behavior and F354/F355 outside findings. It does not fix generated note wrapper closure or grant final replay scope.
- Existing Native serialized_note_fragment/in, append_story_fragments_to_root18450, append_story_sources_to_root18492, flush_dirty_related_story_models_in32630-32752 and ordinary create_endnote_at41132-41206.

## Dependency readiness

F342 is actually integrated at0b24731dd37d4d2bf0543679e3db387e692dd4dc with genuine LOCAL checkpoint7d43e84e. The approved provider records reviewed source644b3f7f, prepared tipe4743137, independent implementation microscope pass2report7bd356965e64c48ba00cb7394fbdcf70c0c2197a8698b668f5e465971045e293 and actual merged24focused assertions. Shared CURRENT_SPRINT and BACKLOG mark F342done. Its plan remains approved with all named final riders, literal hash checker not GREEN and49immutable baselines. This removes only the former missing-implementation blocker. It supplies no F354RED, repaired GREEN or representative ordinary/scoped/endnote composition.

At future claim, authenticate the actual F342 source ancestor and current lower/Native/Field files again. Current source pinning and exact source excerpts are in the accompanying DOC-ONLY packet. Historical document075a539d/lower27d5427f and original probe identities remain historical evidence, not current source pins. No provider worker or retired target is borrowed. Representative actual-provider constructor/map/namespace and consumer proof still blocks F354approval.

## Public and compatibility contract

No public signature, note ID/reference allocation, relationship resolution, separator/continuation-special ordering, text/value or API surface change. Existing add_footnote, create_footnote/create_footnote_at and create_endnote/create_endnote_at keep their current arguments/returns and publication behavior. Existing template/scoped additions preserve current Field/source/lineage admission and fallback. Python/WASM/CLI add no dedicated method. Actual existing delegates need final qualification where exposed.

Only generated wrapper closure changes. Newly generated footnote/endnote item declares a binding only when its actual destination root does not already bind that prefix to the same URI. Absent and rebound bindings remain locally closed. Aliased destination roots do not imply canonical w is bound. No main-document writer-root guarantee is assumed for a note part. Default namespaces and qualified attribute namespace rules remain unchanged.

All old note items/root attributes/retained paragraphs/raw content, even redundant producer declarations, remain byte-preserved. Only the new generated wrapper's known closure attributes are eligible for removal. Unknown producer attributes, quote/entity bytes, source scopes and inner declarations are untouched. An error leaves staged package/reference/model unchanged. Intended output delta is removed redundant generated closures, not QName/value/identity change. No release/version choice or current harness result.

## Approach

Use existing Native document.rs and tests, plus the proposed narrow crate-private visibility reuse in existing field.rs described below. No new public type/API/module/file/trait/generic/feature or lower API. Keep source-model note creation and lower closure/source policy unchanged. At actual append destination, read its qualified root/scope from the same actual bytes used by story_append_position, including Start/Empty root expansion and BOM/declaration. Never infer scope by part filename or a synthetic notes writer root.

Add one substantive private policy helper, proposed signature:

```rust
fn generated_note_namespace_edits(
    fragment: &[u8],
    kind: StoryKind,
    destination_scope: &BTreeMap<String, String>,
) -> Result<Vec<Range<usize>>>;
```

It accepts only a known newly serialized note-wrapper result at its existing internal call sites, validates the qualified expected footnote/endnote root, inspects root namespace attributes and returns surgical lexical removals where destination has the identical prefix/URI. The wrapper is generated, not an arbitrary producer-note root. Required local rebinding, foreign/default bindings and every nonnamespace byte remain. Start/Empty attribute ranges and quotes are taken from actual parser/source spans with physical displacement, never rebuilt with Attributes or normalized quoting. These are ordered disjoint deletion-only byte ranges in the complete generated fragment, not Field edits or instruction offsets. FieldSourceEdit is an existing private field.rs type, not an implemented document.rs API. The proposed deletion-range return uses the existing std::ops::Range import. Empty edits preserve the actual carrier under its current producing/transport contract, no invented authority.

For ordinary generated additions, apply these exact wrapper edits before final append and validate the combined destination part through its existing checked reader. A standalone item need not bind a prefix already supplied by its real parent, but no newly unbound item is claimed as an independently admitted document. Existing producer-root fragments and replacements keep their current path unless the actual wrapper is proved generated.

For scoped additions, retain the existing complete admitted generated item Source until final assembly. Omit only the planned declaration ranges while composing parent plus selected generated Source pieces into the actual bound destination. Do not materialize/re-admit a stripped unbound Source between those steps, and do not lower a scoped carrier to untracked bytes. Existing Source compose/repeat reservations and constructor/correspondence maps remain authoritative. A private substantive generated-note append path may consume this plan alongside actual parent/item Source ranges, reusing existing StoryAppendPosition logic. The exact proposed factorization and existing lower constructor boundary are stated below. Executable map/constructor applicability remains a prototype gate, not a new lower public API.

The same helper is the ordinary/scoped rule owner. Do not reuse a broad recursive declaration stripper across retained descendants. Do not broaden generic append_story_fragments_to_root or append_story_sources_to_root into cleaning arbitrary producer fragments. Scoped context/source ownership/sticky rejection occurs at existing producing boundaries, and required missing xmlns remains generated syntax without renewing Original/current input.

### Current callables and prospective final-bound assembly

The following are IMPLEMENTED current APIs, not newly proposed constructors:

- document.rs:18292 serialized_note_fragment(&CT_Footnote, StoryKind) -> Result<Vec<u8>> writes one synthetic notes part, selects its actual owner and closes the selected item against that source scope.
- document.rs:18312 serialized_note_fragment_in(&CT_Footnote, StoryKind, usize, Option<&ScopedWordSource>, &mut TemplateMainWriter<'_, '_>) -> Result<Option<ScopedWordSource>> uses actual source_model_note_from_read or source_model_notes lineage, selects via compose_sources and closes that complete selected Source. notes_model_read and unavailable lineage keep their current None behavior.
- document.rs:18559 append_story_sources_to_root(&mut ScopedWordOperation<'_>, impl Into<Arc<ScopedWordSource>>, &[Arc<ScopedWordSource>], &[u8], &[u8]) -> Result<Arc<ScopedWordSource>> retains the actual parent and fragments and invokes the existing lower compose_sources. Its empty-fragment path returns the existing Arc. Ordinary append_story_fragments_to_root at18517 returns Result<Vec<u8>>.
- Lower document.rs:7348 ScopedWordOperation::compose_sources(&mut self, &[(Option<&ScopedWordSource>, Range<usize>, &[u8])]) -> rdocx_oxml::Result<ScopedWordSource> checks same-operation sources, range/source maps, actual Word events, complete assembled input admission and actual copy reservation before materialization. This existing public doc-hidden API is sufficient to express the proposed bound assembly. There is no public ScopedWordSource constructor or Clone.

The following are PROPOSED Native-only private functions in the existing document.rs, not implemented or approved APIs:

```rust
fn append_generated_note_fragments_to_root(
    xml: &[u8],
    fragments: &[Vec<u8>],
    kind: StoryKind,
) -> Result<Vec<u8>>;

fn append_generated_note_sources_to_root(
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    parent: Arc<rdocx_oxml::document::ScopedWordSource>,
    fragments: &[Arc<rdocx_oxml::document::ScopedWordSource>],
    kind: StoryKind,
) -> Result<Arc<rdocx_oxml::document::ScopedWordSource>>;
```

Both own actual append preparation and publication assembly, not a forwarding call. They derive the expected footnotes/footnote or endnotes/endnote names from the two supported StoryKind values, preserve the existing invalid-kind error and use the same generated_note_namespace_edits rule. No generic imported-fragment caller silently opts into generated cleanup. Empty fragments preserve the existing ordinary/scoped return behavior and perform no gratuitous scope/plan work.

For nonempty additions, preserve the existing story_append_position validation first. Find the actual qualified notes root Start/Empty event in those SAME parent bytes, with the existing story_xml_source_displacement accounting exactly once. Obtain the root's decoded prefix map through existing story_namespace_scope_at at that real root offset. Use that one destination scope for this append's known generated wrappers. Do not use an item offset, synthetic root, main-part prefix policy or allocation-name lookup. Exact scan/namespace error priority and its bounded work are prototype obligations, not a new timing claim.

Ordinary append consumes each generated child's disjoint kept intervals directly into its existing parent splice/Empty-root expansion. A newly generated custom-mark or special-record REPLACEMENT consumes the same deletion plan against its actual destination scope before the existing owner-range splice. Those source-known typed replacements are included, while arbitrary producer replacement remains excluded. Complete combined bytes must reach the actual owning operation's checked full-part/factory boundary. The current generic ordinary append helper itself does NOT parse its combined result, and current additive flush installs bytes without an immediate new typed notes read. Do not claim those functions already provide such validation. The prototype must name the existing enclosing staged reopen/factory where it actually occurs, and expose any missing required validation as a concrete contract blocker before source approval. Do not separately parse an unbound stripped fragment or insert an unaccounted scoped reparse to disguise that gap.

Scoped append keeps every complete namespace-closed child ScopedWordSource alive in its Arc vector. Build a finite chunk list containing actual parent prefix, each child's kept source intervals around root declaration deletions, then actual parent suffix. Empty-root expansion keeps the existing actual generated > and closing-name chunks from StoryAppendPosition::Empty. Only the FINAL parent-bound chunk list enters ONE existing compose_sources call. Do not create a stripped child Source, call source_generated on stripped bytes, finish_source into untracked input or mint a new original/current role. Parent and children remain borrowed until composition returns. Its returned operation-owned Source carries the actual sliced maps/events/publication coverage and current copy reservation. Repeat/finish/put_related_source retain their existing caller locations and accounting. Existing eager ordinary additions produced alongside scoped candidates are not optimized away in this story.

Lexical planning must validate the generated root with the existing parser and decoded_story_namespace_declaration before selecting only same-prefix/equal-decoded-URI declarations. Required retained values keep their lexical quote/entity bytes. For surgical full-attribute ranges, the existing actual field.rs:16323 attribute_source_span returns name/value coordinates but is PRIVATE to field.rs. Proposed minimal Native-internal reuse makes only this function pub(crate), with the unchanged signature Option<(usize, usize, usize)>, after its real current field callers plus the new generated-note planner are reviewed. It is not a lower or published public API. The new planner consumes its name_start through value_end plus the actual closing quote, retaining surrounding whitespace and every other byte, after parser qualification and checked bounds. No code for this visibility change or planner exists yet. If that exact scanner cannot prove the admitted root grammar and complete spans, stop at the concrete contradiction and revise this private proposal before source work. Do not duplicate a second general XML parser or invent a public lower seam.

### Actual caller closure and exclusions

- Footnote additive flush document.rs:32801 takes existing related parent Source, current actual notes read and per-index producer lineage. At32848 it obtains the complete selected child Source, and at32874 it appends scoped sources only when all_sources remains true. At32886 its existing ordinary/fallback bytes path remains. Route ONLY known newly generated note wrappers in these two actual assembly branches through the proposed private append functions. No additions and full-new-part source_model_notes/to_xml paths remain controls.
- Ordinary endnote creation create_endnote_at at41337 builds missing_note_specials and the new normal item at41405through41411. Both use generated typed wrappers and the same actual endnotes destination scope. Keep normal/special ID allocation, order, styles, reference insertion, staged reopen and final commit unchanged.
- create_note_with_mark at41449 serializes a known newly authored wrapper at41516 and replaces its actual note owner range. set_note_special_record at41527 serializes at41616, then replaces a located special owner or appends at41629. Both use the same destination-qualified deletion plan, not generic producer-note cleanup. Positive/negative replacement controls are mandatory even though these callers do not invoke the new append helper on every branch.
- publish_fragment_note_staged_in at42137 accepts generic note XML and optional actual scoped parent/note carriers, with append and replacement at42188/42217 and source_notes validation on the scoped replacement. It has no generated-wrapper provenance parameter today. Keep it byte/source-policy unchanged in this proposal. A mere generated-looking root, equal bytes or producer note ID does not authorize omission. Any future proven generated caller needing this path requires explicit ownership/caller contract revision before inclusion.
- Current scoped tests scoped_document_factory_footnotes_keep_actual_read_and_malformed_fallback at62266 and scoped_template_selected_note_append_preserves_actual_legacy_drawing_policy at108165 prove existing constructors/call shapes only. The latter loops BOTH StoryKind values using the footnotes model as a direct test fixture. It does not establish a public scoped endnote producer. Ordinary create_endnote_at is the real public endnote route. No new public scoped endnote capability is promised.

### Representative proof required before approval

R1 must first reproduce the original F1fact on the exact F342-complete current source and declare actual expected byte removals, including ordinary zero/one/many and after-save next-addition. Historical1214byte output is not asserted current RED.

R2 must call both actual ordinary and scoped constructors/append paths for footnote and endnote direct fixtures on matching/absent/rebound/aliased roots, Start/Empty and BOM/declaration variants. The BASE and proposed product must have exact current source/config/artifact identities and real nonempty test discovery. Assert ordinary/scoped final bound bytes, decoded QNames, original byte preservation and namespace-required controls independently.

R3 must demonstrate the one final compose_sources admission, current/original/generated roles, returned maps/events and actual copy reservations. Include foreign-operation rejection, sticky refusal, a retained actual Field note, None fallback and no-addition identity behavior. Existing owned Source has no public clone/constructor, so actual operations and legitimate Arc loans must build the fixture. Missing APIs, type errors, print-only exit0 or earlier unrelated refusal are not GREEN or target credit.

R4 must cover actual custom-mark replacement, existing-special replacement and absent-special append, normal/endnote creation and generic producer/import/replacement exclusions. Each must keep exact IDs, note types, separator/continuation order, unknown nested/attribute bytes, references, held/fresh reads, staged atomicity and a second public mutation after save/reopen. M1toM7 and all A1toA9remain mandatory, with real mutation/restoration and source/error observations. No representative proof has run in this DOC-ONLY phase.

## Consumer map

| Rule | Consumer | Current identity/source boundary | Proof |
|---|---|---|---|
| Generated ordinary note | Additive footnote flush and explicit endnote creation/specials | Current actual root, generated wrapper, old note bytes retained | A1-A4 |
| Generated scoped note | serialized_note_fragment_in and final bound Source assembly | Actual reader/initial lineage, no foreign/new ingress | A3/A7 |
| Generic note import/replacement | publish_fragment_note_staged_in | Existing relationship/owner/source policy, no new root stripping | A5/A8 |
| Full new part/no additions | Existing complete notes writers/no-op append | Existing root declarations and copy/no-op behavior | A4/A8 |
| External surfaces | Existing Native/binding delegates | No new APIs or flags | A9 |

## Behavior contracts

| Input | Required result | Actual evidence |
|---|---|---|
| F1 generated footnote under matching w/r root | No duplicate generated w/r declarations, actual VML/relationship QName unchanged | Historical two-duplicate failure only |
| Missing or rebound destination prefix | Generated wrapper retains/redeclares necessary URI | Unperformed |
| Producer note/root declarations | Exact old bytes remain, no recursive cleanup | Source constraint, actual proof pending |
| Scoped additive Source | Same semantics with actual role/copy/sticky checks | Unperformed representative composition |
| Shared endnote/special helper | Same actual-destination rule, unchanged IDs/order | Source caller inventory only |

## Acceptance criteria

| ID | Input/consumer | Expected observation | Local/final evidence |
|---|---|---|---|
| A1 | Original F1 retained VML footnote plus add_footnote | Two witnessed generated root duplicates removed only, saved/reopened values/references/old bytes unchanged | Actual provider-Base RED/fixed GREEN pending |
| A2 | Destination w/r/v/o/alias/default absent,same,different scopes | Only identical destination bindings omitted, required rebinding/QName meaning retained | Independent scope scan and exact affected attributes |
| A3 | Ordinary/scoped generated footnote/endnote helper | Same intended wrapper closure without unbound intermediate re-admission or Source loss | Actual Source factory/compose/provenance controls pending |
| A4 | Empty/Start root, new part,0/1/many additions, separator/continuation items | Correct note identity/order/root expansion, no unused new closure on unchanged paths | Actual public endnote/footnote calls and root checks |
| A5 | Existing producer note, raw nested declarations, quoted foreign attributes/entity values | All producer lexical bytes and expanded names preserved | Exact current source spans, negative descendant-strip variant |
| A6 | Both edit orders and save/reopen followed by another addition | Same final qualified output, existing notes unchanged | Existing-entrypoint public matrix |
| A7 | Original/current/generated/foreign/sticky and known Field note | Actual roles retained, paid composition/refusal unchanged, no equality-based ingress or budget renewal | Existing current Source integration tests |
| A8 | Generic imported/replaced note, malformed/root/owner/source mismatch and no additions | Existing errors/fallback/no-op and atomicity unchanged, no generic XML cleaner | Valid positive and characterized refusal controls |
| A9 | Existing public/binding scope and surrounding package | Same note/reference text and IDs, no new methods, only declared namespace bytes change | Local Native plus final installed/binding/whole risk union |

## Test matrix

Use all original F1 facts, footnote/endnote ordinary/shared helper, scoped source and matching/missing/rebound roots. Cover aliased root and local foreign binding, retained VML/relationship content, Start/Empty root, no additions/new full part,0/1/many notes, actual generated specials and unchanged producer note XML. Test root-only surgical edits with mixed quotes/entities, unknown inner XML and namespace preservation. Both mutation orders and save/reopen are required. Raw well-formedness/expanded names and current note reader are distinct checks, not a full schema/native application claim.

Named mutants: M1omit destination plan restores F1duplicate declarations. M2drop every w/r declaration breaks absent/rebound controls. M3recursively strip matching descendants breaks producer bytes. M4use synthetic/main writer-root scope breaks alias/different root. M5apply ordinary bytes path to scoped Source fails role/copy/refusal controls. M6strip or admit unbound intermediate before bound assembly fails explicit Source/namespace consumer. M7affect generic imported note or change IDs/special order fails preserve/control rows. Actual compile/semantic outcomes and exact restoration remain future obligations, no inferred kill.

## Test plan

Test gate regression. Place public regression fx354_generated_notes_use_actual_destination_namespace_scope in existing crates/rdocx/tests/regression_test.rs, private ordinary/scoped root-plan tests in existing document.rs module. No new tests file/binary. At actual F342-complete claim capture exact source/config/cwd/manifest/unique target and port assertions before product edits. Existing APIs must produce genuine semantic RED where still failing, compile failures/new helper absence are not RED. Then fixed scoped GREEN, meaningful variants/restored output and affected controls, fmt/check/strict changed-crate clippy/prose/adapters and independent microscope.

Before design approval, representative actual provider prototype must prove scoped final-assembly constructor/map validity and root-only lexical edits. No such prototype is run here. Genuine LOCAL, if explicitly used for a dependency-prefix checkpoint, requires actual source-bound A1-A9/nonexternal gates, independent zero findings, integrated ancestry and status policy. Final whole Native/Python/source/native Word/font/hash49/CI/three-host risk union remains due and is not duplicated per story.

## HLD impact

- docs/hld/04-opc-and-packaging.md: generated footnote/endnote wrapper closure uses actual destination scope while all producer note bytes and scoped Source publication/reservations remain unchanged. No generic cleanup or main-root assumption.

## Risk routing

Serializer/shared namespace/source publication triggers HLD04/HLD06 preservation/order reading, destination alias/rebinding and lexical producer controls, ordinary/scoped same-input composition and paid/foreign/sticky proof. Public behavior correction requires exact expected deltas and final unchanged49baseline check, with binding/source/native risk union. No public API, unit, crate edge, layout/font or quota change.

## Hash harness

Expected49entries unchanged unless an actual generated-note sample exercises the exact correction, which must be declared/reviewed before verification. Never re-record any baseline. No current run or passing hash result is claimed. F342's intentional sample deltas retain their separate provenance.

## Rejected alternatives

Strip all redundant note XML, use main-root guaranteed prefixes, remove required rebound declarations or feed untracked bytes into scoped append. Each violates producer or Source boundary. Increasing a budget or changing the note writer's full new-part policy does not repair actual-destination closure.

## Open questions

| ID | Recommendation | State |
|---|---|---|
| Q-F354-1 | Root-only generated wrapper edits based on actual destination scope, one ordinary/scoped policy owner | Recommended, representative actual provider prototype required |
| Q-F354-2 | Defer scoped omission until final parent-bound assembly, no unbound intermediate Source or new lower API | Hard constructor/map/caller closure gate before approval |
| Q-F354-3 | Keep imported/replaced producer notes and new complete-part path unchanged | Source scope recommendation, positive/negative controls pending |

Standing user ruling allows INT to adopt recommendations without another question. No new finding/API is registered by this draft.

## Implementation checklist

- [ ] INT direction and actual F342 contract/source reconciliation, representative ordinary/scoped prototype and private append-factorization closure.
- [ ] Different independent contract reviewer, then INT approval. Approval is not actual provider completion.
- [ ] Claim after F342done/source ancestry/policy and explicit source lease, exclusive tree/target.
- [ ] Genuine public Base RED/controls, reviewed existing-file implementation, all A rows/meaningful variants/restoration and HLD04.
- [ ] Scoped checks and independent microscope until0defects0smells0nitpicks, normal prepare/integrate.
- [ ] Final integrated/source/binding/native/hash/CI/compatibility gates, no push/baseline shortcut.

## Contract closure

The generated-versus-producer boundary, real destination scope and both ordinary/scoped/endnote consumers are explicit. Current callee/signature and lower compose_sources semantics are source-confirmed. The Native-only range plan, private append factorization, proposed pub(crate) lexical-scanner reuse and actual final constructor/map/error/copy applicability still require representative R1toR4proof before independent contract closure and approval. No product fix, prototype GREEN, mutant, independent approval, LOCAL or final acceptance is claimed. End of normal phase at F-X354-HANDOVER.md.

## INT draft adoption

The INT adopts root-only generated-note closure against the actual destination scope and deferred scoped omission during final parent-bound assembly. Retained producer notes remain outside the removal rule. These recommendations do not close the representative private assembly and constructor-map gate. The plan remains draft and unapproved, actual F342 completion is now recorded, while current-source reconciliation, representative R1toR4proof and independent contract review remain required.
