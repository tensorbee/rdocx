# F-X353, Align template copy Field credits with XML spans and quoted switches

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X360, F-X362
**Test gate**: regression

**Design closure**: incomplete. The shared XML recipe, rejected final catalog and experimental allocation event have executing investigation evidence. Exact per-Field demand and pre-debit transaction ownership remain under investigation. The part-pool prototype is not the recommended shipping ownership model. This draft cannot be approved until that factual gate is closed.

Original candidate prepared by Codex under `/design --draft` and retained unchanged in custody. The INT reconciles this prospective draft with actual integrated providers. No implementation readiness, signature approval or Source continuation is asserted.

## Problem

F-X333 revision 4 is a rejected composition prototype. Its credit reader splits instruction text on whitespace and reconstructs complex instructions differently from the Native identity editor. A quoted tooltip containing `\\l` and an actual later local-target switch selects the wrong credit operand. XML quote references and split Text, GeneralRef and CData instruction events also produce mismatching held intervals. `.claude/reviews/F-X333-design-contract-pass-4.md` records D2 and D3. Reproduced logs distinguish these failures from the canonical public predecessor's intentional F-X329 refusal.

The proposed single-copy provider also lacks a copy identity. An actual API-present unit test calls it twice for the same payload and observes work 20170 then 40340, exit 101. That violates the already registered once-per-actual-qualified-copy invariant. An unbounded persistent name cache would introduce a different resource problem.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, scoped publication and preserved XML, especially affected-source accounting and actual source/current roles around lines 2848 to 2868.
- `docs/hld/10-bindings-spec.md`, hidden Word grammar factory, prepared Field admission, repeat_source, scoped source publication and operation ownership around lines 5640 to 5735.
- `docs/hld/14-development-backlog.md`, F-X353 and F-X333, provider and consumer ownership.
- Microsoft Support, [HYPERLINK field Syntax and Switches](https://support.microsoft.com/en-us/word/field-codes-hyperlink-field), retrieved 2026-11-14. Filename precedes switches. The local-location operand refers to a bookmark in the target file. Tooltip and frame operands have different roles. This is a semantic source, not a native Word test result.
- Existing concrete lexer `lex_field_text` and surgical source spans in `bibliography_option_switch_edits`, pinned source export fdc6271101b8313f49f6d90906013d97c713a4e8. F-X331's reviewed quoted-slot contract supplies the local bookmark policy.

## Approach

Shipping scope is only existing `crates/rdocx-oxml/src/text.rs` and `document.rs`, existing unit modules and the listed HLD files. No new crate, module, source file, trait, generic, flag, public carrier or binding. Native adoption belongs to F-X333 and is exercised in a separately labelled composition prototype here.

Use the existing quote-aware instruction lexer, including its source spans, well-formed token state, escaped quotes and escaped backslashes. Parse actual qualified Word fldSimple instructions and complex begin/instrText/separate/end event streams. Decode Text and GeneralRef once and CData literally. Keep a private correspondence from logical instruction characters to actual event byte spans. Select a semantic target, then replace only its physical bytes. Preserve quote delimiters, entity spelling outside the target, tooltip and display operands, unknown XML, cached results and all unrelated bytes. Split targets insert replacement at the first target span and remove only the remaining target spans. Keep empty instrText/CData containers. Never concatenate across a nested field boundary into a new apparent bookmark.

Recognize direct bookmark operands REF, PAGEREF, NOTEREF and GOTOBUTTON, XE's real reference switch, and local-only HYPERLINK's real local switch. Quoted tooltip content never supplies a switch. A filename or UNC target makes HYPERLINK external and its local-location operand remains unchanged. Definitions, display operands, form names, unsupported field kinds and malformed/ambiguous token slots remain opaque without an invented unsupported refusal. Ordinary HYPERLINK anchor attributes remain F-X331/F-X348 Native policy.

The former exactly-three-function/final-catalog candidate is superseded where it contradicts the materialization lifecycle below. Its Source argument correction remains necessary: only actual same-operation `&ScopedWordSource` correspondence can qualify an occurrence. Equal raw bytes, a part name or keys present elsewhere cannot. It grants no ownership by itself. The final public surface is NOT selected. No event type, two-event-method pair, core allocator helpers or changed scope-setter signature is approved. Native adoption remains F-X333. Any expansion beyond the existing two lower files requires an explicit scope/API revision and independent review after the private probes.

The pure target-recipe candidate remains:

```rust
#[doc(hidden)]
pub fn bookmark_reference_edits(
    xml: &[u8],
    renames: &std::collections::BTreeMap<String, String>,
) -> Result<(Vec<String>, Vec<(std::ops::Range<usize>, Vec<u8>)>)>;
```

It is not an available canonical callable. `Result` is existing OxmlError Result. Map keys are exact decoded existing bookmark names and values are actual Native allocator outputs. The recipe escapes replacements and supplies instruction quotes where required, without becoming a general name/schema validator. `#[doc(hidden)]` does not remove SemVer exposure. Actual public additions require the final three-host SemVer and publication riders, with no Python or WASM addition implied.

The two concrete recipe consumers are Native definition/reference inventory and bookmark remapping, plus provider derivation of exact copied Field bytes. Empty renames returns semantic names without edits. Same-name mappings produce no edits. Ranges address the borrowed full input, are sorted nonoverlapping and applied descending. Names retain physical occurrence order and multiplicity. Returned owned data outlives input without mutating work or package. XML scanner errors are OxmlError. This is not admission or Source authority.

The old `credit_template_story_copies` one-shot batch and its replay/seal contract are superseded as a shipping recommendation. The experimental `prepare_template_story_copy` / `materialize_template_story_copy` and `PreparedTemplateStoryCopy` exist only in attributed private R2 snapshots. They establish a temporal investigation, not final signatures. The required callable roles are actual internal allocation preparation with zero grant, followed by one qualified materialization transaction before its charged copy. Stage1 and Stage3 below must establish the minimum private transaction and exact emitter inputs before public interfaces can be chosen and reviewed. An illustrative absent helper is not API closure.

Each original admitted Field interval contributes only if the actual copy holds the interval obtained by the shared physical reference recipe, in original occurrence order. Parse that derived interval under its actual inherited original namespace scope. Its credit is the unchanged model-ingress affected-source formula plus that actual derived interval's byte length. Shortening, lengthening and kept names follow this same formula. Cached result text and non-reference operands are unchanged. A generated copy is never a new original. Namespace wrappers supply parse context only and do not add current-model work. No unrelated Field, story, JSON or ordinary source funds this work.

The existing draft active-original-part filter remains necessary around each actual expanded owner's formatting/publication. Its final callable is not selected by this amendment. Some(original part) activates only that original's exact-owner entitlement. None, unknown and generated part names activate no original. It grants no work. Only an output reservation qualified to the exact original Field may consume that Field's credit immediately, so another Field or later replay cannot recharge or draw it. The active part is a necessary scope filter, not sufficient authority. Native resolves copies to their original before activation where the existing owner-program relation requires it. Errors abandon the private candidate and operation, including ambient active state.

### Qualified materialization lifecycle and resource bound

INT selects actual qualified copied-Source materialization as the earning event, including a copy later pruned or used only as an intermediate. This explicitly replaces the former final-named-only and intermediate-zero promises. It does not move the old final seal earlier. R2/R2-PROGRESS.md:69 records the real counterexample: one charged wrapper completes and the second identity edit refuses before the final catalog. The final catalog cannot fund that prior work.

Preparation, repeated credit requests, duplicate identity requests, same-event replay, abandoned preparation and failed materialization grant zero. A successful earning event must be coupled to one actual reservation and new materialized Source buffer, with operation/origin/destination correspondence established by the real producer. A counter marker alone is not evidence of a copy. Distinct real copies with byte-identical payload and distinct actual destinations can each earn once. Resetting an occupied-name input cannot turn a repeated request into a new producer event. No payload equality, requested caller name or caller-provided ordinal establishes this event.

Prepare all recipe/owner/checked arithmetic and actual output reservation before the buffer is materialized. Entitlement grant, exact owner debit, existing input-union delta and emitted work are one checked transaction. On failure, grant/debit/input/work deltas remain uncommitted and the existing refusal remains sticky. Do not copy and then grant retroactively. Do not first grant a mutable global allowance and attempt to retract it. Normal candidate/package atomicity and existing first-error priority remain required. The private transaction proof must stage fallible metadata and the destination buffer capacity before committing the touched ledger/input/event deltas, then fill the checked reserved buffer without another fallible operation before successful return. Validate the proposed reserve result again at its real ledger owner if preparation releases that lock. Do not claim an actual existing reserve API already stages this transaction: current reserve mutates counters before materialization. Prove exact first-error behavior and no observable event completion on a returned failure before changing that path. This is not a universal allocator/OOM/panic guarantee or permission to hide a fallible step.

Unused entitlement may persist only per exact OriginalFieldKey, bounded by the actual qualified materialization count and each actual derived contribution. It may fund later real demand of that same Field under the active-original-part filter. It cannot fund another Field, ordinary/unknown output or spare global work. For each reservation, only the exact amount consumed is converted to output allowance and immediately consumed by that reservation. Persistent per-key entitlement is not a free mutable global balance. Zero-length success and no-copy identity fast paths require actual allocation/reservation observation before they can count, not a guessed event from a method call.

Native retains its already-needed current allocation inventory, not a new historical destination-name registry. The proof of uniqueness must come from actual internal allocation/current ownership and one consumption of that producer event, not a global name pool or an attachable certificate. Final signature/storage selection remains blocked until bounded internal event uniqueness and real buffer coupling are demonstrated. Reuse of an already copied destination is not a new materialization. The R2 per-original suffix counter and shared core allocator are experiments, not approved implementations or free extra scope.

Actual origin and selected destination coexist at Native field.rs:6507-6534, with related Source joined by actual package Arc through document.rs:11161. Final joined bookmark maps become available later around field.rs:6790-6830. `copy_fragment_part` at8707 already performs an ordinary OPC Vec copy, and `allocate_copied_story` at7696 allocates identity-planning buffers before that final map. Consumption can precede `remap_fragment_companion`'s first lower charged wrapper at8122 without preceding every Native allocation. Keep those costs distinct. No claim that TemplateCopyWork funds arbitrary OPC copying is permitted.

Late copied-header/note discoveries may add actual materializations, and each needs the same real transaction. There is no final catalog seal requirement. F-X339 still owns late provenance completion as an independent final cross-story rider, without a dependency cycle. Copy-of-copy, incomplete/derived Source, arbitrary generated buffers and unproved lineage are negative/unqualified cases until their actual proof is supplied. Do not broaden them to success from an origin name or new event API. F-X362 must remove the real repeated inventory copies under its own sufficient reuse contract, not by adding F353 entitlement.

Store checked per-key totals and current producer/demand records only. Work includes actual recipe bytes, rename and owner lookup, output fragmentation, namespace transcripts, Arc/record retention and fallible metadata allocation. Each event performs only its actual owner lookups and staged transactional deltas, not a clone of the whole credit map for rollback. Diagnostic event counters do not replace measuring actual reserve/copy boundaries. No unbounded name history, new input role, new Source quota or broad allocation exemption is introduced. Failed metadata preparation must occur before mutation and preserve the existing error priority, with its precise private error propagation specified before code.

### Per-Field authority correction, required before approval

The historical rejected batch prototype has `story_copy_credits: HashMap<usize, usize>` and `reserve_source_publication_copy` looks up only `active_story`. Its `fields` ranges affect original source admission but do not select a credit owner. The existing A4-style spending test uses an empty Field range list, so it cannot prove another Field is excluded. These observations are source facts, not proof that a copied Field may fund arbitrary same-part output.

The shipping provider must use the existing `OriginalFieldKey` identity, including the complex-field marker inside its original physical run, rather than an original-part pool or overlapping merged admission ranges. Keep exact admitted Field identity and physical interval facts at `register_original_fields_with_inputs`, alongside the existing original_current_inputs membership. Adjacent and nested Fields must not collapse into one credit owner when original_source_ranges is unioned for ordinary input accounting. Qualified actual materialization contributions aggregate only by that exact identity, with original part retained for activation. Distinct real copied buffers contribute once each without retaining historical copy names or changing ingress limits.

Reservation must carry actual per-Field publication demand through the existing WordSourceMap, WordPublicationCoverage, FieldOriginRegistry and concrete serializer paths. Preserve the exact owner as publication metadata through slices, namespace insertion, source assembly, moved payloads and actual mapped parser/writer forwarding. This metadata grants no original/current input role. Inherited outer Field ownership must not bless a newly introduced or unsupported nested Field. Actual nested publishers retain their own identity or explicitly unknown identity. Unknown or unproved ownership is uncredited demand. Same bytes, a common paragraph, a common part or a matching source fragment do not transfer an owner's credit.

Do not fix this by summing all matching keys present in an aggregate request. A request containing Field A plus unrelated Field B must still attribute each demanded output byte to its actual owner before drawing A's grant. Already prepaid scalar bytes are removed from that owner's demand only once. Reserve uncredited demand against existing base allowance first, then permit only the remaining demand of each exact credited Field to consume its own pool. Perform all arithmetic and per-key debit preparation before changing work or materializing output. Converted credit must be consumed by the same reservation, with no spare increase in global allowance for later owners. Refusal remains sticky and candidate publication atomic.

The existing private Field origin registry already distinguishes complex marker slots and keeps actual live FieldSource relationships. Extend that concrete owner channel rather than add a public receipt, key constructor, identity flag or generic authority. However, forwarding exact identities through the actual Native copied-header Source path and accounting separately inside coalesced coverage have not yet been demonstrated by this investigation. This is an explicit factual approval blocker. The former three public signatures are not the selected contract. Determine and independently review the minimum exact public interfaces only after Stage1 private ownership/transaction and Stage3 real-chunk pre-debit proofs. No provisional signature is available by implication.

Required discriminators: A credit only, B not held by any copy, base allowance exhausted, then actual B-only output in the same origin must refuse. The A-only positive control must spend A's exact work. A mixed A+B request must refuse with insufficient uncredited B budget even when A has surplus. Pin touching adjacent Fields, nested markers, generated scalar prepayment, split/renamed instructions and spent A followed by B. These controls belong to the registered no-unrelated-credit invariant, not another story or a budget exception.

### Selected private ownership recommendation and probe order

Use the existing operation-interned `Arc<OriginalFieldFacts>` channel, with private fields and no public key constructor or attachable certificate. The first foundation adds only optional inline initial geometry. `OriginalFieldGeometry::Simple` stores actual parsed raw length. `Complex` stores actual parsed raw length and qualified matching Begin/End ranges from the completed parser and its real assembly transcript. Keep key/current and their interning, input, error and forwarding policy exact. Unavailable geometry is immutable None. No active consumer reads it for authority or demand in this stage.

Do not retain `Arc<FieldSource>`, another original model/XML graph, a child vector or a new registry/cache. The separately assessed retained-context stage may store only the exact initial encoded namespace-prefix vector on NEW immutable original facts under the scoped Ready/Pending/Unavailable contract below. This narrow stage exception does not authorize Source work before its fresh different-author assessment, any consuming getter or spending. The inline geometry foundation itself remains numeric. This explicitly replaces the earlier retained-Arc recommendation. The existing facts allocation becomes larger, with actual layout and per-admitted-fact byte delta measured before acceptance. No extra allocation count or zero-memory claim follows. Existing weak-current joins remain necessary and expired publishers stay expired.

The matching-marker envelope is not an exclusive ownership partition. Full multi-run original physical images, inherited namespace context, derived current-work calculation and child/shared/opaque exclusions remain unclosed. The complex key identifies the Begin run and cannot reconstruct later runs by itself. Initial geometry cannot address later grouped/current raw without an actual live join and forwarded edit/assembly transcript. Any future demand segments may carry opaque facts Arcs or unknown only after that separate proof. No demand tape, collector, ledger, Source owner or strong back-reference is added to facts. Exact debit, active-original filtering, complete materialization and the public recipe contract remain separate pending work.

Stage1 begins with canonical APIs only, before any event API or owner-tape member is added. In existing lower document/text test modules, construct actual same-operation `with_inputs`/`source_part`/reader fixtures, retaining actual returned Field owners. Use existing `compose_sources`, `close_source_namespaces`, `repeat_source`, `source_imported_field_xml`/`rewrite_imported_source` and `finish_source`. Observe actual maps, role coverage, original registry membership and emitted work using existing private test access. Pin independently computed byte/range expectations for disjoint A/B, identical bytes in different parts, two complex begins in one run and nested unknown Field. Classify missing owner representation as a concrete observation, not a missing-API compiler RED. No event methods, provisional getter or invented Source is referenced. Then prototype private opaque partition and transactional deltas under a separate Source grant, with positive/unknown/failure tests before enabling spending.

Stage2 is the real Native one/two-copy lifecycle probe with actual related Source/package Arc, allocation and final renames. It must distinguish pruning before materialization, which earns zero, from pruning after one real successful copy, which retains only that exact Field's unused entitlement. Observe actual reserve and new-buffer completion separately from requests/counters. Same-event/duplicate destination/reset-occupied controls cannot count as copies. A failure between preparation and materialization leaves no entitlement. Late header/note allocation uses the same invariant without borrowing F339 repair or F362 completion.

Stage3 must trace one actual `NormalizedWordOutput::write` and one `FieldXmlEmission::reserve_inner_xml` chunk before debit, including its real current owner and nested/unknown portions. Source-copy maps alone do not qualify those chunks. The relevant current byte-count call sites are lower text.rs:3744 and6150, and Source-copy reserve is at4152. Do not add a public helper merely because these sites lack an owner argument. First establish a substantive private per-chunk demand at the actual emitter and one reservation policy owner. Supply exact private callable signatures, lock order and first-error propagation from that trace before interface approval. There is no available current helper doing this conversion.

Stages that allocate new metadata require fallible bounded preparation and independent expected byte/work assertions. The inline foundation changes only the size of an existing allocation. Registry/facts capture precedes collector/output locks, with no reverse registry acquisition while holding the normalized ledger. Before demand or entitlement activation, checked deltas must commit together without full-map rollback. Source-copy, normalized output and inner XML costs remain distinct producers using the same exact-owner policy, not three interchangeable budgets. All proposed probes here are UNEXECUTED. Historical R2 observations retain their exact source/artifact attribution.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Semantic target and physical bytes | Native body_identity_values, body_identity_edits and copied_story_renames | Shared bookmark_reference_edits, Native keeps anchor and definition ownership | Discovery, identity edit, credit derivation, saved bytes and REF read |
| Original-only bounded Field credit | ScopedWordOperation, F-X333 actual copied-Source materialization | Original admission, actual derived intervals, one coupled transaction per real copy | Frozen ingress, copied XML, reservation and refusal |
| Part-local spending | F-X333 final expanded owner loop | enter_template_story then reset, unchanged reservation ledger | Format, publish, reopen |
| Public render routes | render_template, render_template_versioned, render_template_with_formatter, Python render_template(data, grammar_version) | F-X333 owns complete Native adoption and error mapping | Count, formatter order, XML, reference evaluation, save/reopen and atomic failure |
| Unaffected consumers | import_fragment, rich merge, region rows, building blocks, ordinary Field update | No new materialization grant or active story | Existing scoped source and cache contracts remain authoritative |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| fldSimple attribute, complex instruction in paragraph, header/footer, cell/control | Actual qualified Word names, Text/GeneralRef once and CData literal, target spans only | Existing lexer plus XML event spelling, Microsoft HYPERLINK source above | Entity/split/tooltip controls and hardcoded pure-provider expected bytes |
| Original Field interval under aliases/shadows | Actual inherited scope, foreign w is not Word, q alias can be Word | Source namespace and actual original admission | Alias/foreign-w and encoded URI controls required |
| Zero/one/many actual materializations | Distinct real buffers each count once, repeated requests/event replay/failed materialization grant zero | INT materialization ruling, old pre-catalog second-wrapper refusal | Actual allocation/reserve/copy counters and private exact-owner transaction probes |
| Error after private candidate mutation | Public named template error, original save bytes and held state unchanged | Existing Native private-candidate boundary | F-X333 original A11 plus a late materialization failure after a valid earlier candidate |
| Numeric work | usize checked sum, no saturation, no widening, no floating conversion | Existing model-ingress formula | Exact derived value, overflow and scoped-spent boundary |

## Dependency readiness

F-X331 is actually LOCAL complete at891151da with product71b2cb7d. F-X360 is actually LOCAL complete with integrated productc74fe44fad49bc625a4f4268c307162cbc0e13cc. Their exact full source ancestors must be authenticated at claim. F-X362 remains draft and incomplete, with a real physical-reader failure and an unresolved sufficient reuse domain. F-X353 cannot be approved or claimed by importing its experimental APIs or borrowing old composed results. Reconcile the exact reviewed F360 finite HYPERLINK role policy before provider closure, including UNC as positional filename versus actual switch operand. F-X333 consumes actual completed providers and retains every original criterion. Rejected F-X333 revision4 stays RED evidence only. F-X339 late-note provenance remains an independent final cross-story rider, without a dependency cycle.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Original F333 A1/A2 | Exact ingress work for one/two/kept, shorter/longer names and unchanged cached result | Provider | f353_backend_one_many_kept_shortened_and_cached_credits_follow_ingress | regression |
| A2 | Original F333 A3 | Unadmitted, underived and generated-origin copy credit zero | Provider | f353_backend_unadmitted_underived_and_copy_origins_supply_no_credit | regression |
| A3 | Original F333 A4, refusal and overflow, same-origin two-Field and mixed-demand controls | No active/foreign original refuses, correct exact Field consumes its own credit, different same-origin Field and mixed uncredited demand refuse, no recharge, sticky and checked atomic overflow | Provider | f353_backend_credit_is_origin_scoped_spent_and_sticky plus overflow control | regression |
| A4 | Original F333 A18/A20 backend promises | Only reference slot changes, display/tooltip/cache preserved, split/unsplit use actual emitted physical interval | Shared reader/provider | Exact hardcoded byte recipe and work tests | F333 consumer A18/A20 remain due |
| A5 | D2/D3, literal/entity, split/unsplit, both switch orders, no kept bookmark | Same semantic local target, exact physical recipe and derived interval, external targets stay external | Both readers, provider | Pure expectations plus rejected-r4 paired RED/fixed composition GREEN | F333 full routes and final Word remain due |
| A6 | Same-event/request replay, duplicate destination, conflicting source/map, distinct actual byte-identical materializations and reset occupied input | Preparation/replay/failed materialization grant zero, two real distinct copies earn once each, sticky failure and unchanged prior balances | Provider | Actual reserve/new-buffer and exact-key transaction discriminators, no counter-only copy proof | regression |
| A7 | Aliases, foreign shadows, nested boundaries, CData literals and unknown payload | Actual namespace and semantic reference behavior, preserve all non-target bytes | Shared reader/provider | Alias/context, nested barrier and opaque capture controls | parser rider |
| A8 | Actual copied-Source event, prune before/after materialization, intermediate copy and late copied-header note discovery | Before-copy zero, actual qualified successful copy earns once even if later pruned, late copies use same transaction, active exact original filter and atomic failure preserved | F333 Native adoption | Allocation/reserve/completion trace plus held/fresh package/error witness | Pending actual provider composition and F339 provenance rider |
| A9 | Original F333 backend mutants | Required actual assertion kills retained below, no compile failure as semantic RED | Provider | N2 provider leg, N3/N5/N6/N7/N9/N10/N11/N12, replay and event mutations | scoped before completion |
| A10 | Full original F333 A5-A21 and N1/N2/N4/N8 consumer legs | All original counts, formatter order, section ownership, target resolution, XML and controls unchanged from their explicit contract except corrected physical target edits | F333 | Original126-leg fixture plus additional D2/D3 fixtures, no criterion removed | F333 complete consumer implementation and final union |

The original seven provider tests are not discarded: one/many/kept, shorter/cached, unadmitted/held/original, active spending, refused ledger, only reference slot and split instructions all have direct provider assertions. A20's obsolete joined-element implementation expectation is replaced by the actual physical interval emitted by the common source recipe, with identical semantic reference expectation. F333 retains all end-to-end A5-A21, including table/cell/control/textbox, notes, pictures, nested ranges, 40/80 items, Python and formatter routes.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Quote-spelled local target, literal/entity, Text/CData split and unsplit | Target MailMerge1, lexical outer quote spelling and cached bytes preserved | Whole-element unescape or GeneralRef omission |
| C2 | Tooltip contains standalone local switch before actual switch, reversed order, no-kept note bookmark | Real local target changes once, tooltip unchanged | Whitespace token splitting or accidental kept-name subsidy |
| C3 | Filename/UNC plus local switch, XE reference and GOTOBUTTON display | External remains external, XE target only and GOTOBUTTON first operand only | Token-wide replacement and external following |
| C4 | Admitted/unadmitted, generated origin, matching/nonmatching interval, alias/foreign shadow | Exact work or zero, never raw-length-only/global work | Raw byte credit, pooled origins, unsafe parse wrapper |
| C5 | Zero/one/many real copies, duplicate request/event, distinct byte-identical destinations, occupied-input reset | Only actual completed transactions earn, no historical name growth or spare global allowance | Request counted as copy, replay double credit, name history |
| C6 | Intermediate/pruned copy, copied-header late note allocation, preparation abandoned before copy | Actual successful copies earn once, abandoned/failed copy zero, exact owner/active part retained | Final-only seal too late, prepare-only grant, later copy inferred from old event |
| C7 | Failure after candidate has valid earlier edits | Caller-visible save/held state unchanged, named error | Partial publication or swallowed refusal |

No new layout, numerical unit conversion, schema child payload or binding projection is introduced. Existing XML parents remain unchanged because only targeted character spans are edited. A pure reader round-trip is not a native Word or complete schema acceptance claim.

## Rejected alternatives

- Increase allowance or pool story credit: hides the mismatch and violates admitted-origin scope.
- Keep independent whitespace and XML collectors: repeats D2/D3 instead of sharing the existing concrete lexer and exact source recipe.
- Unconditional normalized complex instruction rewrite: changes entity, run and CData spelling outside the target.
- Per-copy name/work cache: source check succeeded but different bytes/maps with equal work can collide and persistent untrusted names need another bound.
- Seal at the first allocation drain: copied-header replay can append notes and copies afterward.
- Add a public receipt/AST carrier, public key constructor or generic authority framework: no need is established by the private owner/debit trace.
- Remove the active-original-part filter based on intrinsic-only R2 observations: that experimental24PASS1FAIL transition is not adopted.
- Clone the entire credit map for every copy transaction: use actual touched-key and input/work deltas, preserving checked atomicity.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| design scoped | regression | Canonical public predecessor and rejected-r4 source probes | Real public refusal separated from actual D2/D3 semantic RED |
| design scoped | regression | Rejected provider duplicate unit | Same API-present copy twice incorrectly doubles, actual exit 101 |
| local scoped | regression | Existing oxml unit entrypoints, f353 filters | A1-A7, all inherited seven backend promises, exact semantic/byte/work expectations |
| local scoped | regression | Mutant N2 provider rename omission, N3 raw length, N5 pooling, N6 cache/global rename, N7 repeated Source preparation, N9 ignored sticky, N10 all-token replacement, N11 first instruction only, N12 external following | Actual discriminating assertion failures, no compile-only kill. N7 retains 80-item consumer witness in F333 as well |
| local scoped | regression | Additional replay/prepare-only/duplicate materialization, GeneralRef omission, CData double decode and quote-blind selection mutations | Replay and event/semantic closure |
| local scoped | regression | Actual qualified materialization/owner partition controls and composed Native D2/D3 controls | Local green may not borrow old-prototype green or two wrong readers agreeing |
| local scoped | policy | fmt, scoped clippy, prose, source/target receipts, unchanged hash49 final-pending | No baseline recording, no identity ambiguity |
| final sprint | risk rider | /verify --full, parser preservation round-trip, package dry-run/size, three-host SemVer union | Integrated accepted source, additive public signatures |
| final sprint | oracle | Original Word 16.115 package with F320/F329 riders, NativeAll/PythonAll and RSS/timing, hosted CI at authorized gate | Pending actual accepted source, no prototype timing/native claim |

Test gate is regression. No unaffected broad suite or external oracle is rerun during this design. Historical successful Base/i331 results do not prove the changed provider. The four interrupted external oracle cases and two export limitations remain explicit final debt with their exact prior per-case provenance in F331 pass 5, rather than being counted as successful whole-binary execution.

### Pending prior per-case coverage applicability

The prior combined per-test integration command excluded these exact names, retained here as pending observations rather than a new command or successful whole-binary run:

```text
f267_table_style_conditional_tests::every_conditional_table_region_matches_word
f269_section_page_semantics::section_page_semantics_match_pinned_libreoffice_render
odt_reader_matches_pinned_libreoffice_structure
theme_and_embedded_font_tests::public_authored_theme_and_fonts_match_pinned_word_resolution
legacy_forms_and_building_blocks::cross_consumer_render_fallback_before_empty_assignment
public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage
```

The first four construct authored table style, section layout, ODT and theme/font fixtures. Their producers do not invoke template repeat import, Native bookmark identity edits, the new pure recipe or the new credit methods. The last two retain absent export CLI/git preconditions. Input/profile hashes, actual prior source/producer identities and the stall observation are preserved under evidence/prior-final-riders, with F331 pass 4 and pass 5 records. This is bounded applicability, not current-provider acceptance. A changed caller or input invalidates reuse. Final integrated acceptance remains due.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/14-development-backlog.md`

## Risk routing

Matched canonical risk-routing rows: parser/serializer (qualified aliases, child order unchanged, opaque capture byte preservation), public API (additive doc-hidden signatures, SemVer union and publish dry-run/.crate size), raw XML API (tokenization distinguished from full schema/name/entity validation, valid opaque preservation and atomic malformed refusal), shared semantic behavior (both concrete Native readers and provider same-input expectations), grammar/scope/empty collections (zero/one/many, nested boundaries and refusal), bounded optimization (actual descriptor/byte/interval counters and no budget widening), and completion/evidence adoption (dependency readiness and policy after actual status changes). Architecture direction remains oxml independent of Native. Read HLD03, HLD04, HLD06 and HLD10 plus canonical differential-testing/verify references. No package publication is authorized by a dry-run rider.

## Hash harness

Expected unchanged, all 49 entries. Never re-record. Run the unchanged harness with pinned toolchain, unique target, cargo shim enforcing locked/offline/jobs2. F331's prior 49-match evidence is not changed-provider acceptance.

## Implementation checklist

- [ ] Reconfirm actual F331/F360 source ancestors and F362 genuine LOCAL completion before claim.
- [ ] Complete source/API/lifecycle contract closure and independent design review before approval.
- [ ] Add provider and private helpers only in existing two oxml files, reuse existing lexer.
- [ ] Keep copied/current/original/ordinary authorities separate and original scopes exact.
- [ ] Execute all inherited backend assertions, D2/D3 pure expectations, replay/resource guards and actual mutants.
- [ ] Prove the actual Native materialization boundary through F333 composition, preparation/replay/pruning/late allocations and failure atomicity.
- [ ] Complete Stage1 private ownership/transaction and Stage3 actual generated-chunk pre-debit proofs before selecting and reviewing minimum interfaces.
- [ ] Update exactly the listed HLD files, scoped verification and microscope until zero in every category.
- [ ] Keep F333 adoption, every original consumer acceptance and final oracle/risk union pending until actually executed.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-65 | F353/F333, all | Extract provider and fix every D2/D3 and inherited once-per-copy obligation, no budget widening | Answered, standing user ruling and INT provider split |
| Q-S961-INT-65-C2 | F353 A3/A8, F333 | Preserve exact existing OriginalFieldKey through publication demand, reject per-part and presence-only pooling | Blocking factual owner-path investigation, no approval or successful implementation claim |
| Q-S961-INT-65-C1 | F353 A6/A8, F333 | INT selects actual qualified copied-Source materialization, including later-pruned/intermediate copy, with no prepare/request/replay/failed-copy grant | Prospective draft policy ruling, not API/design approval. Former final-only one-shot recommendation superseded. Exact interfaces and Stage1/Stage3 proof remain blocking |

## Contract closure

Candidate only. Exact APIs and ownership above are one recommendation, not a second approved provider. No shipping source or status changed. Evidence receipts, actual completed commands and still-pending checks are recorded in the accompanying HANDOVER and machine manifest. Approval requires resolving the factual lifecycle gate and independent contract review. No unavailable oracle, unchanged broad binary, compile failure or partial run is represented as an executed acceptance result.

## INT current draft reconciliation

The INT read the complete custody HANDOVER and original218line candidate before preparing this revision. Preserve every historical source, executable, setup failure and actual same-origin B-spends-A RED. The old private copy-credit pool is explicitly rejected and must not ship. Its successful D2/D3 outputs do not qualify a changed exact-owner implementation. This draft creates no new product or claimed completion.

Actual current canonical Field source includes F360 finite option roles and F365 original callback mapping. Adopt those providers' approved contracts without transplanting historical whole files. The proposed pure lower recipe still has to implement the same semantic target policy while preserving exact physical Text/GeneralRef/CData spans. It is not permission to revert UNC handling or independently widen the lower field grammar. The shared target policy must have same-input independent hardcoded expected target/bytes, including real option roles and unknown/missing operands, rather than two readers merely agreeing.

The exact private owner-demand forwarding, real materialization transaction and pre-debit generated-chunk closure remain factual blockers. The first-public-catalog/complete-one-shot recommendation is superseded, not quietly moved earlier. Current OriginalFieldKey and unkeyed publication ranges are source structures to trace, not evidence that an aggregate set of present keys can safely spend another owner's grant. No new lower callable, event type, receipt carrier, core allocator helper or allowance is approved by this draft. If the actual trace requires another public method, expose and independently review that exact consumer contract before implementation. Per-Field B-only and mixed A+B refusal, A-only spending, adjacent/nested ownership, scalar prepayment, replay and sticky controls remain mandatory.

Current dependency order is F331/F360/F362 before F353 and then F333. The old prototype's ownership and source state are ended. Any next prototype needs an explicit Source slot and a fresh authenticated current-source boundary or precise old-producer disclosure. F362's observed identity tests and manually retained generated output do not establish sufficient reader eligibility or repair the physical-reader failure. No API/design approval, formal claim, local completion, HLD implementation or final acceptance is inferred. All existing backend and consumer acceptance, meaningful mutations, independent reviews and final riders remain pending.

## INT exact-owner readiness2 and draft Source argument amendment

INT read the complete handoverc1365b4f and recipe78e38ace and authenticated all three members against manifestb79569b7, binding canonical4dcb60fd. Adopt the recommended private exact-owner demand direction and explicit Source argument amendment above as draft contract work, not a production/API approval or Source grant. Preserve the original raw-argument candidate and all rejected prototype evidence in custody. A raw byte argument cannot distinguish identical-byte physical A and B. A same-operation Source is necessary but still insufficient without complete interval-level owner correspondence. Do not reingress an equal copy to fabricate this argument.

The proposed demand tape is separate from original input unions and merged positive Field-role coverage. Actual registry joins must supply opaque interned OriginalFieldFacts, and actual slice/append/insertion transport must preserve their proved output intervals. Adjacent distinct owners stay distinct. Unknown nested/shared portions remain real uncredited demand. Pay unknown demand from existing base first, then each exact owner's remainder from only that owner's pool. Prepare every checked debit before committing input unions, work and credit balances together. No spare global allowance, active-part fallback, aggregate presence shortcut or recharge. Existing parent-bound prepaid scalar bytes are excluded only for their immediate paid rewrite, never as an exemption on later repeat.

Concrete blockers remain complete complex-field interval/context retention, nested/shared-shell exclusive attribution, an owner-aware channel before generated chunk debit and actual copied-header Source availability before its first charged transformation. The four direct Source-copy reservation callers do not cover NormalizedWordOutput and FieldXmlEmission generation. Attaching metadata after an earlier reservation cannot repair its refusal. Existing related_source/take_related_source/put_related_source are candidate Native joins, not proof all final allocations retain them. The materialization transaction's validation/error order and any fallible private publication-commit signature must be specified and independently reviewed before code.

New tape segments grow with actual output fragmentation/repetition, beyond admitted-key cardinality. Clip/append/snapshot backing stores and Arc/key copies are new owned metadata requiring checked lengths, fallible reserve and an explicit resource/first-error policy. No zero-allocation, timing, RSS or universal allocator claim follows. The smallest proposed next phase is tests-first observation of real parser-produced disjoint and identical-byte owners, shared-run markers, nested unknown owners, transport and prepaid scalar boundaries on a fresh current export. That phase is not granted here. All original backend/copy lifecycle/consumer/mutation/F362/independent review and final obligations remain pending, with no complete owner channel claimed.

## INT qualified-materialization draft amendment

INT read allocation-readiness3 HANDOVERf343029b and RECIPEe19e6450. The lifecycle ruling above intentionally supersedes final-named-only/intermediate-zero accounting. Actual unspent exact-owner entitlement can survive later pruning and fund only later same-Field demand under active-original-part filtering. No published-copy claim is retained for a pruned copy. This is prospective policy, not API approval, code, an actual new run or formal claim. No Source/Cargo/target/canonical mutation was authorized by the private amendment task.

Required separate discriminators remain: one real copy versus repeated credit request, same-event replay, duplicate identity, two byte-identical real destinations, occupied-name reset, prune-before and prune-after materialization, late header/note discovery and failure between reservation preparation and new-buffer completion. Pin actual allocation/reservation/completion, not only a marker counter. Preserve A-only spend, exhausted-base B-only and mixed A+B refusal, and fresh-B first raw allowance versus already-spent B. Include adjacent/nested known/unknown shadowing, two complex begin markers in one run, namespace insertion, slice/assembly/forwarding and total tape coverage. Noneligible/unknown portions still pay real base work. Actual errors and package/held state are asserted independently.

R2's intrinsic-only debit experiment is not adopted. Absent/wrong active original still cannot spend entitlement even with a correct exact owner. If a real required pipeline conflicts with that filter, preserve the actual failing context as an unresolved policy gap instead of disabling the filter. R2 also retained two opaque-owner semantic failures, temporary UNC handling and whole-Original-only event limits. Those do not qualify current F360 grammar, copy-of-copy, incomplete/derived Source or all large Native routes. The wrong B-own-raw unit request is an admitted-input setup correction, not cross-owner debit proof. Original unsafe part-pool B-spends-A evidence remains immutable.

INT corrected the task phrase report49: it referred to F339 retained49 observations, not an F353 artifact. The49-entry unchanged hash harness is a separate final rider. F362 full actual contract/provider completion, all original backend/consumer acceptance, F339 provenance, Source/work/error/API compatibility, independent reviews and full final union remain pending. This amendment cannot be self-approved by its author.


## Actual Stage1 existing-API characterization

INT fully read runtime1HANDOVERc7162a8c and authenticated29members5760b6ec. Actual check101 is a UTF-8 placement setup error: character indexes were applied as byte offsets inside existing assertion macros. Build and six tests were unexecuted. Exact old-byte inverses did not prove correct module placement. The original source2 claim is superseded, not relabelled a semantic failure. Source1 unknown archive PID/wait remains unknown permanently. Both failures are preserved in immutable custody32manifest91164778 and5manifestb5de97f8, all hashes/sizes/mode/mtime independently checked.

INT independently reconstructed exact unchanged inserted blocks at actual complete-function boundaries1346788 and1316270. Only relocation with new Source mtimes was granted, yielding documentfe34926a/text85e7b4cf. No body, literal, assertion, arithmetic, API or production byte changed. INT fully read runtime2HANDOVER4c985089/CASE-CLASSIFICATION and authenticated all58membersa9502061, all9actual child identity/wait0/output receipts, both87f89ff4 executables and42 actual dependency hashes/sizes. Actual fresh:false profileopt1/debug2/assertions/overflow true. No timeout, Source autorepair or stronger signal occurred.

Six actual existing-API tests pass. Disjoint physical maps stay distinct despite merged coverage. Equal bytes across real parts remain different identities. Two complex keys have markers0/4 but the same whole physical run76..381, which does not prove exclusive spans. A retained original parent survives the checked setter while its New nested child has no original fact/map. Slice/namespace/repeat/parser transport keeps physical provenance without renewed input. Immediate scalar prepayment is not a later repeat exemption. The68-byte value is a declared selected-work control, not a directly measured emitted counter. Full complex/shared-shell and emitted nested unknown attribution remain unresolved.

Source-only and runtime2 custody28manifest64d14485 and61manifestd64f3821 are independently hash/size/mode/mtime authenticated. All execution holds ended and target is idle/retained. These six passes are characterization, not credit/tape/transaction/emitter or API approval. Next read-only work must locate immutable original facts and actual NormalizedWordOutput/FieldXmlEmission chunks before debit, with real private owner inputs, checked touched-key/input/work transaction and buffer-completion evidence. Full F362 provider/formal readiness and every original final obligation remain pending. Sole plan stays draft.


## Actual Stage3 chunk and prepayment characterization

INT fully read runtime1HANDOVERee7a126d and CASE-CLASSIFICATION.json, authenticated all79members57b8096e, actual16 child receipts, both0925ad01 executables and42 build outputs. Scopedcheck/build/list and all13 selected tests passed, including5new,6prior and2affected controls. All17 own PIDs ended and the unique target is idle. Sourcee88540a6/5f30c88c remained frozen. One diagnostic dead_code warning stays disclosed, with no strict claim.

Actual changed checkbox preparation reaches three source-map joins and no writer chunks. Emission reaches the direct checked patch, reserving22bytes once at211 to233. Its immediate five prepaid pieces1+17+1+1+2 remain233 to233. This proves bounded immediate prepayment behavior only. Both nested foreign-decoy ffData and direct ffData produce identical generation-candidate flags, so those flags cannot identify exclusive ownership. The original Begin0 key covers shared physical96..371. Emit rows carry historical prepare joins, not fresh current emit lookups. No owner authority derives from diagnostic IDs or flags.

Unchanged outer emission passes its zero-debit control. Foreign Source, unread/new missing-map and duplicate-body failed-read cases reach their exact refusals without writer rows. All observer LIFO gaps are zero. Legacy source_document only was used, with no unavailable F362 API port. No credit, tape, exclusive partition, completion transaction or product API is implemented or approved.

Source38/runtime79 and readiness9 are preserved in new immutable custody children. INT independently authenticated all outer41/82/12 hashes and sizes, and every copied member's original bytes, mode and mtime. Author360 next has read-only readiness work on complete complex boundaries, shared shells, New-child exclusions, actual pre-debit owner transport, retained Source/model lifetime and checked touched-key completion. Same-ledger prepaid reentry forbids holding its mutex across completion writes. Full provider, formal, backend, allocation, consumer and final obligations remain pending. This sole plan stays draft.


## Actual scanner boundaries and generic write-failure characterization

INT fully read source17HANDOVER0aa8e91c/whole insertion, authenticated17members3aeb8108 and all5067tracked/358compiler inputs. Exact16898byte insertion removal recovers entire prior text5f30. Source text7547621a/documente885 remains frozen. The metadata SHA-string versus row-object TypeError after insertion is preserved. Its correction changed metadata only. No parser/fact/role/work policy changed.

INT fully read controller9HANDOVER40ddbf79/config and authenticated8869c628, including exact prior qualified controller except its stop message. Separately granted runtime1HANDOVER74672562 and55members472b1ebb were fully read/authenticated. All7actual child identity/source/output/waits are0, outer0, actual current/archived124f92e2/profile and42 outputs authenticate. All four functions pass. INT matched11raw row labels and independently checked96actual repeat transitions. No timeout, source repair or stronger signal occurred. All holds ended and target is idle.

Seven scanner/assembly rows qualify the305byte two-Begin run, markers0/3 and4/7, cores5..152 and152..299, shared shells0..5/299..305. Real two-run114+55 assembly records its ordered169byte transcript. Missing maps remain generated, alias/foreign shadow keeps its decoy raw, incomplete field lacks End, and wrong-slot/disabled capture gives none. These are available scanner facets, without complete retained occurrence facts or exclusive ownership.

Four generic helper rows reach actual ordinary allowance2108 and22byte patch. Zero/short mutable slices return WriteZero with emitted0to22, nonsticky. Short output is exactly the first5bytes. Inherited success emits22 once. Later repetitions yield95paid successes to2090, then actual refusal with no output and unchanged2090. Existing lexical recipe and actual Stage3 changed-checkbox/decoy/prepaid controls pass. This proves existing reserve-before-fallible-write and immediate prepayment behavior, not public atomicity, credit or a new shipping defect.

Next is read-only minimal foundation design. Compare retaining Arc<FieldSource>, with real graph/COW/raw-copy costs, against immutable occurrence geometry using existing physical key/current work and actual initial Begin/End/assembly data. Preserve live current joins and distinguish core/shell/child exclusions. Exact fields, callers, allocation/error bounds and actual later need for retained raw/model context must close before independent assessment and Source authorization. No retention, exclusive partition, emitter bridge, transaction, entitlement or API is approved. All provider/Native/materialization/active-filter/backend/consumer/mutant/independent/formal/final obligations remain pending. Sole plan stays draft.


## Minimal inline foundation decision and bounded independent assessment

INT fully read readiness7HANDOVERc8d2c5ee/RECIPE4f4225ad, authenticated4members432eb963 and8 actual pins. Adopt the smaller private optional geometry direction above, superseding retained FieldSource Arc retention. Actual independent agent331 reportff2e2b13 is0defects0smells0nitpicks for this later candidate only. The reviewer disclosed earlier F353 investigations and F362 authorship and did not approve that earlier work. Agent360 authored this candidate. INT fully read the report and independently reauthenticated all10401 frozen inputs. The audit lease ended, with no confirmation pass or full-story approval.

Only existing text.rs needs the private enum/field, one private register_occurrence argument and its two actual registration calls. Keep register_initial and document callers unchanged. Candidate geometry must bind actual initial Parsed raw after assembly/closure, checked marker order and matching raw/map length. Missing transcript, unsupported first/last component or invalid checked translation gives None without a new error or changed eligibility. Only a newly interned initial fact records the candidate. Existing facts, including None, and register_forwarded remain immutable. No Source graph, public method, getter, vector, parse, work recomputation, ledger or permission is added.

All twelve proposed G1-G12 rows remain unexecuted. Actual old and new facts layout, enum/Option layout and admitted fact count must be measured without inventing old layout from arithmetic. A bounded baseline-layout observation may be appended to the existing test module on unchanged7547 before foundation code. Its actual existing-type size is measurement, not absent-member semantic RED. A later separately authorized foundation phase adds the exact private scalar representation and tests. No Source continuation follows from this paragraph alone.

Full original raw/context recovery, derived work, exclusive child/shared/opaque partition, current emit join, exact recipe transport, transaction/completion, Native once-per-copy and active-filter proof, F362 provider/API, independent implementation review and all full-story/formal/final obligations remain pending. Sole plan stays draft. The clean bounded assessment is not a LOCAL gate or permission to spend geometry.


## Actual inert inline geometry foundation

INT fully read foundation source HANDOVER46cad80e and authenticated34members0e5fa6cf, all5067tracked/358compiler inputs and seven exact inverse hunks to pre-foundation text3e24e232. The private optional numeric geometry records initial raw length and actual simple or matching complex Begin/End offsets only. Existing key/current/input/error/forwarding behavior is preserved. No retained FieldSource graph, cache, getter, public API, role, ledger or spending consumer was added.

INT fully read runtime HANDOVER198a5f19 and authenticated82memberscb64c651,15actual child identity/source/output/wait0 chains plus outer0, both50852a18 executables and42 reported outputs. Scoped check, single build, positive listing and12selected functions pass. All12G rows match raw output and reach their qualified assertions. G3 matches the independent169byte literal and End131..163 without premise gap. Its Begin-run key76..190 still does not archive the full raw. Internal invalid-candidate and forwarding controls are not public Source authority.

Actual old baseline73d7b8ee measured facts48/align8 and key40/align8. Actual foundation50852a18 measures facts96, key40, geometry48 and Option48, all align8. The admitted count2 gives192inline fact bytes. External difference is48per fact and96for the current measured count2. This is host/profile-specific inline layout evidence, not Arc allocator overhead, total memory or RSS. The unchanged historical observer label does not turn its current96 observation into old48.

Geometry is still unread in non-test code, with its warning and older diagnostic warnings retained. No strict gate follows. All execution holds ended and Sourcee6b5a6b2/documente88540a6 is frozen. Fresh separate nonauthor implementation assessment is required before accepting this bounded foundation. Full physical/context recovery, derived work, exclusive child/shared/opaque partition, fresh emitter joins, checked completion transaction, Native materialization/filter, F362 prerequisite, all original consumer/backend/mutant/formal/final obligations remain pending. This draft has no claim, authority or LOCAL completion.


## Clean independent inline foundation assessment

Actual fresh implementation nonauthor /root/contract_362_fresh wrote F-X353-inline-foundation-implementation-pass-1.md, SHA09a7c220, with0defects0smells0nitpicks in the inert foundation scope. INT fully read the report and independently reauthenticated all114436frozen input pins plus the report. Canonical/private353 review lease ended, with no confirmation pass required.

The assessment independently verifies the seven-hunk whole inverse, unchanged old tests and515byte observer, both production registration callers, matching complex parser/assembly coordinates, current weak joins, immutable missing facts, New-child exclusion and nonretention. All15actual runtime receipts, G3 reached169byte premise and actual48to96layout observations are consumed precisely. This is a private preapproval implementation assessment, not the later formal microscope, full F353 approval or completion. No A-ID is marked complete.

The initial geometry foundation may be consumed by the next separately scoped investigation. No source role, owner demand, entitlement, public interface or Source continuation follows. Full original raw/context recovery and derived work must close before exclusive partition, emitter transport and checked completion. F362 prerequisite and every remaining provider/Native/backend/consumer/resource/mutant/formal/final obligation stay pending.


## Concrete postfoundation observation candidate

INT fully read image/context readiness1HANDOVER0d7a3ee2/RECIPEd9229742 and readiness2HANDOVER1f0cf375/RECIPEd5d39336, authenticated both4member packets and11actual source/evidence pins. Completed assembly origin is the full-map fold seam before parser locals drop, independently of the Begin-run key. Same-part adjacency, complete original coverage and actual pool borrowing must be observed. Hypothesized76..245 is not evidence. Generated closure, repeated/nonadjacent pieces or missing joins stay unqualified.

The next candidate is observation only: three guarded cfg(test) sites for Assembly, new Initial fact and the SAME once-computed Work result, with a concrete test-only primitive tape for text/document modules. Twelve text cases and6document cases cover image/context/current/actual pool/lifetime and work premises. Three separate Native semantic cases are optional and may consume exact unaffected F360 evidence instead of a redundant host build. Native cannot import lower cfg(test) instrumentation. All21conceptual cases remain unexecuted here.

No product full-image/context field, borrowed production map query, retained source/model graph, snapshot, recipe, partition, demand or transaction is proposed in this phase. Live-original context expiry versus a minimal fallible owned prefix snapshot remains a later concrete decision with real cost/error obligations. Exact diagnostic association, disabled gate, reentrant gap reporting, lock order and whole Source inverses require fresh independent assessment before Source. No authority derives from a source address, equal prefix frame or original image. Full F362/Native/materialization/filter/consumer/backend/formal/final debt remains.


## Clean independent image observation assessment

Actual fresh nonauthor /root/contract_362_fresh reports0defects0smells0nitpicks in F-X353-image-observation-design-pass-1.md, SHA7fe77138. INT fully read the actual report and independently reauthenticated all114237frozen input pins plus the report hash. The audit lease ended, with no confirmation pass. The current canonical plan and exact historical16989checkpoint copy are correctly separated.

The bounded lower observation candidate may enter a separate Source-only phase in text.rs/document.rs. Guarded test-only primitive tape/control and Assembly/Initial/once-computed Work sites plus two existing-module aggregates must have exact whole inverses to e6b5/e885. Native3 remains optional and outside this lower Source grant. Disabled gates, reentrant gap reporting, product lock order, actual same-live diagnostic association, every existing calculation/error/test and source graph lifetime must stay exact.

No product image/context storage, production map query, recipe, allocation entitlement, demand, ledger, API or spending consumer is authorized. Source must freeze and return before any Cargo decision. All18lower cases are unexecuted, with full-map/context/work premises and honest gaps preserved. Full provider/consumer/backend/F362/formal/final obligations remain pending.


## Lower observation Source checkpoint

INT fully read Source2HANDOVERccbe3dd2/SCOPE and all six exact changes, authenticated36members5819fd77 with modes, current5067tracked/358compiler inputs and full offset inverses to entiree6b5/e885. Text8909b0fa/document844f5f2f is frozen. Other5065/356 remain exact. The three sites are disabled-before-arguments, retain primitive test data only, avoid product locks/requery/Weak upgrade and preserve the same once-computed work result. Separate Cells report test borrow/reentry gaps without changing the product Result.

Two existing-module aggregates declare12text and6document cases, all unexecuted. Unqualified full-image or current-join premises explicitly stop dependent claims. The real operation pool is separate from private map negatives. Optional Native3 remains outside this Source grant. No image/context product storage, borrowed production query, API, recipe, role, grant or spending changed.

Unapplied preparation/FileExists and post-write git_mode-versus-byte-dictionary failures are preserved. The initial application timestamp is unavailable and not inferred. Subsequent guards authenticate actual bytes, modes and before/current mtimes without further Source change. These are metadata failures, not compiler/semantic results. Source/target holds ended. Metadata-only preparation for a five-function lower controller is authorized, not Cargo or implementation acceptance. Full provider/Native/ownership/transaction/resource/formal/final debt remains.


## Actual lower image observations and I6 premise correction

INT fully read runtime HANDOVERc8caff9c and all18raw observation rows, authenticated76members5de4cb01 with modes, current5067/358/tools,8actual child identity/source/output/wait chains plus outer0, current/archive410568a8/profile and all42reported output-union paths. Check/build/list pass, five function outcomes are101/0/0/0/0. Seventeen new labels pass. I6 first hyperlink roots premise fails with actual0 versus1 after a real207byte Assembly and Initial observation. Its later transcript assertion and SDT partner remain unreached. Existing3controls pass. No product defect or all-green batch is claimed.

Actual I1/I2 full original pool images66at76..142 and169at76..245 are corroborated by literal bytes and actual pool borrowing. I3 shared305byte shell is not exclusive credit. W1 reaches hypothetical169to178/current74to92 with scope64, not actual copied output or Original enrollment. I8 whole parent has Generated4..75 while the actual66byte child remains Original5..71. Keep those facts distinct. C4 context expiry, C5 COW invalidation and W3 intentional borrow gap stay bounded.

INT fully read I6 readiness HND337f1471/recipe/fixtures and authenticated4membersc57e9e67 plus7pins and independent literal intervals. Existing pure-marker geometry explains the assembly-before-projection mismatch. A separate Source-only I6 correction is authorized: retain the actual old assembly-only negative and independently collect the two proposed pure-marker hyperlink/control positives. Other17cases, hooks and all production remain exact. Source3 is pending INT authentication and every revised I6 assertion is unexecuted. Metadata-only one-function controller preparation is authorized, no Cargo yet. No grammar widening, snapshot, permission, partition, transaction or full-story acceptance follows.


## Actual corrected I6 and full lower observation outcome

INT fully read Source3HANDOVERf5bfdde0 and full patch, authenticated16members5543b8fc/current5067/358 and exact one-case inverse restoring entire8909. Textab6abbdc changes only I6. Document844f, all hooks/production/oldtests and other17cases stay exact. Controller-ready2 twelve/053f9114, exact operational config and two-message/count inverse plus unchanged outer were authenticated before the separate one-function grant.

INT fully read runtime2HANDOVER49194070 and actual I6 partner output, authenticated61membersdc7cc263, current5067/358/tools,4actual child identity/source/output/wait0 chains plus outer0, current/archive7fe163bc/profile and all42reported outputs. All12fresh text labels and3independently collected I6partners pass. Original207 assembly-only negative retains roots0. Pure hyperlink229 and control256 actually reach currentroot1, exact raw/instruction/cache, both real registry joins, complete original maps/transcripts/key/geometry and gap0. No assertion was weakened to manufacture these positive results.

Actual typed stages differ: hyperlink initial229/current74/stored0 becomes projected stored50. Control initial256/current73/stored0 becomes projected current74/stored77. Scope64 and payload/pending0 remain observed, not a general copied-output formula. Runtime1 document6 and3oldcontrol functions are applicable through exact unchanged code, not reexecuted or called fresh. Original I6 failure remains preserved. Current observations are12fresh text labels plus6applicable earlier document labels.

All execution holds ended. Fresh nonauthor implementation assessment of the test-only tape/hooks and current aggregates remains required before subsequent retained-context/owner/transaction Source. No Source graph, image/context storage, grant, role, public API, credit, materialization or full-story approval follows. Full F362/provider/consumer/backend/formal/final obligations remain.


## Clean independent image observation implementation assessment

Actual Source nonauthor /root/contract_362_fresh reports0defects0smells0nitpicks in F-X353-image-observation-implementation-pass-1.md, SHAbb675737. INT fully read the report and independently reauthenticated all117440frozen pins and its hash at414f8637. Lease ended with no confirmation pass. Both full Source inverses, disabled gates/lock order/same-result binding, graph nonretention and actual current joins are independently assessed. Prior failure versus fresh and applicable evidence remains precise.

This accepts only the inert observation implementation. No A1-A10 closes, no source role, image/context storage, owner entitlement, materialization, debit/completion or transaction is approved. Retained-context design is next before owner partition and spending. F362 and every full consumer/backend/API/formal/final obligation remain pending.


## Retained initial-context stage amendment, INT decision

INT fully read retained-context HANDOVERac7d522f/RECIPE963ee1a9/CATALOG and authenticated4memberseeec1ccb plus11specific pins before this amendment. Choose O, minimal fallibly owned exact initial encoded prefix strings, over L live-original borrowing. Actual Source/registry expiry and current COW make L insufficient for the promised initial-context lifecycle. Only the selected namespace-vector prohibition above is amended. Raw/model/child/Source graph retention, global history, new source roles and allowance changes stay forbidden. No current consumer or implementation is claimed.

The candidate private OriginalFieldContext distinguishes Ready(Vec<String>), Pending(Allocation or Size), and Unavailable. Capture only on NEW initial facts after all old fallible initializer work, using actual once-computed original context. Duplicate and forwarded facts share the same Arc without backfill or recopy. Reserve the actual Vec and each String before copying. Preserve all entry order/bytes and effective shadowed frames. Metadata costs do not increase logical input/scope work or funding. Real reserve request substitution may exercise capacity overflow at the actual needed owner under test, never a fabricated error or dummy buffer.

Pending is immutable metadata and neither a parser Err through register_occurrence nor a resource-refused latch. Continue every old registration/read result and preserve partial effects. No getter may conflate it with missing context. The actual late F353 consumer/publication error barrier is ABSENT. Its concrete original-reader/writer error priority, partial rollback and typed new failure mapping must close before any context consumption, materialization, credit or spending. Storage-only tests cannot discharge that seam. The proposed24cases and actual memory/lifetime/drop observations are unexecuted. A different actual nonauthor assessment is mandatory before a bounded storage-only Source grant. Full F362/owner/image/recipe/transaction/API/formal/final debt remains.

## Clean independent retained-context storage Source assessment

Actual nonauthor /root/contract_331_333 reportc1e1df89018441061e707d568193f1bb710d27a85659009f09f9736b369ef904 is0defects/0smells/0nitpicks only for the new daa083-versus-ab6 storage delta. Earlier ended composed-prototype authorship is disclosed and unchanged earlier work is not independently recertified. Root fully read the report and independently authenticated all10382files/361378625bytes plus exact report at a8179a50, then ended the freeze. Root also fully read the whole Source patch and independently verified27members/current5067/fourhunk wholeinverse. All new code is uncompiled/unexecuted. No current layout/cost/drop, fixture, type/borrow or runtime qualification exists. E2/E3 row Booleans mean diagnostic handling of declared pending cases, not reached reader/writer priority success. Any future collector must retain them pending rather than claim24qualified cases. No consuming getter, required-context failure mapping, materialization, credit or spending is approved. Actual late publication/error barrier remains absent. Separate controller preparation/execution decisions and all fullA-ID/provider/Native/backend/resource/mutant/strict/formal/final obligations remain. Status stays draft.


## INT bounded E2/E3 restart characterization

The sole plan remains draft. Adopt only the tests-only recommendation in frozen readiness28319cc81148281b1bb58b8b785700c776e01c92bb01506a801562ae895b4ba4, independently assessed by actual Source-nonauthor /root/restart_f373 in report10b7aa9ba81b65b58db2f3745709d1fec12a3d56796c8355b37c06e242ff477f,0defects/0smells/0nitpicks. Root fully read the recipe/report and independently reauthenticated all5094packet, external-pin and full5067Source checks after review. The freeze ended before this bounded amendment. No full F353 approval, provider completion, product gate or production getter follows.

Use a NEW durable physical copy of recovered F353/tree under F353-E2E3-source-restart1, outside the sealed recovery packet. Preserve the entire recovered original and its manifest. Original private Base9b5efc04 remains historical provenance. Record all actual new physical source identities. Only existing lower text.rs and document.rs may receive tests and inert cfg(test) bridges. Whole owned-edit removal must restore exact textdaa083f0/document844f5f2f and every other5065tracked/356compiler input. All old24diagnostic labels, bodies and expectations remain exact, including their pending E2/E3 rows. No old Result is replaced by a fabricated error.

The new E2 document-owner test first qualifies the ordinary Ready reader and real registration before its later duplicate-body error. It then compares the same actual source_document pipeline with needed snapshot reserve failure, retained Pending metadata, actual first parser error, publication absence and reached private partial facts. If the fault or later parser is unreached, report that premise gap. Do not change admission to manufacture priority.

The new E3 uses the existing actual checked-checkbox reader, setter and prepare_template_field_from_read setup. Qualify a sufficient-buffer positive before separate zero/short existing mutable-slice writer schedules. Compare Ready/Pending actual writer error kind, output prefix and real counters. Preserve spent work and partial effects. No universal rollback, zero-byte or environmental OOM claim is authorized.

A bounded cfg(test) pub(crate) bridge inside text.rs may configure/reset the existing numeric snapshot fault sites and inspect primitive retained-state categories from a caller-borrowed FieldOriginRegistry and optional Field. Reset/disable gates must prevent leakage. Do not expose private facts in production, add a public API, recursively lock, acquire unrelated Source authority, mutate facts, retain payloads or infer a current usable join from a failed-reader fact. Observer allocation is diagnostic work. Exact bridge implementation and assertions require fresh independent Source assessment after actual qualification.

Do not add the proposed production tri-state getter, parser-consumption probe or materialization barrier in this scope. Actual context-required error policy, old-writer priority versus context-before-copy, exact producer/API/transaction ownership and F362 readiness remain open. No credit, role, Source remint, preparation, allowance, writer bypass or refund changes. Source must freeze with exact selectors/rows and full inverse before any separately reviewed compiler grant. Future target /private/tmp/rdocx-s961-f353-e2e3-restart1-target is exclusive to this new physical tree and must stay absent until that grant. Full A1-A10, Native/resource/mutant/strict/formal/LOCAL and final sprint obligations persist.
