# F-X353, Align template copy Field credits with XML spans and quoted switches

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: F-X331, F-X360, F-X362
**Test gate**: regression

INT approves the operative prospective contract on 2026-11-30 under the standing recommendation-adoption ruling. Genuine independent whole-contract pass2 reports zero defects, zero smells and zero nitpicks on plan SHA-256 `189ffd91792ea31192b6d0e3844816721fd0804f6f7444cf068dec29112e73fd`. The review is `.claude/reviews/F-X353-whole-contract-pass-2.md`, SHA-256 `672e651d7304de8d87314231a1e170156c3c8ac51054bf247c7cf93f152520ea`. This approval supersedes historical draft and reconciled design-approval stops below, preserving every selected G3/G4, Source, funding, typed-cause, acceptance and test obligation. Actual F362 LOCAL completion and integrated ancestry remain required before claim, together with the formal F331/F360 prerequisites. No current callable availability, implementation, runtime, funding, LOCAL or final-gate credit is asserted.

**Design closure, current**: the complete prospective contract is submitted for different whole-contract assessment. The final Q1680 current closure reconciliation explicitly governs the historical approval stops at former lines9/85/101/249 and the former F362-draft dependency statement at135. It distinguishes selected design mechanisms from missing implementation and qualification evidence. Status remains draft. It grants no source implementation, claim, LOCAL, runtime or approval credit. A demonstrated undefined mechanism or missing mandatory positive remains a design stop, as stated in that reconciliation.

**Historical closure statement, preserved as evidence only**: incomplete. The shared XML recipe, rejected final catalog and experimental allocation event have executing investigation evidence. Exact per-Field demand and pre-debit transaction ownership remain under investigation. The part-pool prototype is not the recommended shipping ownership model. This draft cannot be approved until that factual gate is closed. The final section, Q560 complete typed producer outcome direction, is the current concrete prospective error-transport contract for independent assessment. Its39-callable public inventory and explicitly named writer storage/scope amendments, including the Q1670 nested-producer correction, supersede the older seven-callable and zero-new-storage summaries only for those duties. Neither whole-plan approval nor current canonical API availability is asserted.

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

Prospective provider scope is nine existing files: `crates/rdocx-oxml/src/text.rs`, `document.rs`, `revision.rs`, `placeholder.rs`, `content_control.rs`, `drawing.rs`, `glossary.rs`, `ruby.rs` and `crates/oxml-core/src/raw_xml.rs`, existing unit modules and the listed HLD files. The finite frame-routing scope selection below supersedes the earlier two-file and three-file scope limits only for its explicitly named duties. The bounded derived-parser direction below permits investigating one existing capture generic for actual slice and WordXmlInput readers. Exact mapped-proof sharing and both genuine instantiations remain pre-Source requirements. No new crate, module, source file, trait, flag, public carrier, binding or other generic is selected. Native adoption belongs to F-X333 and is exercised in a separately labelled composition prototype here.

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

### First required-context materialization boundary

For the next bounded design step, select the first `compose_sources` wrapper in `remap_fragment_companion`, not its later `repeat_source`. In the frozen F353 E2E3 source, Native field.rs:8129 completes this wrapper before edit discovery at :8134 and repeat at :8152. A later failure or pruning does not erase that earlier actual materialization. Required initial context would qualify the new exact-Field credit recipe before this copy, rather than replace current writer namespace authority. This selects a production boundary, not an approved getter or completed consumer.

Preserve the existing order in lower document.rs:7348 to :7369: source assembly, existing sticky-refusal check, actual XML admission, copied-demand validation, reservation, then materialization. Assembly/map/range/arithmetic and already-sticky errors remain earlier than new context qualification. The existing reservation combines checked preparation, sticky capacity refusal and successful ledger mutation. Calling a getter before it can change error priority, while calling it afterward can fail after committed debit. Separate its checked preparation from one touched-delta commit before adding any consuming getter. The capacity decision that qualified same-Field credit can overcome must be distinguished from old invalid/sticky states, with literal Pending-versus-capacity ordering specified in the implementation-ready contract. No new error order is approved by this boundary selection.

The current `ScopedWordSource`, map pieces and merged coverage do not provide an exact marker-aware Field/facts channel at that call. `original_for` still requires the actual live FieldSource join. Physical tuple reversal, common part, equal bytes, operand events or an ownership Boolean cannot substitute for it. The next amendment must carry exact existing facts or unknown through the actual parser, assembly and first-copy route, demonstrate complete images and nested/shared exclusions, and name the real output-buffer and ledger owners. No new signature, attachable identity, strong source graph, retrospective credit or whole-map rollback clone is authorized. Generic writer/error, all backend and full F362/provider obligations remain separate and pending.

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

The selected Q560 inventory includes seven additive lower callables, comprising two free functions and five operation methods, plus the separately selected existing core capture signature change. Public error behavior and no-binding-change qualification remain explicit.

- `docs/hld/03-architecture.md`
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


## Selected owner transport shape, full closure still pending

INT read F353-owner-shape-proposal1 HANDOVER21fb311d/PROPOSAL0fe22eef and actual independent owner-shape design pass1, SHA53aad831, with0defects/0smells/0nitpicks in its bounded factual scope. Root independently authenticated all6packet members and23phase inputs,29checks/11471395bytes/0mismatches. The frozen historical source and phase plan snapshot remain distinct from later canonical intent. This assessment supplies no Source, runtime, full-contract approval or implementation readiness.

Select the existing successful-publication collector/map/assembly channel for the next design closure. Prefer one text-defined crate-visible concrete demand-owner record with private interned facts Arc and exact current Weak, rather than exposing OriginalFieldFacts or FieldSource fields. This carries real data and lifetime conditions, with no public attachable authority, strong Source/model graph, new trait, generic or registry. A complete numeric original image and exclusive-original partition on immutable facts is a proposed storage scope amendment requiring complete scanner producer proof before any Source grant. Existing positive envelopes and Begin-only keys remain insufficient. Ownership attribution stays separate from the existing charged Field-demand metric, and unknown demand stays unfunded.

The thirteen-row first-wrapper table is the concrete next priority contract: retain old assembly/sticky/admission/map/arithmetic and incurable emitted-overflow precedence, distinguish immutable context/image Pending Allocation/Size from Unknown, and resolve Pending before new credit-dependent finite capacity. One prepared output Vec and touched input/key/output deltas must precede one actual commit/direct-copy completion. New outward errors, deterministic base allocation and current revalidation remain proposals until full closure. No existing reserve API is claimed to implement them.

Still close the actual scanner event-to-exclusive-partition roster, complete changed-emitter chunks and derived work versus exclusions, positive Native paths where Source outlives its model, stable current-join revalidation and fallible touched-key insertion, plus downstream generic-writer priority. Conservative weak expiry to Unknown cannot silently remove promised positive routes. Full F362, A1-A10, shared physical recipes, per-materialization/prepayment/active-original filtering, backend/resource/mutant/strict/formal/LOCAL/final obligations remain. Next design work must resolve those concrete seams, not begin a consuming getter or repeat E2/E3.


## Scanner correspondence and actual retained-model scope

INT read scanner/lifetime readiness ANALYSIS3436e25c and independent pass1 report2e63a8ea,0defects/0smells/0nitpicks in its bounded factual scope. Root authenticated five packet members and nine inputs,14checks/10105503bytes/0, copied them into canonical ignored custody and removed only the verified temporary packet. This supplies no Source grant, current canonical rebase, full contract approval or runtime acceptance.

The exact six assembly classes Run/Hyperlink/Control/Comment/Extra/HyperlinkExtra supply ordered numeric image correspondence, not exclusive ownership. Existing complex events discard the typed Result byte span and Instruction/Separate raw-slot relation before the completed End can retain them. The next proposed numeric sidecar must originate in the actual direct-child event capture and same stack consumer. Simple empty/ordered/nested/flat branches likewise need actual nested/opaque intervals at their existing selector/capture seams. No second parser or later model-text matching may reconstruct that authority. Shared run shells, child Fields, Generated bytes and unknown raw content stay excluded or uncredited.

The scoped Native fragment Document remains alive through the selected wrapper and can retain successful notes/comments models. Temporary note-ID rereads do expire first, but that does not establish a positive route where all corresponding current publishers expired. Keep exact preparation/COW and multiple-reader current relations open. A latest read boolean, shared facts Arc or arbitrary live same-key publisher cannot substitute for the actual producing current relation, and dropping a transient representative must not invalidate an explicitly related persistent producer.

Next close the retained or forwarded current publisher for each demanded first-wrapper interval after actual preparation, plus complete typed/nested source partition and independent recipe/work accounting. Conservative Unknown remains real base-paid demand, not full positive backend closure. Current-emitter attribution, stable pre-debit revalidation, touched transaction capacity/error order, full F362 and all original A1-A10/LOCAL/final obligations remain pending.

## Proposed bounded post-preparation producing relation

Consume ended current-publisher readiness e2861e42/report4ab54f44 as factual
research only. The exact refreshed footnote model, rather than its loader or
a temporary ID reread, is retained through both remap wrapper sites. Preserve
the actual scoped refresh handback and exact Source/package Arc pairing,
installed notes model generation and actual FieldSource location. Current
canonical/historical correspondence stays limited to the recorded exact spans.

The proposed bounded contract is the paired producing-relation proposal1
REPORT.md. It recommends a Native-private weak installed-footnote binding and
the already selected opaque lower facts/current-Weak annotation, with actual
producer-coordinate and forwarding selection. These are data-bearing candidate
shapes, not approved types, constructors, cross-crate visibility or APIs.
Native cannot access lower private facts through pub(crate). Minimum callable
construction/validation interfaces and any public SemVer exposure remain OPEN
before Source. No strong model/Source graph, latest-read selector, arbitrary
same-key substitute or unbounded read/destination history is permitted.

At successful scoped refresh, associate the actual returned Field with the
installed CT_Footnotes Arc generation, operation, exact paired package/Source
and actual collector interval. A later copied carrier is a different Source:
transport only its real clipped/translated copied pieces and preserve the
root producing coordinate. Generated insertion/replacement bytes inherit no
producer. Numeric demand remains the old coverage metric, separate from
exclusive owner entitlement. Envelopes/shared shells do not become exclusive.

Capture an explicit run_field_for_write projection edge while its real caller
and projected own coexist, including the exact selected ranges and derived
map. A dropped temporary projection may be related only to that retained
explicit predecessor, never another same-key owner. Identity-only COW must
capture the freshly parsed current map/facts before identity changes and bind
the actual registered successor, not merely copy source_id/owner_id.

At the eventual true pre-debit owner, validate the actual current notes Arc,
root Field location/current Arc, registry facts/map, exact pair/operation and
finite selected forwarding relation. Weak upgrade alone is liveness only.
Require an ordinary shared borrow of the actual current model/immutable input
selection through later use, or genuine owner revalidation before commit.
Registry guards precede and are released before parser/output/ledger locks.
This selects no actual guard, getter, error, reservation or debit interface.
Stable-borrow/touched-transaction integration and error ordering remain OPEN.

Required unexecuted producer cases are retained refreshed footnote, changed/COW
refresh and transient projection with retained explicit predecessor positives.
Keep temporary reread/recency, live same-key impostor, wrong/expired predecessor,
wrong Source/package/operation, failed reader and generated/nested/shared/opaque
negatives. Missing or ambiguous relation remains Unknown with actual demand
unchanged. It cannot consume another Field's entitlement. Immutable context or
image Pending remains distinct and unconsumed. Positive producer relation does
not establish the missing exclusive image or byte/work recipe.

Account for actual Weak/control-block retention, facts Arc references,
per-current-root path/interval storage, map splitting/forwarding and validation.
A model Weak can change Arc::make_mut dissociation/allocation behavior. Actual
layout/COW/drop/capacity evidence and fallible metadata/error placement are
required before acceptance. No zero-cost or universal recoverable OOM claim
is introduced. Metadata never silently changes old parser Results or sticky
resource policy.

Endnotes and later-import nonempty demand/producer proof remain OPEN. Complete
scanner partition, physical recipe/work, changed-emitter attribution, old and
new priority, touched output/key transaction, F362 current read-context/LOCAL,
A1-A10/backend/API/materialization/filter/prepayment/resource/mutant/formal and
all final barriers remain OPEN. The sole plan stays draft. This proposed
append and private contract require different independent assessment and Root
adoption before any separately directed Source proposal. No getter, E2/E3
rerun, credit, spending, materialization, source grant or runtime is supplied.

## Bounded retained-root cross-crate composition recommendation

The cross-crate API-contract proposal1 REPORT supplies the source-cited current
callable/operation/variant matrix and remaining private construction gates.
Recommend exactly one prospective additive method on existing lower
ScopedWordOperation, using existing public Source and Field types only:

```rust
#[doc(hidden)]
pub fn compose_sources_with_retained_note_fields(
    &mut self,
    pieces: &[(Option<&ScopedWordSource>, std::ops::Range<usize>, &[u8])],
    producer: Option<(&ScopedWordSource, &[&crate::text::Field])>,
) -> Result<ScopedWordSource>;
```

This method is not currently available or implemented. Its substantive private
join belongs at the real existing composition pipeline, without a new forwarding
wrapper, parser or writer. Existing compose_sources keeps its signature and
ordinary callers. No new public type, constructor, token, field, trait, generic,
callback, binding or flag is selected. Existing F353 shipping scope stays the
two lower files. Native installed-model/pair custody and wrapper threading need
separate F333 adoption reconciliation, not implicit Native scope expansion here.

The pieces argument retains original copied/Generated semantics and every
existing mandatory source/map/admission/work error. producer=None or an empty
Field slice supplies no added producer association and retains old Unknown
demand and ordinary composition result/refusal. No empty-success shortcut or
new mismatch error is introduced. A foreign producer anchor or unproved owner
similarly leaves that interval Unknown. A bad piece-source anchor retains its
existing error. Borrowed inputs last only through this synchronous invocation,
with an owned ordinary Source result and no strong retained model/Source graph.

For Some, Source is the exact successful producing Source paired at scoped
refresh. Fields are borrowed from actual current installed notes, selected by
Native physical note/paragraph/accepted-run/content slots. Lower must validate
its own operation, successful handback, current Weak/facts, producing coordinate
and explicit copied/forwarded interval record. Caller Field references request
that check and mint no authority. Same key/bytes/name, logical ordinal alone,
latest read or arbitrary live owner cannot substitute. Duplicate roots or
overlapping records cannot create duplicate ownership or contributions.
Generated/shared/unsupported child intervals keep real Unknown demand.

Selected positives remain direct accepted root Fields of the exact retained
post-refresh model, the corresponding newly installed COW-refresh generation,
and real writer projections with their explicitly captured retained predecessor
and output-map edge. The transient Weak need not stay alive when that exact
predecessor remains current, and cannot be resurrected. Existing public accepted
run paths can resolve this narrow subset. Deleted/ruby/textbox/nested and other
unproved physical variants stay Unknown, as already contracted. Universal
locator coverage is not required to close this narrow API shape, and this pass
does not claim full factory or A1-A10 coverage.

Native can privately compare actual installed notes, package and related Source
Arcs, but cannot name lower Field.source, facts, registry or crate-private maps.
Those stay private. A current installed-model and immutable input-pair borrow
must span any later validation/use frontier, or the true owner must revalidate
after reentry before commit. Weak liveness is not current membership. Real
Weak control blocks, Arc::make_mut dissociation, root/path storage, dedup and
validation work remain charged. No free second path walk is selected.

The exact borrowed signature is a prospective interface recommendation, not
closure of its missing private producer protocol. G1 freezes actual successful
reader associations instead of numeric union. G2 captures the supported root
and actual projection/identity-COW predecessor/output-selection edges at their
real producers. G3 closes bounded fallible metadata staging, partial effects,
immutable Pending versus Unavailable and old reader/writer error priority
before Source. G4 closes stable-current revalidation and the real touched
input/key/output transaction, exclusive partition and byte/work recipe before
funding. G5 retains independent exact API/scope review and Native F333 adoption.
G6 retains F362 current read-context, sufficient correspondence, first ingress
and actual LOCAL debt. Nine exact function spans do not discharge G6.

The proposed method transports/authenticates only producer relation. It grants
no input role, allowance, entitlement, credit, debit or exemption. Positive
relation still is not exclusive original bytes or complete transaction proof.
No new public attachable receipt/facts, reader return-type change, persistent
reread history, registry scan, new Source quota or generic framework is selected.
The method is additive real Rust surface even with doc(hidden), retaining
three-host SemVer, package dry-run/size and docs riders. No Python/WASM addition
is implied. None of those final riders ran in this documentary phase.

Retain temporary reread, same-key impostor, wrong/expired producer, failed read,
wrong pair/operation and Generated/nested/shared/opaque negatives. Endnote and
later-import nonempty demand/producer proof remain open. All A1-A10, private
representation/error/transaction/recipe, materialization/filter/prepayment,
provider/resource/mutant/formal/LOCAL and final gates remain pending. Sole plan
stays draft. No getter, E2/E3 rerun, Source code or runtime is supplied.

## Bounded private retained-note producer construction

The private-producer contract proposal3 REPORT recommends the G1/G2 lower
representation and same-site construction protocol for the already adopted
prospective compose_sources_with_retained_note_fields method. This does not
implement that method, close G3/G4 or authorize Source. That phase covered
the two existing lower files. The current prospective capture scope above
adds one existing core file, with Native F333 installed-model/pair threading
and F362 actual provider prerequisites separate.

The lower producing occurrence anchor is the actual ScopedWordSource's existing
publication Arc<Mutex<WordPublicationCoverage>>, paired with its real operation
Arc. It is not a fabricated Weak<ScopedWordSource> from a borrowed Source or an
address-only identity. Every existing Source constructor gives its own collector
allocation. Borrowing the actual producer validates that exact collector and
operation. Carried annotations keep the producing anchor when later Sources get
new collectors. Numeric coverage never manufactures identity or producer proof.

Add one private data-bearing producer slot to Parsed FieldSource. It owns a
OnceLock<FieldProducerOrigin>, initially empty. Its custom Clone returns an
empty slot for the Clone branch. With one strong plus existing Weak,
Arc::make_mut can instead move an initialized slot without invoking Clone.
True current-Weak validation rejects that stale moved row. The selected
forwarders must take/reset the actual exclusive after slot before mutation,
covering both branches. Clone clearing alone is never sufficient. New FieldSource has no positive row. A direct Field clone that
shares the same actual source Arc still requires real current-model membership.
An empty inline slot still reserves its large record storage. Adding it to
Parsed can enlarge the entire FieldSource enum and every Arc<FieldSource>
allocation, including ordinary/unset and New cases. Avoiding an initialized
association/image vector is not avoiding that whole-type cost. Actual old/new
size/alignment, every-variant allocation, capacity/drop/COW and retained-Weak
storage evidence remains pending, with the sprint memory targets authoritative.
No future Box/Arc fallible API or hidden allocation route is assumed.
The row owns only bounded coordinate images, actual facts Arc and Weak operation,
producer collector, retained-current owner and emitter identities. No strong
model or Source graph, Source read-history table or new registry history exists.
Payload drop releases the row and image vector. Retained carriers keep only their
own finite flat weak/facts pieces and real control-block costs.

Read, IdentityCow and RunProjection are distinct private derivations. Read and
IdentityCow bind owner/emitter to the actual current allocation. IdentityCow
also records its immediate real pre-COW allocation, never the older previous
parameter's source identity. Projection binds the retained predecessor as owner
and actual temporary projection as emitter. Images retain producing-Source,
retained-owner and actual emitter raw-coordinate ranges, with complete proved
copied correspondence and equal nonzero elementary lengths.

At the actual whole source_notes success, stage_note_root_producer uses the
existing registry's exact live source/map/facts and real collector tape to
construct only supported direct accepted roots. This is not a merged-range
reconstruction or latest-read selection. No child of a failed whole reader
publishes a row. install_producer checks the actual emitter source and bounded images before
one-time installation. Read/IdentityCow owner equals emitter. Projection keeps
its distinct real retained predecessor, rather than requiring it to equal the
temporary emitter. Exact duplicates are idempotent. A
conflicting association cannot overwrite the old one or select the latest read.
Native installation and pair validation are still required before a composed
current-model association exists. A temporary reread cannot replace that owner.

At retain_field_source_identity, snapshot actual current's Ready row/map/facts
after the old initial semantic checks and before its real source COW. Only after
old nested reconciliation and register_forwarded success may the exact after
owner receive the flattened identity edge. No strong before-owner clone is kept
to change COW behavior. Through the exact exclusive &mut FieldSource returned
by the existing Arc::make_mut, take/reset its OnceLock before original writes.
Only that after payload is cleared, preserving any other shared old model.
Authenticate before Weak while live before mutation. In the actual weak-move
branch it may then expire, so the post-success constructor consumes the validated
owned snapshot without requiring a second old-Weak upgrade. It stamps only a
fresh true after Weak. Snapshot/clear/drop/error ordering remains an exact G3
prerequisite. If current was unbound, COW grants no producer row. A
later actual successful scoped refresh can create its new R2 Read birth.

At run_field_for_write, reuse its actual splitter ranges, detached map and
materialization. While real predecessor and projection coexist, stage the
retained/producing/projected-coordinate relation. Take/reset the actual exclusive projection slot at its real Arc::make_mut
before original raw mutation. Install only after the old register_forwarded
succeeds. An already temporary projected predecessor is
outside this narrow route. At the actual field raw writer, only its existing
same-record raw allocation can stamp that emitter's exact relation into the
real map. Replace inherited optional rows for that raw field map with this
actual snapshot, rather than appending stale owners. Missing or unproved
metadata adds no association and leaves existing numeric demand unchanged.

FieldProducerPiece is an opaque lower data holder with a copied weak/facts
witness and producing, retained, emitted and carrier-output ranges. The existing
WordSourceMap gains a finite separate producer vector. Slice clips actual
intersections. Extend/concat shifts only carrier output by actual prior length.
Generated/replaced bytes have no row. Closure/edits preserve only real copied
pieces. Actual emitted-map discard also discards the row. Do not change the old
map-retention predicate merely to retain metadata. word_only keeps a proved
relation only when that same real byte map survives, while preserving its old
role clearing. New materialized/repeated Source collectors never replace the
original producing anchor. No map function derives a row from numeric union.

Preserve the old WordSourceMap equality used by registry registration, excluding
these optional producer rows from its prior physical/map comparison. Producer
validation and duplicate equality are separate exact Weak/facts/range joins.
An optional annotation difference cannot create a new old correspondence error.
This is not a new public equality or matching-byte authority.

The selected method stages an ephemeral offered-root index through substantive
private stage_offered_note_roots, authenticating actual current Field slots,
registry/facts/current-field predicates and actual producer/operation. Numeric
keys index validated Weak/facts records only. Q-S961-INT-350 closes the prior
existing-carrier-only bootstrap gap with a direct copied-Read constructor.

## 8. Direct reader seeding at the real first copied selection

Q-S961-INT-350 repairs the independent pass1 D1, not a prose-only correction. P2's existing-carrier-only join cannot bootstrap the mandatory R1/R2 refresh roots. The original Source is immutable: source_notes constructs a local admitted map at LD:7738, returns fresh Fields at LD:7772, and never adds their rows to source.source_map. Preparation has already emitted related writers before ND:31241. After ND:33282 the first note copy is ND:41946, not a Field raw write. Earlier writer rows bind old owners. This proposal therefore adds a substantive private Read-row-to-copied-carrier constructor inside the already selected public method. It does not mutate that producing Source or wait for a writer that never runs.

The adopted compose_sources_with_retained_note_fields retains the real source_assembly validation, sticky/admission/arithmetic and reserve/materialize path. The new relation work may not preempt the old mandatory piece-source, generated-conflict, bounds, map, admission or work failures. No extra source_assembly pass, copied XML buffer, parser, raw writer or second reserve/materialization is selected. G3 must settle the exact staging/failure frontier within this single existing pipeline before Source. A valid normal-success seed path is specified here independently of that unresolved new-failure policy.

First, substantive stage_offered_note_roots stages the actual borrowed current roots using their registry live Weak, exact existing facts Arc, real current Field unchanged/source-metadata predicate, operation, slot and supplied producer's actual publication Arc. Its numeric keys are indices only. Same source identity alone cannot validate an instruction/cache edit. Read/IdentityCow direct owners must be actual current emitters. No slot is obtained from numeric coverage or a Source read-history lookup. None, empty, expired, foreign-operation or unsupported optional context contributes no relation and leaves ordinary composition result/refusal and demand intact. In particular, a foreign optional producer is not passed through a new outward check_source error. The piece Source still receives its original mandatory check.

For each actual tuple (Some(copied), selected, empty generated) at the existing source_assembly loop LD:7402, use the actual preceding output length B and the already validated copied range. There are two distinct routes:

1. Fresh direct seed. Require copied.operation to be the same actual operation and copied.publication to be the same allocation as the supplied successful producing Source and authenticated row. The collector Arc is the occurrence identity, not its numeric tape. No ancestor/original-part/name/byte match substitutes. For every authenticated Read or IdentityCow image (current C, retained R, producing P), intersect P with selected S. For a nonempty I, set delta=I.start-P.start and n=I.end-I.start. Construct a flat piece with producing I, retained R.start+delta..R.start+delta+n, emitted C.start+delta..C.start+delta+n and output B+I.start-S.start..B+I.end-S.start. Check all bounds/additions and actual copied-source length. The row already records complete elementary actual copied correspondence from successful reader capture. The seed does not infer correspondence from equal lengths or NumericDemand. No pre-existing producer piece is required. Do not seed a temporary RunProjection as a direct Read.
2. Transported carrier. For pieces already present in copied.source_map, take only their actual selected output intersections, translate all domains by the same clipping offset and output by B. Authenticate against the actual offered current owner/facts/producing witness when this call requests qualification. Read/IdentityCow require live current owner/emitter. Only the explicit real RunProjection edge permits an expired temporary emitter with the exact live retained predecessor. When copied is a descendant with a different collector, this existing-piece route applies. Never pretend its local coordinates are producing coordinates merely because original-part ranges match.

Within the lower files, select this additional substantive private callable in text.rs. Opaque records remain lower-private. document.rs supplies the actual copied-source anchors, already checked length/range and actual output base at that same assembly iteration:

```rust
pub(crate) fn stage_copied_root_producer_pieces(
    roots: &HashMap<usize, FieldProducerOrigin>,
    operation: &Arc<()>,
    copied_collector: &Arc<Mutex<WordPublicationCoverage>>,
    copied_len: usize,
    selected: Range<usize>,
    output_base: usize,
) -> std::result::Result<Vec<FieldProducerPiece>, ProducerMetadataFailure>;
```

Its substantive work is the authenticated direct-seed geometry above, not an umbrella validator. It accepts only rows already staged from actual borrowed roots and rechecks weak allocation identities and row geometry. It cannot be invoked publicly or receive caller-fabricated facts. The normal returned vector is added to the actual resulting assembly map once, alongside transported pieces. It does not add a numeric publication entry, original image, exclusive owner, input role, allowance or debit. Identical direct/inherited duplicates coalesce only by the same complete witness/coordinates. Incompatible overlap is unqualified, never duplicated ownership. The temporary vectors/index and capacity/split costs are real G3/resource obligations.

The reader's initial elementary geometry also needs a callable lower-private bridge between the two actual files, because WordPublicationPiece fields are private to document.rs. Select WordPublicationPiece::stage_producer_read_images(pieces, owned, collector), returning Result<Vec<(Range<usize>, Range<usize>)>, ProducerMetadataFailure>. The first range is actual captured Field-raw output and the second is actual producing-current input. text.rs selects the actual entry.publication bucket for the actual supplied collector, then passes that explicit borrowed piece slice and entry.publication_owned to this document.rs operation. The integer bucket key only locates candidates. In document.rs it rechecks each actual piece collector Weak and clips actual copied publication pieces by those retained-owned intervals, emitting only interiors proved copied and equal-length by those pieces. It does not substitute entry.map for this fresh capture tape or scan every prior collector bucket. Capture-window endpoints alone do not fill an interior. text.rs supplies the exact entry/live Field/facts and restricts shape before installing the Read row. The numeric owned mask only filters actual copied images, never authenticates the owner or creates an image by itself. No new public map accessor/type is selected. Visibility of the private failure enum and these substantive operations is pub(crate), with all witness data private.

### 8a. Native F333 must call at the actual first selection

This is an explicit recommended F333 scope/adoption requirement before Source, not an implicit expansion of F353's two-file shipping scope. Its existing Native document.rs/field.rs work must cover the first selection at ND:41946, rather than supplying context only at the later NF:8129 wrapper. The chosen public lower method is unchanged, with no extra public API.

At successful related-footnote refresh ND:33282, retain a Native-private binding in that part's existing TemplateMainSources related entry, associated with the actual source put back at ND:33284. The binding carries Weak<CT_Footnotes> to the exact installed self.footnotes Arc, Weak<Vec<u8>> to the actual immutable package Arc and Weak<ScopedWordSource> to the actual stored related Source Arc. These Arcs really exist in Native, unlike a fabricated lower Weak from &Source. It additionally stores finite direct-root physical locators (note index, paragraph index, accepted run path, content index), produced from the actual installed generation at successful refresh. Use existing public accepted-run-path/RunContent Field access, not lower source/facts access. Store no Field clone, strong notes/source graph, logical-ID-only authority, previous generation or persistent reread list. Replacement/removal of a related entry replaces/drops its binding. Other related constructors/take-put paths carry no valid binding unless they preserve these exact actual Arcs and successful generation. Enumerating locators and their storage has real work/allocation cost, still F333/G3.

At the existing fragment_note_dependency_in &self frontier ND:41910, resolve the story/owner and namespace scope through the exact original calls first. related_story_sources obtains footnote bytes from the package directly at ND:33893, with Cow::Borrowed for non-comment parts. Existing related_source at ND:11161 requires the exact package Arc stored in the entry. The old source/owner range therefore selects the actual package-paired parent, not a reserialization. At the old composition position, require the binding's weak identities to match the currently borrowed self.footnotes Arc, current package bytes Arc and actual parent Arc, using Weak::ptr_eq with downgrades of those real Arcs, not equal bytes or an upgraded old model alone. No additional strong FieldSource snapshot is taken. A stale or absent binding goes through the ordinary composition path with no added relation.

For a valid footnote binding, resolve those bounded physical locators against that actual immutable installed model, borrow the actual current direct Field references into a temporary Vec<&Field>, and call exactly once:

```rust
let selected = operation.compose_sources_with_retained_note_fields(
    &[(Some(parent), owner.full.clone(), &[])],
    Some((parent, retained_fields.as_slice())),
)?;
```

The producer argument is the actual parent Source paired with this successful refresh. The copied tuple is also that actual parent here. This is the exact direct-seed case. Offering all bound roots in that one part is permitted: the lower actual source-local intersection, not note ID or locator ordinal, decides which bytes were actually selected. Locators request validation, not certify current facts. Lower own slot/facts/current-field validation remains mandatory. No additional XML scan/parser/writer/whole-copy is introduced. F333 must account for resolving stored paths and temporary reference storage rather than claim a free second walk. A path that no longer resolves contributes no authority, with required R1/R2 fixtures still proving valid supported locators do resolve.

Keep the original close_source_namespaces, Arc wrapping, repeat_source and finish_source sequence at ND:41949..41953 after that one composition. NF:6189 receives that selected annotated Source exactly as today. Its later NF:8129 prefix/copied-middle/suffix wrapper and apply_template_source_edits transport the seed through existing map operations. They do not need another public signature or pretend a raw writer ran. Generated wrapper/ID/closure insertions receive no inherited row. Old no-scoped-source/endnote/unsupported branches retain their existing behavior. At any later relation validation/use or transaction frontier, Native must hold the actual current model/pair borrow or revalidate the same real identities after reentry. The initial binding is not perpetual membership authority. That later stability/transaction duty stays G4/F333.

Exact Native change inventory is the existing TemplateMainSources related-entry representation and its producers/consumers, successful notes installation in refresh_related_story_caches_in, fragment_note_dependency_in's single footnote composition call and field.rs's existing import/transport call sites. Reconcile TemplateMainSources initialization, from_fragment_read, take/put and fragment-source handoff paths, so a binding is transferred only when its actual model/package/Source identities are preserved. This reconciliation must be a separately adopted F333 contract before implementation. Existing field.rs calls at NF:6189 and remap_fragment_companion's NF:8129 do not receive caller-made lower tokens. They preserve the normal data/control flow and copy count. No F333 plan file is claimed present or approved by this packet.

G3 must close the exact new Native locator/reference allocation failure stages against the old story/scope/selection errors, and lower staging versus the single original composition's old error order. No silent allocation-to-Unknown, new early parser error, fallback second copy or invented fallible Arc/Box API is adopted. The normal-success bootstrap above is concrete, while these new-failure and work-accounting rules remain real pre-Source blockers. They cannot be used to pretend a missing seed route exists: this proposal specifies that route and its exact first caller now.

### 8b. Source-local geometry is not original-root entitlement

The three notions are independent. SourceLocalMap here means the actual successful producing Source occurrence plus copied reader/Field-local-to-producing geometry. OriginalRoot means the existing operation-frozen original ingress and its real original correspondence, as in source/source_part at LD:6458/6484. Generated means newly emitted bytes or a None tuple at the actual assembly boundary. These are semantic labels, not invented current Rust variants. A current ScopedWordSource can contain generated original-map regions while still being the real producing Source for a successful fresh reader. source_paragraph at LD:6444 uses generated word_source_map and real writer source_map. materialize_source at LD:7509 has initial_delivery=false and its actual assembled maps and new collector. None of these constructors becomes original input merely by being read or seeded.

A direct seed tests actual current correspondence rather than requiring the whole producing Source to be entirely original. It must not erase a required R1/R2 positive merely because that produced parent has generated framing or initial_delivery=false. This does not relax the existing original_for facts premise: register_occurrence at LT:2771 only reuses an existing actual OriginalFieldFacts Arc for a known original key, and does not mint facts for a wholly generated new root. Such an unsupported fresh root remains Unknown. An actual supported forwarded row can retain facts through its existing explicit real forwarder, never by guessed key or fabricated facts. It still requires the real fresh Read row and elementary current-coordinate image. Conversely, a tuple (None, empty, generated bytes) cannot seed even if its bytes equal that interval. A descendant with another collector cannot seed from original ranges or equal numeric demand. Unproved interiors, newly replaced/inserted bytes, shared/opaque/nested unsupported paths and unmatched owners remain Unknown. NumericDemand is unchanged everywhere and never becomes producer authority. No seed proves OriginalRoot, exclusive bytes, funded work or a Source input role.

Private staged constructors return Option for unsupported evidence and a
distinct ProducerMetadataFailure Allocation/Size for actual metadata failure.
They do not convert that failure to None or choose a new OxmlError. G3 must
close actual handback staging versus old numeric/read_facts partial effects,
COW snapshot, exclusive slot take/drop and projection error priority, raw-map preparation, every new
Vec clone/extend/slice allocation and offered-index construction before Source.
Current derived Clone and ordinary Vec push do not prove fallible staging.
Immutable context/image Pending remains distinct and unconsumed. No sticky
policy, silent fallback, rollback or public error mapping is adopted here.

Real costs include whole-enum/all-variant Arc payload layout, bounded vectors,
Weak/control-block and facts
retention, COW weak dissociation, per-call indexing/validation, map splitting
and drop traversal. Required unexecuted positives are retained direct R1, new
refresh R2, explicit projected R3 and observed identity-COW. Retain temporary
reread, same-key/impostor, wrong operation/pair/owner, expired source/predecessor,
unbound clone, failed reader/forwarder, unsupported nested/shared/opaque paths,
generated edits, duplicates/conflicts, unchanged physical-map equality and
read/drop history-bound negatives. Actual capacity/layout/drop and metadata
failure tests remain required. A required real COW branch pair must exercise two-strong Clone and
one-strong-plus-Weak dissociation without an extra observing strong Arc. Both
selected after slots reset and rebind their true Weak only after old success.
An occupied stale slot cannot relabel a required R1/R2/R3 positive as Unknown.
Other unreviewed mutable paths stay unsupported until their real clear/rebirth
protocol closes. No E2/E3 or compiler/runtime result is supplied.

G4 complete exclusive partition, physical byte/work recipe, changed-emitter
attribution, Pending/capacity and real touched input/key/output transaction
remain OPEN. So do endnote/later-import proof, F333/F362 and all A1-A10, public
API/package/SemVer, resource/mutant/LOCAL/formal/final gates. Sole plan stays
draft. Only this documentary private protocol is recommended for independent
assessment. No new public token/getter/attach/constructor, changed reader return,
trait, generic framework, source file, Source grant or funding permission follows.


## Finite G3-B2 owner policy adopted, 2026-11-21

Root fully read and adopts independent G3-B2-closure-contract-pass1 with zero defects, zero smells and zero nitpicks for the finite proposed choices. The governing supporting packet is `.claude/scratch/F-X353-G3-B2-closure-supplement-20261121/`, four-member manifest6ebc7d50915e6a9ed23b4677fa05c0608af0b75f731a22aaaecb512a1d862341, together with unchanged47-member owner packetaa921fb1. Its exact current source aliases, call sites, finite output roster and failure discriminators remain binding. This adoption closes those policy choices, not source feasibility, funding, whole G3/G4 or the full story.

The existing public revision getter owns a registry-only independent root. Its complete old Result and reached mutation/clear/COW effects precede new metadata failure. Explicit lower-private recursive joins defer to their complete old owner. A new public getter metadata Err may precede unvisited higher Native/layout old errors, refining the earlier whole-caller promise at exactly that exposed boundary. Existing old-versus-old ordering stays unchanged. No new rollback or universal concurrent-frame proof is claimed. Checked serial exhaustion must preserve the same old-owner error priority without wrap, reuse or successful producer-qualified handback.

Capture metadata failure immediately after each real map-producing mutation or acquisition, and before output/map replacement, extraction, discard or immutable as_bytes callback handoff. Creation serial matches the actual owner. The real ordered-field output survives a generic writer callback through immutable bytes, while its matching frame is saved/restored around synchronous independent reentry. No private mutable output escapes that finite graph. An actual first failure after its matching owner ends is a source stop. Existing normalization-before-capture lock order and restore-only Drop remain.

Standalone pending composition executes old assembly, sticky/admission/coverage checks and one successful reservation, then returns metadata Io before materialization. Joined private composition may perform the actual temporary copy to preserve later old parser/writer/grammar errors. A complete old-success joined owner with pending returns metadata Io and provides no successful outward Source/model/bytes. This narrows zero-materialization to standalone refusal. The pending temporary is unqualified and earns zero new key entitlement, producer proof or input role, while reached old work remains spent. Earlier genuinely qualified copies retain their once-earned entitlement under the standing materialization rule.

Allocation maps to payload-free OxmlError::Io with OutOfMemory. Size, including serial exhaustion, maps to InvalidData. Size dominates merged Allocation. Existing complete-owner Err wins within the boundaries above. No new variant, formatted payload, Resource alias, quota, Source role, heap token, TLS or allocated registry is selected.

The complete touched-key/input/work transaction, exclusive recipe coupling, serial/type/borrow/concurrency feasibility, Native F333 custody/seed stages and actual F362 provider remain barriers. No source grant follows. Preserve A1-A10, original seven backend promises, real-needed-allocation discrimination, all mutants/restoration, local source/RED/GREEN/scoped/strict/microscope and every final integrated rider. The next author phase designs G4 mechanics from real owner APIs, without implementing them or assuming this finite policy already supplies a transaction.


## G4 transaction shape adopted, 2026-11-21

Root fully read/adopts independent G4-transaction-contract-pass1 with zero defects, zero smells and zero nitpicks for the proposed Result-path algorithm. Preserve3member8cc2e329 and its actual source pin/finite proof boundary. A non-Clone crate-private prepared packet stages actual touched keys, union edits, row/credit capacity and the real single destination buffer. The proposed prepare_source_publication_copy and complete_source_publication_copy serve actual composition and nonzero namespace closure. Completion consumes the packet, checks lengths and revalidates live owner balances before committing exact per-key/input/emitted deltas and filling reserved bytes, with no later Result gap. Source fields prepare first and move afterward. Namespace no-copy moves earn zero.

Unknown demand consumes old base first. Exact owner demand then uses remaining base and only its own unused plus new contingent entitlement, under the active-part and once-prepaid rules. Committed allowance is L+U+sum(C), emitted is E+D and each residual is B+G-C. No converted global surplus, unrelated-owner subsidy, repeated-credit event or new semantic ingress. All arithmetic is checked. Failed new qualifying staging commits no new grant/debit/input/work delta. Adopted pending-old-only reservation and joined temporary copies retain their separately specified old spend with zero new credit.

Keep the existing BTreeMap and logarithmic union behavior. Its existing infallible node allocations and actual Arc allocation remain disclosed allocator/abort/unwind limits, not imaginary recoverable APIs. Stage all new fallible key/row/credit metadata and byte capacity, with no whole-map clone or sorted-Vec substitution. Actual exclusive derived image/facts/recipe routing, emitter demand/transport at real write/reserve boundaries, metadata budget/type/concurrency, complete G3/G4, Native F333 and F362 remain barriers. This adopts an algorithm contract only and grants no source implementation or execution. The next bounded author work supplies the actual exclusive producer/demand bridge without creating a formal F353-to-F333 completion cycle.


## Complete-image and scalar bridge direction, 2026-11-21

Root fully read the complete-image/scalar supporting contract and independent pass1 with zero defects, zero smells and zero nitpicks. Preserve the three-member packet `.claude/scratch/F-X353-complete-image-scalar-contract-20261121`, manifest578c8ad9a006608fd974a1e385f8d77f6004dc9965015bb5f1cad3990aaa1ee9, and its exact finite barriers. Adopt the bounded private direction, without public API approval, Source grant or whole design closure. Both semantic-renames proposals use actual BTreeMap<String, String>.

A complete contribution image must originate in the successful real Simple/Complex scanner, with exhaustive exclusive physical spans and actual initial inherited scope. Shared shells, nested/opaque holes and missing metadata cannot become complete ownership from a Begin key or publication envelope. Mandatory ordinary Simple and isolated Complex positives require their actual partitions, with no repinning to unsupported. Verified reference-derived images may forward the existing facts Arc through actual successful reread registration when generated replacement spans break the old physical key. Keep physical equality, original roles, initial delivery and current-input membership unchanged. Per-Field forwarding alone is not whole-reader success or Native installed Read membership.

Contribution eligibility and demand identity differ. A later changed current cache may spend previously earned entitlement for the same authenticated live owner without earning new contribution. Explicit private scalar emission stamps and real mapped producer partitions select that owner. Nested/generic/raw output defaults to Unknown, never the enclosing Field. The one G4 ledger remains under the actual normalized owner, with scalar-only G=0 and exact once-prepaid transport. Preserve checked encoded sizing and old local/overflow/sticky/map errors before any new commitment, stable owner revalidation and existing normalization-before-capture order.

The actual derived-current parser must consume the exact prepared immutable chunks without a second whole owned intermediate or parallel decoder. Arithmetic retained_owner_work does not perform that parse. Exhaustive scanner/storage/resource, checked attach/publication, scalar helper/caller, serial/borrow/concurrency and lock feasibility remain pre-Source requirements. Native identity and reference errors are physically interleaved, so two whole-input methods do not establish equivalent old outcomes. Prove a validation-only route without duplicating semantic target selection, or separately design and review the narrow shared event-walk alternative. No selected-span infallibility, new third carrier or callback framework is assumed. Preserve F333 binding, F362 budgets/genuine LOCAL, A1-A10 and all backend, scoped, HLD, microscope and final riders.


## Native old-event schedule bridge, 2026-11-21

Root fully read and adopts independent native-error-schedule-contract-pass1 with zero defects, zero smells and zero nitpicks for the conditional architecture. Preserve four-membercfe4bc6495b76691b5498d7c332ddda77d1fc0ed32b12bb73702b408a412c626 and its actual call census. Select the additional doc-hidden lexical proposal bookmark_reference_instruction_target(&str) -> Option<(Range<usize>, String)> in existing lower text.rs. It shares one semantic implementation with both actual Native inventory/selective old-span validation and lower physical recipe. It returns no Source authority, Field identity or quota. This expands the prospective API/HLD10/SemVer work list, without making a callable available or granting implementation.

Native keeps its exact actual XML event walk and identity-before-reference validation schedule. Shared target selection gates the old Simple source-span check only for an actual changed mapped target, with the original Native Error::Other and payload. Inventory and remap retain their distinct real Text/CData decode guards. Ordinary hyperlink anchors remain Native, including map-presence span checks for same-name mappings and relationship-id exclusion. Final Field physical edits alone come from the one lower recipe after the old event walk succeeds. No duplicate semantic decoder, Native replacement recipe, public scanner carrier or callback framework is selected.

The static permissive-parser slash-key counterpath defeats a universal admission-to-span-infallibility assumption. It is not an executed Source/parser finding or stricter input policy. All seven direct remap callers, no-edit behavior, exact old error conversion/visit order and hardcoded semantic/physical controls require source and actual qualification. Added lower scan/recipe failures and repeated shared selection are real work under the old-owner pending rules, never automatic free funding or authority. Actual lower lexer equivalence, reduced state stack, capacities, higher caller errors, derived chunk parser, exclusive images/forwarded facts, scalar locks, G3/G4, F333/F362 and every local/formal/final gate remain open. Next bounded author work resolves the actual derived-current parser frontier, without source mutation or a second whole derived intermediate.


## Derived-current parser and existing core capture scope, 2026-11-21

Root fully read the derived-parser-chunks contract and independent pass1 with zero defects, zero smells and zero nitpicks. Preserve three-membera879b784738ce9642c4e8b55cc11dc828c6f85bd95bf073c49f002161b9dad37. Select the bounded direction and explicit prospective existing-core-file scope revision above, not an available generic capture, working parser, implementation grant or complete F353 design. HLD03 joins the impact list, with raw-XML/API/risk, F357 capture compatibility and final SemVer riders.

Expose the real admission helper's already checked current beside its completed affine summary, with every reached old child/maxima/error check first. Measure through the same actual Simple branches and real Complex stack over prepared immutable chunks, under the exact retained initial scope. A private completion choice may omit aggregate root FieldSource/group materialization only after actual semantic and checked postconditions. It does not create a fake empty-source model, new ingress/facts/Read or zero-work fallback. Count every real run/result/paragraph/semantic/metadata copy and drop, including a run as large as a Field. The prohibited additional buffer is preliminary whole-derived coalescing, not genuine existing subtree work.

Existing WordXmlInput has Pieces/BufRead but lacks bounded windows. Existing core capture is slice-reader concrete. A prospective generic plain capture must serve actual slice and chunk readers through one unchanged event-emission algorithm. Preserve the mapped public entry's genuine slice-only pointer/remaining-length/BOM/initial-event proof. Exact private sharing remains a pre-Source barrier, with no numeric/equal-byte substitute, duplicate capture loop, one-implementer trait, new generic framework or core dependency on lower WordXmlInput. This is the narrow structural exception to the former two-lower-file/no-generic scope, contingent on two actual instantiations in the eventual source.

Complex measurement additionally requires its actual completed root, entire extent/form, valid isolation and real post-group summary/transfer predicates. Do not stop at the first End or remove mandatory isolated positives as Unknown. Constructed-current versus measured-current, actual prepared chunks, lexical every-byte splits, Simple branch/None/error and mapped/plain capture controls remain unexecuted. Source/type/borrow/work/storage/error/scalar-lock, complete-image/forwarding, G3/G4, F333/F362 and every LOCAL/scoped/HLD/microscope/final gate remain open. Next author phase must concretely close shared capture proof before any source selection.


## Exact plain and mapped capture sharing, 2026-11-21

Root fully read and adopts capture-sharing-contract-pass1 with zero defects, zero smells and zero nitpicks for the finite proposed mechanism. Preserve three-member736a60cb259cabb630e20e0066e0ebe7e3ea308cf34f1a7490d5030ab4551338, with historical and current plan pins distinguished. The same existing capture loop may use a private optional noncapturing borrowed-remaining function pointer. Plain capture supplies no proof/accessor. The unchanged slice-mapped entry still creates its original begin proof and supplies the actual dereferenced slice projection. Q694 additionally defines the independently proved birth, checked-source and accounted-birth slice recipes in the same final body, while plain capture supplies no getter or metadata frame state. Nongeneric position keeps identical checked logical/BOM offset, suffix length and actual input-suffix pointer predicates.

Retain all three original observation points, including after-position evaluation on a read Err, record validation before Writer emission, unproved-transcript discard and the original event/error match. Preserve the entire existing Event/Writer/EOF/GeneralRef/depth/trim/buffer schedule and ignored reserve hint. No new input enum, custom trait, public callback, parallel capture loop, core-to-lower dependency, equal-byte or numeric authority substitute is selected. Count generic code and indirect projection calls without promising layout/inlining/performance.

This selects a private sharing direction, not implemented helpers, compiled lifetimes, API compatibility or a successful chunk consumer. Eventual source must genuinely instantiate both slice and actual prepared-chunk readers, retain every old core/mapped assertion and test function-pointer/inference/cross-chunk/EOF/error/backing/BOM/unread-tail behavior and affected formats. Complex complete extent/validity/post-group summary, actual initial/derived image geometry, scalar locks, G3/G4 capacities/error/ownership, F333/F362 and every local/HLD/scoped/microscope/formal/final gate remain open. Next bounded author phase resolves isolated Complex postconditions before a source grant.


## Isolated Complex final-current reduction, 2026-11-21

Root fully read and adopts isolated-complex-postconditions-contract-pass1 with zero defects, zero smells and zero nitpicks for its finite proposed domain. Preserve three-member6eb37efbbdab80b596c4d16204fe0a017d48bfec18c327b272718e339ec5ff5f. Refine the private metric outcome from the earlier Option sketch to distinct NotTyped, Unqualified and Measured dispositions, with real parser/admission Err and new metadata Pending kept separate. No new public return type or canonical callable is supplied.

Keep the actual full complex event/stack scan, one pending End metric and complete run capture/parsing before projection. After EOF require the real valid/nonempty/source predicate, one complete sole-owner group, empty stack and entire selected extent. Share the existing checked grouped affine raw replacement and actual borrowed-cache-run maxima. The real close and final group use the same frozen source arrays/parts in this isolated domain, so the replacement length agrees. Actual empty internal boundaries make transfer and typed-boundary paths unreachable, preserving End current as final current. Existing splitter fallback errors remain shape None, with no first-End success or fake source-empty model.

Canonical Field raw and a larger consumed Source window are different coordinates. Actual capture/image atoms cover every needed canonical byte, while omitted physical lexical gaps remain Unknown/base demand. Translate the one real reference recipe through that actual relation, never an envelope or equal-byte match. Demonstrate mandatory direct single/multi-run positives under real scopes. Actual ancestor declaration insertions may be outside the descendant image only through proved clipping, with inherited context retained. Any indispensable generated inside-root byte remains an exact provenance stop requiring separately reviewed real insertion-origin transport, without hypothetical atoms or wholesale positive rejection.

This selects finite postconditions/algebra, not implemented parser equivalence or successful image/derived-copy evidence. Actual complete-image translation, types/borrows/capacities/old errors, shared capture source and both real instantiations, any inside-root provenance, scalar locks, G3/G4, Native binding/F333/F362 and every local/scoped/HLD/microscope/formal/final obligation remain. Next bounded author work supplies the actual scalar/mapped locking and predebit transaction, with no source grant.


## Governing overlapping-root correction, Q-S961-INT-421

INT registers Q421 under S96.1 F-X353 from the scalar transaction author's cited design analysis. Adopted G3-B2 closure CONTRACT.md:9/11 selects one registry scalar frame with save/restore, OWNER-CONTRACT.md:40/42 retains matching scalar work/registry frames, and sole plan:812/816 adopts that sketch while leaving concurrency unproved. Two overlapping roots on the same registry can interleave A installs a, B saves a and installs b, A restores None, then B restores ended a. A serial mismatch detects lost association but cannot deliver A's pending failure. This is a prospective design-feasibility finding, not an executed concurrency result or shipped regression.

Adopt replacing singleton save/restore ownership with an explicitly borrowed stack-owned private frame per independent public root and finite private join/output/emission handbacks. Keep the existing checked shared serial allocator and shared entitlement mutex. No TLS, per-frame heap token/Arc/registry, new public API or second ledger is selected. Actual type/call graph, lifetime threading, ambient transport/prepaid/capture slots at canonical text.rs:3516-3549, reentry, concurrent callable feasibility and old Result/partial-effect/error order require exact proof before Source. Do not declare serial checks or nesting-only tests sufficient. Preserve original packets/reviews and all G3/G4/F333/F362/local/final gates. NextQ422.


## Unavailable frame identity versus serial exhaustion, Q-S961-INT-422

INT registers Q422 under S96.1 F-X353 from the routing author's cited design analysis. The scalar-lock-transaction CONTRACT.md:28 says identity None means exhausted/unqualified with pending Size. Canonical revision.rs:886-890 permits absent read_context or an expired registry and continues with input=None, then can parse/install/clear/COW and return old Ok at891-899. Repeated access after context clear at898 is another valid no-context route. Applying the proposal literally would synthesize Size for an old legacy success. This is a prospective contract/routing defect, not a shipped or executed failure.

Adopt distinct Local/Unavailable routing with identity=None and no pending failure, Ready with an actual registry/checked serial, and actual Exhausted with pending Size. Merge allocation/size failures only when genuinely reached. Metadata call identity remains separate from immutable Field identity and eligibility. Keep actual old kind/parser/install/clear/COW/Result order, complete-owner failure handbacks and no-registry/no-Word behavior. No global allocator, frame heap, TLS or public API is selected. Preserve original four-member76c7d9ea and ended independent review, and independently assess the correction with its actual caller/type routing before Source. NextQ423.


## Review packet member-count attribution, Q-S961-INT-423

INT registers Q423 under S96.1 F-X353 from Root reading the ended frame-routing-scope contract pass1. Its Authentication and census paragraph says manifest56b1 authenticates four members. The immutable MANIFEST.json actually lists five members, including ROUTING-CENSUS.json. The packet and author handover are correct. This is a review-report attribution nit, not a new source/routing fault or invalidation of the five authenticated files.

Adopt a separately cited review correction authenticating five members, preserving the original ended report and substantive assessment. No product, authority, input, result or formal status changes. Source/type/borrow and full routing qualification remain pending. NextQ424.


## Finite frame routing and existing-file scope selected, 2026-11-21

Root fully read scalar-lock transaction76c7d9ea, frame-routing-scope56b1dded7f507fcf4c1dfa3729e1ff7efc3d9ee8eee7e3f0155e127f71c296a6, complete contract and production table, independent frame-routing pass1 and Q423 correction pass2. Adopt the five-member routing contract and its bounded stack-frame, explicit actual clone/drop/old-both-outcomes observations and owned emission/borrowed output/record handbacks. Q423 is resolved at report attribution only. Q421/Q422 prospective design corrections are adopted at contract level, with source/type/borrow/concurrency tests still required. Missing/expired/no-needed context means Local with no invented Pending. Only actual checked serial exhaustion means Exhausted/Size. Routing identity never grants Original Field authority.

Select the minimum nine-existing-file prospective scope listed in Approach: lower text, document, revision, placeholder, content_control, drawing, glossary and ruby, plus core raw_xml capture. The six additions beyond text/document/core are expressly selected for their actual typed routing consumers. No new source file/module/crate/trait/flag/public lifetime or frame API is selected. Generic borders/numbering/styles/paragraph_properties/run_properties remain affected consumers without routing edits only if the concrete observed sink fits their existing inferred Writer and extraction calls. Any contrary typed cause or newly found direct-map discard returns for exact scope reconciliation before source expansion. Native F333 adoption remains separate.

Keep retained public/model/Source/output types owned and lifetime-free. Cell-induced private emission Sync changes require actual consumer checks. Public independent getters own independent stack frames, private joined calls pass the real frame and complete old owner, and no TLS/registry/normalized-frame inbox or second ledger is selected. An actual mutable escape, missing note-emission frame or two independent same-ledger roots is a source protocol stop, never fake Size, silent loss or authority by parent flags. Complete old parser/install/clear/COW/Result/partial effects precede new failure selection.

The finite198-row assignment and supplemental typed holder table close this handoff design question, not compilation, all possible callers, source readiness, storage/funding, staged append/credit commit or full material design closure. Preserve all complete image/scalar/parser/capture/G3/G4/F333/F362/HLD/API/SemVer/local/formal/final obligations. Global draft barrier remains and no new implementation is selected. A final sole-plan semantic closure audit must distinguish any remaining actual material choices from future implementation verification before batch readiness can change.


## Final provider callable selection, Q-S961-INT-425

INT selects the complete proposed lower public surface from semantic-design-closure-assessment CLOSURE-MATRIX.md M1. The exact added signatures are the shared bookmark_reference_instruction_target and bookmark_reference_edits, ScopedWordOperation::compose_sources_with_retained_note_fields, consuming rewrite_reference_source and enter_template_story(&mut self, original_part: Option<&str>). Existing core capture_element becomes generic over its two real BufRead inputs, with the unchanged mapped-capture API and actual shared event loop. No new public frame, lifetime-bearing carrier, Python/WASM binding or hidden SemVer exemption is selected. These are design contracts, not available canonical functions.

The story setter resolves Some only against the actual frozen part_names and stores the selected original index in the same normalized ledger that decides exact-key consumption. None or an unknown name clears it. It uses the existing mutex and adds no allocation, cloned name, parsing, lookup authority, Result, error, grant, serial or input enrollment. It is only a necessary filter. Actual producer/facts/key/demand/copy qualification remains independently required. F333 resolves the genuine expanded original before calling, clears at the normal boundary and abandons the private candidate/operation on failure. No independent authoritative duplicate state or guard framework is added. HLD03/04/10/14 and final three-host SemVer/F321 remain mandatory. Root adopts the INT recommendation without a user question under the standing ruling. Final combined independent contract assessment remains due. NextQ426.

## Final entitlement and metadata growth selection, Q-S961-INT-426

INT selects operation-local HashMap<OriginalFieldKey, CreditTotals> under NormalizedOutputWork, with checked unused exact-key balance only. Fully stage each new owned physical tuple key Vec with checked count/width/isize and fallible capacity before copying. Reserve the actual destination HashMap before inserting a missing key or mutating counters. Existing-key balance updates allocate nothing. Keys are bounded by the actual existing interned OriginalFieldKey set, not historical destinations or materialization count. No whole-map rollback clone, new origin table, part pool or mutable facts is selected.

For new producer/image/demand/recipe/touched/suffix vectors and prefix strings, check the real requested geometry and grow fallibly before copying/inserting. Geometric requests use max(required, checked_double(previous_requested)) after checked element-width and isize limits. Track requested growth separately from actual allocator capacity. For Vec and String, use try_reserve_exact only when actual growth is needed, with additional = checked_goal - current_len checked before the call. The additional argument is not the total capacity goal. It requests that goal without guaranteeing exact allocator capacity or a multiplier. Preserve the checked required geometry and skip unnecessary growth requests when current capacity already suffices. Actual rows are bounded by the real producer/event/copied-piece/image fragmentation and touched existing owner sets. Stop disposable metadata allocation after Pending. Preserve actual parser storage, simultaneous old/new buffers, leases, cumulative copy demands and dead-row retirement. No larger quota or universal OOM guarantee is selected.

New allocation/size failures use actual ProducerMetadataFailure Allocation/Size with Size dominance and the adopted G3 complete-old-owner priority. They never become Unknown. Existing BTreeMap/Arc infallible allocation limits remain disclosed. Actual capacities/high-water, checked growth, resource sufficiency and absence of a fallible postcommit step remain implementation/acceptance evidence. The G4 one-buffer staged commit and all old error/partial-effect rules remain unchanged. Root adopts the INT recommendation without a user question under the standing ruling. Final combined independent contract assessment remains due. NextQ427.


## Governing final callable consolidation, 2026-11-21

The immutable three-member semantic-design-closure-assessment6407561b0635209fb6acc2c3c0739504c3ee1d1ab37c23647e991b0eb9f1aaf7 CLOSURE-MATRIX.md M1 and Concrete private callable consolidation supply the exact proposed final signatures and private handbacks incorporated here, subject to combined independent assessment. Q425/Q426 above explicitly select their public and storage choices. These govern older illustrative absent helpers and statements leaving final surface/storage unselected. No older prototype API is imported as available or completed.

Use DerivedFieldDisposition NotTyped/Unqualified/Measured for both real Simple and Complex measurement, exact checked WordXmlInput windows, actual validated_forwarded_facts and an existing-entry attach after the old register succeeds. New metadata failure goes to the real frame and is never a successful Unqualified. Keep prepare_source_publication_copy/complete_source_publication_copy one reserved actual buffer, real source/demand revalidation under its actual owner and direct within-capacity fill with no generic callback or postcommit fallible step. field_owned_scalar_emission explicitly takes its real Field and ProducerCallFrame. The owned emission stores no borrowed frame. Private scalar publication holds the actual synchronous borrows and preserves immediate prepaid/old reserve rules. Use one FieldDemandSegment representation with explicit Unknown gaps, never an all-raw scalar stamp. Keep the nine-file actual routing/observer and prepared map-append signatures already selected.

Inside-root generated bytes and required unbound endnote/later-import nonzero-credit consumers remain exact conditional coverage stops. An actual required positive depending on either needs its real producer/custody contract before that coverage can be approved. No required counterfixture is invented from historical wording, no all-Unknown substitute qualifies a mandatory positive, and no new generated atom or Source/input/grant is selected. F333 must reconcile the concrete first selection/validation/rewrite/story activation contract without creating a completion dependency cycle. Genuine F362 LOCAL remains before formal claim. Full implementation and final runs are later qualification of these selected algorithms, not a requirement to choose their design. Formal draft/global barrier unchanged, no Source grant.


### Final selected callable signatures

These proposed signatures are the governing tracked contract. They are not available canonical APIs until implementation and normal verification. The original five-callable subset is below. Q433 adds the notes method and Q560 adds the typed repeat method, for seven additive callables total. The compose/rewrite returns include the selected Q560 extension:

```rust
pub fn bookmark_reference_instruction_target(
    instruction: &str,
) -> Option<(std::ops::Range<usize>, String)>;

pub fn bookmark_reference_edits(
    xml: &[u8],
    renames: &std::collections::BTreeMap<String, String>,
) -> Result<(Vec<String>, Vec<(std::ops::Range<usize>, Vec<u8>)>)>;

impl ScopedWordOperation<'_> {
    pub fn compose_sources_with_retained_note_fields(
        &mut self,
        pieces: &[(Option<&ScopedWordSource>, std::ops::Range<usize>, &[u8])],
        producer: Option<(&ScopedWordSource, &[&crate::text::Field])>,
    ) -> Result<Result<ScopedWordSource>>;

    pub fn rewrite_reference_source(
        &mut self, source: ScopedWordSource,
        renames: &std::collections::BTreeMap<String, String>,
        other_edits: &[(std::ops::Range<usize>, Vec<u8>)],
    ) -> Result<Result<ScopedWordSource>>;

    pub fn enter_template_story(&mut self, original_part: Option<&str>);
}
```

The existing core capture signature changes to the following. The mapped capture signature remains unchanged. Its existing slice reader and actual prepared WordXmlInput chunk reader justify the generic.

```rust
pub fn capture_element<R: std::io::BufRead>(
    reader: &mut Reader<R>, start: &BytesStart<'_>,
) -> Result<Vec<u8>>;
```

The final private disposition, actual frame arguments and concrete demand naming govern earlier sketches. They preserve the adopted semantic/error algorithms. FieldDemandSegment is the one private output-range plus optional validated owner representation, with explicit Unknown gaps.

```rust
enum DerivedFieldDisposition {
    NotTyped,
    Unqualified,
    Measured(DerivedFieldMeasure),
}
fn measure_reference_derived_field(
    input: WordXmlInput<'_>, initial_scope: &[String],
    frame: &ProducerCallFrame,
) -> Result<DerivedFieldDisposition>;

fn validated_forwarded_facts(
    field: &Field, actual_map: &WordSourceMap,
    operation_registry: &FieldOriginRegistry,
) -> std::result::Result<Option<ValidatedForwardedFacts>, ProducerMetadataFailure>;

impl WordOperationWork {
    fn prepare_source_publication_copy(
        &mut self, map: &WordSourceMap, fields: &[Range<usize>],
        bytes: usize, destination_len: usize,
    ) -> Result<PreparedSourceCopy>;

    fn complete_source_publication_copy(
        &mut self, prepared: PreparedSourceCopy, chunks: &[&[u8]],
    ) -> Result<Vec<u8>>;

    fn field_owned_scalar_emission(
        &self, field: &Field, frame: &ProducerCallFrame,
    ) -> std::result::Result<FieldXmlEmission, ProducerMetadataFailure>;
}
```

The actual Simple register and completed Complex parser consume validated facts only after their old registration succeeds. Existing-entry attach checks actual live Weak/entry/map/facts agreement, preserving publication data and map equality. It is neither another register nor a future public getter. New metadata failures are observed by the exact frame and never returned as successful Unqualified. The scalar constructor's new metadata failure is observed before the old Unknown/base route completes its real owner.

The two real copy consumers are compose_sources and nonzero close_source_namespaces. Prepare owns the real reserved destination and staged touched proofs/deltas. Complete revalidates exact sum/source/owner/demand/balances before one commit, directly fills reserved capacity under the real normalized lock with no generic Writer callback or registry acquisition, and moves prebuilt final Source fields. No-copy closure earns zero, and constructing/dropping/replaying a packet grants nothing. WordSourceMap prepared-append and all actual observer/collector/joined-getter signatures remain as already selected, with no postcommit Result.


## Recoverable metadata reserve callable, Q-S961-INT-427

INT registers Q427 under S96.1 F-X353 from final-semantic-contract-pass1 D1. The selected M2 paragraph named infallible reserve_exact despite requiring recoverable metadata Allocation/Size handback. Adopt try_reserve_exact for actual needed new Vec/String growth, with checked additional = requested_goal - current_len, not a total capacity passed as an additional count. Existing sufficient capacity needs no growth request. Preserve checked count/element-width/isize bounds, requested versus actual capacity, destination-before-copy staging, G3 complete-old-owner priority and the disclosed existing BTreeMap/Arc infallible limits. This corrects a prospective callable contract, not source or executed runtime. Original closure matrix6407561b and ended pass1 remain immutable. Independent finite pass2 must assess this correction before final design closure. NextQ428.


## Public provider metadata boundary selected, Q-S961-INT-432

INT selects the narrow new public compose/rewrite/recipe call boundary from F333 current-consumer CONTRACT.md:6 for F-X333/F-X353. Each actual lower public root completes all reachable old lower guards, Source/map/range/sticky/admission/work and I/O Results first. Its new metadata failure may then precede unvisited later Native close/repeat/finish, crop/source replacement, dependency/import/callback/format/publication work, as enumerated in that contract. Preserve all old-versus-old ordering. This is an explicit new-call boundary, not a hidden cross-crate join, universal whole-Native-old-error promise or automatic extension of the registry-getter exception.

No Source/Pending carrier, retry, second writer/decoder, extra operation or new allowance is selected. G4 qualifying failure commits no new grant/debit/input/emitted transaction deltas. Its separately selected pending old-only route preserves actual reached old spend, and prior genuine materializations retain their disposition. Actual new payload-free metadata Io errors are not converted to the historical named normalized-work refusal. Exact old lower priority and current actual caller duties need independent combined assessment before consumer approval. NextQ433.

## Typed note-loader metadata receiver selected, Q-S961-INT-433

INT selects source_notes_with_producer_metadata for the actual Native loader ND30314, which otherwise catches every source_notes Err into Default after its existing zero-text check. Preserve the complete old source_notes Result in an outer Result. Return the SAME actual old successful CT_Footnotes together with a separate inner Result carrying ONLY new producer metadata after old success. Outer old Err follows the exact old zero-text-check/Default path. New metadata is never inferred from a shared Io kind/string or an allocated private marker.

This is an explicit sixth additive lower public callable beyond Q425's five, with no new public type/frame/token/failure enum or binding. Reconcile its F353/HLD03/04/10/14 and actual three-host SemVer/F321 inventory. The old source_notes adapter retains its chosen public-root finalization. Both methods share one actual old parse/registration/install body, never another reader/model/preparer. Existing F353 nine-file provider scope and F333 Native document/field/template scope remain sufficient prospective locations, with all concrete private constructors/borrows still to qualify.

The actual Native outer-success path installs the real returned notes, stages inner failure with its actual call owner and withholds successful new producer-qualified bindings on Pending. A Native-private optional output borrow on the real ScopedDocumentRead carries THIS loader's completion/source/package and metadata scalar to its immediate fragment caller. No graph snapshot, latest-read lookup or post-hoc token is selected. Other constructors pass None. Native locator/reference metadata stays in the actual complete Native owner until after old fallible work and before commit, with both old outcomes observed. No metadata failure becomes empty-note success, Unknown, resource_refused or a hidden G/B grant.

Required literal F333 A1-A21 render/count/formatter/reference/depth/atomicity obligations remain. Old per-part-pool A1-A4 implementation assertions become real per-key producer/demand cases, with no arbitrary extra-byte permission. Conditional required note/endnote/import/inside-image producer coverage stays hard. Consumer approval waits for approved provider contract, claim waits for actual completed providers including F362 LOCAL, and no F353-to-completed-F333 cycle is added. Root adopts both INT recommendations under the standing ruling, subject to independent combined assessment and exact canonical-plan reconciliation. No implementation or formal status change. NextQ434.


### Selected typed note-reader signature

This proposed sixth additive lower callable supplements the earlier five. The separate core capture generic remains an existing signature change. The outer Result contains only old note-reader errors, and the inner Result contains only new producer metadata after old success, as Q433 selects. This is not available canonical API.

```rust
impl ScopedWordOperation<'_> {
    pub fn source_notes_with_producer_metadata(
        &mut self, source: &ScopedWordSource,
    ) -> Result<(crate::footnotes::CT_Footnotes, Result<()>)>;
}
```


## F362 discovery-only Result and future metadata composition reconciliation

Root adopts the independently reviewed Q443 discovery-only property Result boundary in the sole F362 contract. F353 formally remains a consumer of genuinely completed F362, without a reverse dependency or requirement to install unapproved F353 metadata before F362 LOCAL. Current F362 retains actual Source/registry/sticky/Field/root/map/walker errors and owns any new fallible metadata it introduces. When F353 later introduces producer/map metadata at the shared discovery roots, F353 must wire and qualify its actual creation-owner/public-root error policy before discarded output/map/carrier drop on both outcomes. A real Pending failure cannot become None or empty success. No nonexistent hook or conditional future implementation is credited as available now. This is finite dependency/error ownership reconciliation, with all existing F353 source/resource/provider/final gates intact.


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


## F355 additive read-input capture reconciliation proposal

F355 proposes slice-specific capture_element_with_birth_ranges in existing core raw_xml.rs, beside unchanged mapped capture. It carries independent legacy and fallible read-input birth channels through the same actual capture. This is not F353 Original/Word/Source authority. Preserve F353's selected generic plain capture and its two real BufRead inputs, existing shared event/emission behavior and old error/partial effects. No generic mapped-capture expansion or new callback/trait/purpose flag is selected. Exact common source factoring and downstream birth policy require the separate F355 assessment and implementation qualification. This adds no F353 public operation method or metadata state and grants no provider availability.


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


## Private typed-repeat feasibility exception

Select a second independent private source preparation for the reviewed Q560 repeat outcome, on fresh literal HEAD2e9bbe80838a1dde35ec82f78f3187d45359286f at /private/tmp/s961-f336-repeat-outcome-1. Its exclusive /private/tmp/rdocx-s961-f336-repeat-outcome-1-target is separate from the form-observer tree and is reserved but unused. Root authenticated all5567 Git bytes, modes and membership. Evidence is durable under .claude/scratch/F-X336-repeat-outcome-feasibility-20261122. No saved extraction archive was created.

Implement only the selected additional normally compiled repeat_source_with_work_outcome, two private classification enums and substantive shared refusal/reservation/repeat cores in existing lower document.rs/text.rs. Preserve actual legacy signatures, payloads, short-circuit/lock/second-check behavior and real copies/debits. This feasibility base has no selected new F353 G3/G4 metadata/credit implementation. Do not fabricate that missing provider, add credit or claim its qualification. Future integration must retain the selected G3/G4 boundaries. No Native error-wrapper or other compose/rewrite implementation is authorized by this stage.

Add genuine focused tests in existing modules for successful paid repeat/legacy equivalence, actual normalized refusal and foreign membership where reached through real constructors/producers. Do not assign refusal/budget fields, fabricate Source internals, return hardcoded errors, add a quota or force a callback-lookalike into a different layer. If a registry/metadata/other mandatory path has no genuine available setup, disclose it as unqualified rather than inventing it. Preserve every old assertion and add no file/module/trait/feature/callback framework.

The sole author prepares source only, seals complete before/prepared images, diff/inverse and whole-tree identities, and stops for a different source review. No Cargo until INT consumes that review. At most two private source writers work in these separate trees, while Root runs only one Rust lane sequentially with the pinned toolchain. Canonical product, formal states and production integration remain unchanged. This is a bounded feasibility exception within design, not completed provider or full F336/F353 acceptance.


## Q-S961-INT-564, typed refusal guard lifetime

Register independent typed-repeat source pass1 D1, with zero smells and nitpicks. Prepared text.rs4331 binds the normalized-output guard as a named local and retains it across registry acquisition at4338. The baseline lazy Boolean operands release their temporaries at each operand boundary. The source comment and proof incorrectly claimed the overlap was inherited. This changes lock lifetime for existing resource_refused callers as well as the new typed method. No runtime overlap, concurrent failure or deadlock was executed or claimed.

Adopt releasing the actual output guard into a scalar decision before the registry branch, preserving local/output/registry precedence and the real second writer_error query. The [Rust Reference temporary-scope rules](https://doc.rust-lang.org/reference/destructors.html#temporary-scopes) independently support the operand-boundary distinction. Preserve the ended nonzero report and original packet, correcting its activity/guard attribution only in a separately sealed successor. No public API, error payload or provider eligibility changes.


### Guard-release remediation and genuine common control

Prepare diagnostic and repaired Tree2 images before any Cargo. The diagnostic retains the current named-guard overlap, adding only one read-only cfg(test) observation at the actual registry decision and one common deterministic control. The repaired image changes that guard scope and the inaccurate comment, retaining the same observation/test bytes. Preserve all old tests and the three earlier constructor controls byte-for-byte.

The control may observe actual normalized-mutex availability with nonblocking try_lock at the real next-registry decision on a genuinely constructed healthy work object. Its test-local record must not influence classification, wait on host processes, assign refusal/budget/Source fields or manufacture an error. No timing race or executed blocking/deadlock experiment is needed. The expected failing image should violate the mutex-availability assertion and the repaired image should retain the original release timing. These remain expectations until actually run after a different source review. Observation is test overhead, not a public callback, production-state mutation or allocator measurement.

Root retains one sequential Rust lane and the same exclusive Tree2 target, with separately authenticated actual diagnostic/fixed source/artifacts. No Cargo until a different source pass2 is consumed. Future F353 metadata/G4, genuine registry-only/simultaneous/poison paths, Native consumers and full F333/F336/F353 acceptance remain outside this bounded correction.


### Private typed-repeat runtime result adopted

INT fully read the different actual runtime assessment with zero defects, zero smells and zero nitpicks. Adopt only the finite Tree2 evidence: actual intended guard diagnostic RED, fixed check/strict/compile success and eight distinct focused fixed bodies passing. Preserve all named broader provider and Native obligations. Q564 is resolved at this private source/regression scope, without formal completion or production API availability.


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

## Q-S961-INT-694, compose the shared final core capture channels

Normal cross-story inspection identified a final-union callable gap across F353, F355, F346 and F358. The F358 selected checked capture starts from own210 raw_xml.rs206-210 with a three-input common body and assigns its new fourth operand to typed optional metadata failure. Own214 F355 raw_xml.rs343-348 already assigns operand four to CaptureBirthRanges, while the F346 qualified-producer proposal38-47 adds a fifth budget/physical observation operand to that different body. F353's selected generic Reader<R> additionally requires its genuine remaining-slice projection and one shared event/emission loop. These separate prototype signatures do not yet define one composable final private body. This is a final contract/integration finding, not a failure of either frozen private prototype.

INT adopts designing one cohesive private capture-channel frame, nongeneric in its data, plus the already selected genuine remaining-function-pointer operand in the single generic common capture body. Preserve public widths plain2, mapped4, birth4, checked-source5 and accounted-birth6. Preserve old infallible legacy collection, existing fallible birth and F346 shared first-error/budget/physical ordering, and F358's separate typed Size/Allocation/Correspondence channel. Keep the actual Reader/writer/event order and all old Result/EOF behavior. Do not conflate failure owners, duplicate capture/parser/emission, infer source from equal bytes, add a quota/reset/upward dependency, widen mapped capture to arbitrary inputs or silently change selected public APIs.

Prepare the exact common frame/caller/lifetime/error/loop equations in a normal shared-contract packet for different assessment. No public frame or new grant is selected. Existing private F358 Source210 preparation continues unchanged against its explicit frozen authority, and this finding supplies no code-union permission or new prototype behavior. The final integrated core must consume the eventual reviewed common contract before formal completion or final verification. All affected plans must acknowledge that common contract when adopted. NextQ695.

## INT Q694 shared final core contract adoption

Root fully consumed the normal32 handover, complete proposal, read account and callable/failure/trait/order/lifetime/protection proofs, authenticated all32 before and after, reproduced the three source excerpts and both byte-schedule equations, and fully read the different contractpass1. It reports0 defects,0 smells and0 nitpicks, SHA256662bf4f26c4d924417cba95bdccb001269b05549ad1a494a54e3874da1f2d65a. Adopt only the bounded final contract from .claude/scratch/S96.1-shared-core-capture-union-design-20261123, manifest0928b7ce32bb017d0a0055feb48992c423e4cb83c1059d4ba8ea07e6775de9c1. An initial Root excerpt-format assumption failed read-only and was corrected before reproducing all three equations.

The final private common body has four operands: actual generic Reader<R>, actual Start, one nongeneric-in-data CaptureChannels and the selected genuine optional borrowed-remaining function pointer. CaptureChannels owns optional source and independent birth collector states plus optional CaptureObservation. SourceRanges holds the real optional typed failure destination. CaptureObservation holds the one actual primitive balance tuple and optional borrowed physical observer. The existing owned triple remains the private return. This supersedes earlier final-union positional sketches, while preserving their distinct frozen prototype descriptions. No public frame, mode flag, new generic policy, extra parser/emitter or upward dependency is added.

The five final public recipes are plain2 with empty frame/no getter, legacy mapped4 with only its original infallible source collector, ordinary birth4 with optional legacy and independent fallible birth, checked-source5 with only its genuine typed source output, and accounted-birth6 with optional legacy, accounted birth and one budget/physical borrow. Only slice entries request the genuine slice projection. F358 required semantic Mapped capture remains its one old capture followed by separate optional postcapture map work. There is no selected checked-source plus birth/physical combination or arbitrary all-channel entry.

Use one substantive typed view/position/project calculation with explicit family adapters. Old legacy retains infallible growth and unproved None. Ordinary birth retains old projection None and its existing reserve error owner. Accounted birth and physical share that same first-error owner and original ledger. Only checked source publishes its actual Size/Allocation/Correspondence destination. Source and birth cannot disable or replace each other. Static numeric dispatch uses the two actual substantive collectors, while only the real lower physical observer uses a borrowed dyn value. Preserve root initialization, before/read/after/record/Writer order, including pure after-position evaluation on read Err, old outer errors, first-cause priority and successful partial EOF bytes. Birth completion requires the actual matching End after successful writing. No missing transcript becomes source authority or completed zero.

This is four-plan final-contract reconciliation only. Current F358 Source210 preparation continues against its unchanged frozen authority and selected private prototype shape. No actual code union, source lease, compiler or runtime result follows. Before final source approval, enumerate all changed private/helper/protected test callers, preserve every old assertion, prove actual branch/borrow/inverse behavior and genuinely instantiate both slice and existing WordXmlInput prepared-chunk readers. The second actual capture instantiation remains unimplemented. Real fixed frame/generic/getter/storage/work costs, provider/funding, Native/upper/package/Original, B1/B2/B3, full verification, SemVer/F321 and formal/final acceptance remain open.

### Q694 current recipe assessment adopted

Root fully read different current-recipe reconciliation pass1,0 defects,0 smells and0 nitpicks, SHA256cd806247d0c946756ce37d2438fba3b2c565620379899f7a2433c31f77911dce, and postauthenticated all11 evidence members. Adopt the five exact current prose clarifications and full forward/inverse/diff equations. Frozen Source210 private calls and the final shared four-input frame/getter recipe are now explicitly distinguished at their current defining paragraphs, while public2/4/4/5/6 widths remain selected. No source lease, code union, prototype behavior, compiler/runtime, provider/funding or formal/final claim follows.


## Q-S961-INT-736, correct the Complex projector Reader inventory

The F353 normal author found the Root continuation-input HND overstates that project_complex_fields does not construct a Reader. Frozen Source141 text.fixed.rs15359 creates a real slice Reader for hyperlink scope, inside15348-15377. Root inspected this exact branch. The main paragraph grammar Reader and capture remain in the supplied parent entry, while this separate scope Reader remains part of the actual projector.

INT adopts the factual correction. Preserve the sealed earlier input as history and use the explicit supplemental correction. The proposed isolated no-hyperlink profile does not visit this branch, which must be stated as an input-profile restriction rather than absence of a Reader. No source change, general hyperlink support, parser execution or G3/G4 credit follows. The real run-source retention continuation is supplied separately. Register this F353 documentary remediation in S96.1. Different assessment of the resulting normal contract remains required. NextQ737.


F353 Q694 bounded real prepared-reader reduction adopted after normal10/33 pins/16 reproduced Source141 excerpts and different0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-READER-REDUCTION-ROOT-ADOPTION-20261123.json records exact limits. Existing WordXmlInput gets checked descriptor-only bounded windows with fill_buf/consume/len/chunks agreement. Actual Simple capture and paragraph run/raw retention through Complex projection are located. Q736 corrects the hyperlink-scope Reader inventory. The real prepared producer, complete parser/cursor bridge and full metric-current completion remain pre-source gates. Second production capture instantiation is still unimplemented. No F353 plan approval, claim, source lease, provider/funding or formal/final credit. NextQ738.


### Adopted Q694 bounded prepared-reader reduction

# F353 Q694 real prepared-reader reduction

NORMAL DESIGN END at seal. This proposal does not select source, approve F353 or assert an implemented prepared-copy provider. Root owns the sole plan, progress, status, identifiers and later source authorization. The private four-input Q694 frame and public widths 2/4/4/5/6 govern this reduction.

## Located existing operations

The supplied Source141 lower snapshot is the last qualified private typed ordinary compose leg. Its document identity is 167ca67db19e2c375f8bda56accd5a5a1f6d31cfe5fc432fac562efe5e547961 and text identity is 7bde447bff928ea9cd8ddba6f9a61ea86cf7e6351ed0cc6b8a24ee3f2b435dfa. These are Root-authenticated historical private images, not current canonical source. Image paths in ROOT-SOURCE-AUTH are inert. The present author read only the supplied numbered excerpts.

D-WordXmlInput.txt:1304-1392 defines a concrete Clone/Copy WordXmlInput with Contiguous and Pieces variants and actual Read/BufRead implementations. Pieces borrows a slice of immutable borrowed chunks and carries current index/offset. fill_buf exposes the current actual chunk suffix and skips exhausted chunks. consume advances within that exposed suffix. The supplied definition has no checked bounded-window operation.

D-SourceAssembly.txt:5829-5836 owns a Vec of borrowed chunks with actual maps/events/coverage/length. D-source-assembly-producer.txt:7418-7497 obtains each selected slice from the checked actual source or the supplied generated operand, updates maps/events, checks accumulated length and pushes that actual slice. D-compose-piece-caller.txt:7360-7379 feeds WordXmlInput::pieces(&assembly.chunks) to actual admission before its existing reservation/materialization. This is real chunk production and admission, with the actual producer request None. It is not PreparedSourceCopy, reference-derived measurement, G3/G4 credit or a grammar capture instantiation.

The Root inventory covers only the two selected images. It records no PreparedSourceCopy, measure_reference_derived_field or rewrite_reference_source symbol in either. That is a finite selected-snapshot observation, not repository-wide absence.

T-simple-factory.txt:11817-11845 constructs a slice Reader, disables trim and obtains the actual Simple root before selecting ordered or flat behavior. T11999-12012 is the concrete flat run edge: read the actual Start from that same Reader, capture_element on that Reader/Start, then parse_run_raw_with_input on the emitted run. T-run-raw-entry.txt:11623-11646 constructs a separate real subtree parser over the emitted run and preserves its missing-run error. T-run-reader-capture-head.txt:10417-10441 demonstrates that this subtree parser itself captures actual child properties and then parses their emitted bytes. These operations currently require slice readers. No supplied function is already a generic prepared-chunk grammar factory.

## Proposed bounded representation

Amend the existing Pieces variant with an optional exact remaining-byte bound. Keep Contiguous as its existing borrowed slice. The existing pieces constructor supplies no bound. The proposed checked window operation belongs to this same substantive input representation, not a new reader trait, forwarding wrapper, synthetic slice or whole-input buffer.

The window operation takes the actual WordXmlInput and a logical Range relative to its current remaining domain. It first verifies ordered bounds and actual descriptor coverage with checked arithmetic. It walks descriptors, not XML bytes, to locate the actual start. An empty window at a valid boundary is representable. For Contiguous it returns the checked borrowed subslice. For Pieces it returns the same actual descriptor owner with clipped index/offset and Some(range.len()). No byte Vec, replacement clone, parsed model or source authority is constructed.

Bounded fill_buf exposes only min(actual current suffix length, remaining). At zero remaining it returns EOF even if the enclosing descriptor owner has later bytes. Bounded consume advances by at most the actual exposed suffix and remaining count, subtracting exactly that count. Empty physical chunks retain their existing skip behavior. No parser can consume outside the selected window through this input.

The existing len and chunks operations must also honor a present bound. Otherwise a later metadata reader could escape the parser window. chunks retains its existing owned descriptor-Vec behavior where called, with genuine clipped borrowed slices in the bounded case. It must not create a byte buffer. Ordinary unbounded callers retain their existing descriptor collection and no new initial validation scan or allocation. Added fixed state and branch costs remain real. The window operation may not implement validation by calling the existing allocating chunks method.

This is coordinate bounding only. Actual selected image/recipe/owner correspondence must already identify the prepared Field domain. An arbitrary range, equal bytes, a changed namespace, a model or a larger envelope does not qualify it.

## Concrete future production sequence

The actual prepared-copy producer remains to be implemented under F353's existing contract. Its immutable descriptor collection must borrow the actual selected original/canonical bytes and the actual owned replacement operands. It must not borrow a final copied destination or create a complete derived intermediate merely to split that intermediate afterward.

The producer's prepared packet and every replacement owner stay alive and immutable throughout measurement. A measurement call borrows that packet, obtains the checked actual Field window and constructs exactly one Reader<WordXmlInput<'_>> over it. It sets the actual semantic trim policy and obtains the real Start through that Reader's actual buffered event read. It never recreates/reset/repackages the Reader after Start.

At a real capture edge, the same Reader and real borrowed Start enter public plain capture. Its Q694 common call is (reader, Start, empty CaptureChannels, None). No source collector, birth collector, observer, remaining-slice getter, origin proof, budget renewal or typed metadata output is fabricated. The ordinary slice caller enters the same generic body with R=&[u8]. The future prepared caller enters it with R=WordXmlInput<'_>. These must be two actual production instantiations in eventual source. Present existence of WordXmlInput, ordinary chunk admission or a test-only generic call is insufficient.

The Start/event buffer remains live across capture. Reader state and configuration remain unchanged. The captured child Vec is the actual old event Writer result, not a preliminary whole-derived coalescing buffer. A legitimate run can occupy almost the entire Field, so its real capture, subtree parsing, copies and drop cost must still be counted.

For the flat Simple edge, adapt the existing substantive factory to accept the real input rather than running a separate replacement parser. Preserve its root qualification/header, selector, ordered/possible-nested branches, child prefix calculation, run capture, run parser, display extraction, cached segments, admission, late name/None and checked summary behavior. The actual metric completion may omit aggregate root Field/source construction only after its old semantic and checked predicates have succeeded. No fake empty-source Field or successful zero-current fallback is allowed. Ordered and possible-nested paths retain their genuine paragraph/subtree construction work. Exact adaptations remain contingent on the requested defining continuations below.

The existing mapped cursor in T11991/12004-12006 is genuinely slice-specific. A plain chunk Reader obtains no child WordFieldInput from numeric position or an imagined remaining-slice getter. Derived measurement creates no Read membership or constructor fact. Existing required ordinary mapped construction remains its slice path. Forwarded-fact attachment belongs only after its separately proved actual reread/register edge, not this numeric measure.

## Errors, ownership and EOF

Q694 preserves one event loop and the actual before/read/after/record/Writer/clear schedule. The empty plain frame performs no metadata projection. Reader/Writer errors retain their real outer Result and old visit order. Actual matching End behavior remains the same. Core plain capture can return partial bytes on EOF. A successful partial byte Vec is not a completed Field, completed birth, prepared copy or entitlement.

The grammar continuation must execute its actual existing EOF/None/error policy. Derived Complex success additionally needs its actual completed root, complete extent/form, empty stack, final group and checked post-group conditions. It cannot return a measurement at first End merely because capture succeeded. The Simple factory's own EOF behavior must likewise remain distinct from source/provider completion. A later old error wins over optional metadata failure within its adopted owner boundary.

Window validation/descriptor arithmetic and new allocation failures enter the actual owning metadata Pending policy, not an invented successful Unqualified result. Genuine existing parser/admission errors remain their semantic Results. There is no Source, Original, input activation or new quota from this reader. No materialization credit/debit commits from a successful metric alone. Actual G4 ownership and once-prepaid transfer are separate obligations.

## Continuation evidence boundary

The requested finite continuation and Q736 correction packets are now supplied and fully read. Their exact extents and author-read limits are recorded below. No omitted imported helper or full image was followed. The resulting design remains conditional on the explicit private caller/cursor and metric-completion source contracts, not on an assumed missing Reader.

## Exact supplied continuation and reduced scope

The second Root packet supplies the actual paragraph producer and full projector. PARAGRAPH-ENTRY-RUN-CAPTURE.txt:21554-21600 reads the actual run Start, derives its actual namespace scope, captures through the existing cursor only when genuinely supplied, otherwise calls plain capture on that same Reader, and parses the emitted raw run before pushing the real CT_R. The metric chunk path has no control cursor, ordinary output, text-fact output or projection registry. It selects the actual plain branch, not a made-up mapped transcript.

PARAGRAPH-END-AND-PROJECTION.txt:22121-22140 shows the actual paragraph End/EOF/error arms. Only after that loop does T22186-22206 call project_complex_fields with the actual populated runs, run_sources and associated arrays. Therefore the future Complex chunk Reader belongs to that existing paragraph producer. It does not belong to a newly invented Reader inside a Complex stack parser.

COMPLEX-PROJECTION.txt:15256-16186 is the actual projector. It consumes real parsed runs and raw source rows, walks actual complex_field_events, maintains the actual builder stack, and processes actual End at T15541. It performs source-part admission, checked raw length, metadata read and full initial admission at T15548-15599 before source/model construction and normalization. Only T15760-15797 admits a valid top-level completed Field. T15810-15898 then groups real completed ownership and performs actual grouped-source summary checks. Projection is not complete at the first raw End or at the initial summary.

The phrase no Reader inside would be false. The actual projector creates a slice Reader for a genuine hyperlink source at T15358-15368. The selected isolated profile excludes hyperlinks, so that branch is unvisited for that bounded candidate. This is branch-specific unreachability, not global absence of parsing. Supplied T16188-16399 includes adjacent named-owner/helper/type definitions. Those were read as supplied extent context and are not additional imported-callee authority or evidence that the isolated profile qualifies named owners.

T15932-16002 handles actual current-owner/typed-boundary predicates. The isolated profile must establish those branches are not needed from real produced arrays. It must not clear arrays to make them false. T16066-16103 still performs actual field_span_runs, registration where genuinely supplied and the real replacement splice. A private metric completion may avoid aggregate root source/model construction only through the already adopted separate completion factoring after real validity, grouping, summary and transfer/splitter predicates. This packet supplies no completed proof of that factoring and no permission to omit a newly reached real Result. Existing projector semantics and every old predicate remain authoritative.

METADATA-READ.txt:2529-2542 already accepts concrete WordXmlInput and preserves its intentional semantic error-to-parse_error policy. Reusing that signature with the bounded input does not authorize reading its imported helpers. ADMISSION-INPUT.txt:5066-5110 shows the actual current work term and checked scope/source-work prefix. Any returned current must wait for the full existing child/maxima/summary continuation, which is not supplied by this prefix. The current value is not reconstructed by reversing an affine summary or from raw length.

SIMPLE-SELECTOR-ENTRY.txt:12751-12785 proves that the actual selector creates a second semantic Reader over the same raw input today. The proposed chunk adaptation must change that same selector to consume a copied concrete input cursor and retain the same selector algorithm. It is an existing selector pass, not authorization for a new independent decoder. Its unsupplied remainder stays an exact source-readiness obligation. The proposal does not claim its final fallback/error behavior was newly verified.

ORDERED-RESULT-ENTRY.txt:12855-12893 really constructs a synthetic paragraph with opening shell, result and closing shell before parsing it. The proposed window adaptation appends actual result chunks directly into THAT existing required semantic buffer, preserving shell selection, missing-scope error, actual paragraph Reader and old mapped shell proof for original callers. It must not first coalesce the result into another complete Vec. The actual subtree buffer and its copies are retained and charged. In an ordered result almost as large as a Field this is still large, not a constant-cost optimization.

## Required parser and cursor adaptation boundary

Two existing production bodies need to admit actual WordXmlInput input without copying a whole Field first: the Simple factory/selector and the paragraph run producer. Both currently construct or receive slice Readers. Generalizing only core capture does not make either a chunk consumer. The eventual source must include the actual prepared metric call into these substantive bodies, with R=WordXmlInput at their real plain capture edge. Ordinary slice grammar callers and the core public plain caller retain R=&[u8]. A genuine existing raw-run subtree parser may continue to read its actual captured Vec as a slice.

The smallest recommended next source contract is shared existing grammar over the actual reader plus explicit optional slice-only observation at its existing sites. This does not select a new callback framework, reader enum, trait or duplicated parser. It is conditional on exact caller/cursor proof: ControlSourceCursor.capture_element and field_input currently take slice readers. Merely putting their calls behind a runtime None check does not make a generic body type-check for WordXmlInput. No hypothetical conversion, numeric cursor, reset Reader, fake contiguous view or mapped generic API is permitted. The real defining cursor operations must be inspected and a concrete same-proof adapter selected before those bodies can be source-ready. Until then this is an identified private-callable gap, not completed genericization.

A concrete current public2/4/4/5/6 core contract nevertheless remains fully selected. Its genuine remaining getter is supplied only by the actual slice collector families. The plain chunk grammar does not invoke that getter. The private common capture body still has exactly four operands and one event Writer algorithm. Nothing in the lower pending parser bridge adds a new channel combination or changes public mapped/birth/checked/accounted contracts.

## Producer and completion limits

Q736 RUN-SOURCE-RETENTION.txt:21587-21638 now proves the actual ownership move: the real parsed CT_R is pushed first, any real source-fact call succeeds next, then T21626 moves that same captured raw into run_sources. Projection counters follow and only unrecovered runs get their existing projection-end row. A count alone would not establish this edge. The proposed chunk branch must preserve that exact sequence and never synthesize a raw row after a failed parse/fact call. Actual future prepared producer ownership, checked window and actual parser invocation remain distinct from the old ordinary assembly. The selected snapshot contains neither the prepared-copy packet nor derived-measurement implementation. Eventual genuine production callers must exist before the selected generic ships.

This reduction therefore recommends the concrete bounded input and locates the exact existing capture/continuation spine, while retaining parser/cursor, prepared producer and metric-completion contracts as explicit pre-source gates. It does not represent these gates as another public API, grant a source lease or claim full F353 closure.

## Concrete callable and completion recommendation

Retain the adopted private measure_reference_derived_field(input: WordXmlInput<'_>, initial_scope: &[String], frame: &ProducerCallFrame) -> Result<DerivedFieldDisposition> role. It is proposed, not available in Source141. Add a substantive pub(crate) WordXmlInput::window(self, range: Range<usize>) -> Result<WordXmlInput<'_>> operation on the existing representation, with its input lifetime retained explicitly by the implementation. The proposed checked bound must not widen a previously bounded cursor. The range length is byte geometry, never work allowance. Existing real metadata read already accepts WordXmlInput. It can receive an unchanged Copy of the actual bounded input while a separate Copy is consumed by the semantic Reader. This preserves existing selector/metadata passes, not a newly free pass.

For Complex, use the actual existing paragraph producer in its consumed-root form, root=None, with genuine retained initial namespace scope and the actual prepared stream of canonical run/extra bytes. No synthetic paragraph opening or closing tag is inserted just to obtain a Start. The existing loop reads each real run Start, calls plain capture and retains its real parsed run/raw. Actual source-backed namespace bindings must make the legacy unbound-owner fallback in T21535-21540 false. This condition comes from real retained context, not an assumed w prefix. If the actual selected image includes a paragraph shell, that real Start is read normally and passed as the actual root instead. These are distinct actual input shapes whose source selection must be proved. No shape may be guessed from equal contents.

Keep the complete actual projector for an initial implementation candidate, including genuine source/model assembly, old normalization, grouping and final replacement. Omitting aggregate model/source construction is an optional later factoring, not necessary to demonstrate the real chunk capture consumer. The real Field source Vec produced inside the old projector is legitimate semantic construction and must be charged. It is not a preliminary whole-input coalescing buffer fed back as the supposed chunk reader. Returning a measured value still needs the already selected complete-summary/current handback after all reached old postconditions. This packet does not replace that with a model/name/count heuristic.

At EOF the actual paragraph path can still call projection, so separate metric completion must verify the entire selected byte extent, exactly one valid sole-owner group and empty complex stack. Incomplete/no-End accepted old raw preservation remains nonmeasured. Existing old successful None/unprojected shapes remain distinct from errors and from measured positives. Mandatory genuine isolated single-run and multi-run positives remain obligations. A profile failure cannot make every such positive Unqualified.

For Simple, retain its actual same-pass branch semantics. The raw factory currently knows both complete raw and live Reader. Replacing raw with a concrete bounded WordXmlInput requires the actual selector's complete algorithm, byte-window predicates, Empty-root behavior, source retention and mapped-call arities to be reconciled. Ordered result uses its real existing synthetic semantic paragraph buffer directly from result chunks. Flat result uses the same Reader that read its actual run Start. These are precise required transformations of existing substantive code, not claims of available APIs. This bounded packet identifies their input/continuation spine but does not select an uninspected cursor generalization.

## Next exact callable debt and INT recommendation

Seal this normal reduction for independent assessment. The smallest next investigation is the defining Source141 ControlSourceCursor capture_element and field_input methods and their actual direct slice-proof helpers, plus the exact full selector remainder when Simple adaptation is selected. Root must provide those finite ordinary definitions before they are read. They determine whether private generic observation can be factored with the actual genuine slice projection while plain chunks receive no observation, or whether a different concrete shared grammar arrangement is required. No new callback framework, extra trait, new input enum or mapped public generic is approved here.

The two real future core instantiation equations are exact: existing production raw subtree/slice callers give R=&[u8]. Actual prepared-reference measurement over the producer-owned bounded descriptor stream gives R=WordXmlInput<'_> and reaches T12003 for flat Simple or T21590 for paragraph/Complex. Both call the same selected public plain2/common4 algorithm. Until the actual producer and lower parser bridge are implemented and assessed, equation two is prospective and UNIMPLEMENTED. It is not satisfied by ordinary admit_word_input, type existence, a toy test, completed output split into slices or a fake Start.

No further source definition is requested inside this ended normal pass. Independent assessment may accept this bounded reduction with those explicit readiness gates, or identify a concrete missing contract. Source approval, F353 claim, full two-family parser closure and runtime evidence do not follow.


## Q-S961-INT-739, hand completed derived measurement to copy preparation

The bounded prepared-producer author found a missing private handback in adopted contracts. G4 CONTRACT35 obtains prepare eligibility through map/facts, with its unchanged four operands, while complete at37 first receives chunks. Complete-image CONTRACT55-61 defines DerivedFieldImage with facts, raw_len, atoms and producer but no completed derived measure, and75 requires an actual derived parse. Semantic closure CLOSURE-MATRIX109-150 returns Measured and keeps prepare/complete without specifying how that actual completed current/summary reaches the row. Original facts.current cannot stand in for changed derived current. Root inspected those exact declarations.

INT adopts a bounded private record amendment: stage the actual same-window completed DerivedFieldMeasure in that same genuine derived image/map row after measure succeeds, bound to its actual operation, collector, current owner, frame and complete image. Existing prepare consumes its eligibility through that row, without new parameters, public certificates, ambient queues or renewed grants. Exact clipping, clone/move, error, live revalidation, no-copy/replay and once-per-actual-buffer rules must be specified in the normal producer contract and independently assessed before dependent source. Actual materialization remains the sole earning event. Register this F353 remediation in S96.1. Source/type/borrow/fullmetric/runtime/G3/G4/funding/provider/formal/final remain open. NextQ740.


F353 Q694 bounded parser/cursor bridge adopted after normal10/24 direct pins and reproduced18-site equation, different independent0 defects,0 smells,0 nitpicks, report SHA2563f44b5694dd41b57240f6c7cd885687d6200d8bc149c3c03661dd788de3cc6a4. Existing five-input paragraph takes one optional concrete frame instead of the cursor operand, using its same cursor, genuine remaining projection and substantive existing mapped capture method item. Noncapture proofs take actual nongeneric remaining/logical observations with old checks and arities, decoder confirmation stays slice-only. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-CURSOR-BRIDGE-ROOT-ADOPTION-20261123.json. Full private/protected caller census, HRTB/borrow compilation, complete Simple adaptation, actual prepared producer/full metric and genuine two production Reader instantiations remain required before source acceptance. No F353 approval, source lease or formal status change. NextQ740.


### Adopted Q694 bounded parser/cursor bridge

# F353 Q694 concrete parser and slice-cursor bridge

NORMAL DESIGN END at seal. This selects a bounded private callable bridge for different assessment. It does not supply source afterimages, source approval, a prepared-copy provider or an implemented second production instantiation. Source141 is Root's selected historical qualified private lower image, not current canonical source. Earlier sealed packets remain immutable.

## Actual blocker and selected split

The existing paragraph grammar receives Reader<&[u8]> and an optional mutable ControlSourceCursor at T21486-21492. It has eighteen direct Reader-consuming cursor calls across five methods. Simply generalizing Reader to Reader<R> and passing cursor=None for a new chunk caller does not type-check the existing slice-only calls. The generic body must not contain a call whose concrete Reader type contradicts R.

Select two different operations because the actual bodies require different things. Substantive mapped capture keeps its existing concrete method and source4 call. Noncapturing proof consumes actual immutable position operands, not a mutable Reader or capture callback. A single concrete optional paragraph observation frame replaces the existing optional cursor operand. No new reader enum, trait, purpose flag, public API or forwarding facade is added.

The actual mapped capture remains ControlSourceCursor::capture_element at D3466-3544, accepting Reader<&[u8]>. Its actual source/input/registry checks, physical/opening calculations, trim mode, one capture_element_with_source_ranges call, fixed-point fallback, nonlinear map, publication-window transport and WordFieldInput construction remain in that SAME substantive method. It is not moved into a callback wrapper or made into a generic mapped public API.

## Concrete private callable shapes

The following are prospective private definitions in the existing lower source files. They express ownership and callable types, not compiled source.

```rust
#[derive(Clone, Copy)]
pub(crate) struct CursorReadPosition<'a> {
    pub(crate) remaining: &'a [u8],
    pub(crate) logical: u64,
}

pub(crate) struct ParagraphSourceObservation<'cursor, 'input, R> {
    pub(crate) cursor: &'cursor mut ControlSourceCursor<'input>,
    pub(crate) remaining: for<'view> fn(&'view R) -> &'view [u8],
    pub(crate) capture: for<'c, 'i, 'r, 's, 'event> fn(
        &'c ControlSourceCursor<'i>,
        &'r mut Reader<R>,
        &'s BytesStart<'event>,
        u64,
    ) -> Result<(Vec<u8>, Option<WordFieldInput>)>,
}
```

The cursor input lifetime and actual Reader backing lifetime are independent. Only the existing cursor proofs can establish correspondence. The function pointer may not identify those domains by type or equal bytes. The frame has no Reader/event/output/Vec reference and owns no cursor or map. Its three fields have actual duties today in the supplied slice grammar. R is the actual Reader type, not another generic policy. The eventual source must genuinely instantiate the grammar and core with both &[u8] and actual prepared WordXmlInput before this generic can ship. A None type instantiation in a toy test does not satisfy that requirement.

The existing substantive paragraph entry becomes generic in R: BufRead and replaces its current optional cursor operand with Option<ParagraphSourceObservation<'_, '_, R>>. Its reader, scope, root and WordParagraphReadOutput operands otherwise retain their existing roles. Counting self-free associated entry operands, it still has five. No forwarding entry is added. Actual existing crate-private callers construct frame literals at their genuine slice entry sites. Other caller changes must be enumerated before source approval, including protected calls. This contract does not grant an old test-body adapter.

A mapped ordinary slice call supplies the SAME actual mutable cursor borrow and these actual values:

```rust
remaining: |remaining| *remaining,
capture: ControlSourceCursor::capture_element,
```

The noncapturing closure coerces to a function pointer and returns the actual dereferenced remaining slice. It captures nothing and constructs no bytes. The second value is the actual existing substantive method item, not a newly written function that forwards. A chunk grammar call supplies None for the entire observation operand. An ordinary unobserved slice call also supplies None. No arbitrary external caller can construct this private frame, choose a fabricated slice or request a new channel combination.

At a mapped capture site the generic body borrows frame.cursor immutably, copies frame.capture, and calls that R-typed function pointer with the SAME actual Reader, Start and opening_start. The generic call type is valid for R without referring to a concrete slice method inside the generic branch. The actual slice constructor can coerce the existing method because there R=&[u8]. There is no function pointer value or frame constructed for R=WordXmlInput. With no frame, the existing plain capture call executes on Reader<R> through Q694 common4.

## Nongeneric proof operands and signatures

At each noncapture site obtain CursorReadPosition by calling the actual frame.remaining on reader.get_ref and recording the same actual reader.buffer_position. This temporary loan ends at the actual proof call. Never retain the remaining slice across a mutable Reader read, capture or reset. The position is a borrowed observation, not an input grant.

The existing substantive methods change only their Reader operand to CursorReadPosition. Their other operands and return types stay exact:

| Existing method | Prospective operands, including self where present | Width |
|---|---|---:|
| reader_input_origin | input: &[u8], position: CursorReadPosition | 2 |
| unchanged_capture_range | &self, position, captured: Range<u64>, raw: &[u8] | 4 |
| captured_map | &self, position, captured: Range<u64>, raw: &[u8] | 4 |
| field_input | &self, position, captured: Range<u64>, raw: &[u8] | 4 |
| simple_header | &self, position, opening: Range<u64>, start: &BytesStart, prefixes: &[String] | 5 |
| simple_selector | &self, position, captured: Range<u64>, raw: &[u8] | 4 |

These remain substantive methods. No old-signature forwarding facade or parallel proof algorithm is selected. Actual private caller signatures must be reconciled before source. A protected caller conflict is a stop requiring a concrete solution and Root ruling, not permission to change an old body silently.

D3185-3194 supplies the complete actual origin proof. Retain input.len().checked_sub(position.remaining.len()), checked actual input-pointer-plus-physical equality with the ACTUAL remaining pointer, checked conversion of position.logical and physical.checked_sub(logical). Accept only zero or the actual three-byte BOM case with the original starts_with check. There is no decoder predicate in this existing helper. Do not add one, infer origin from offsets alone or replace the pointer check with content equality.

D3557-3573 first gets the actual cursor input, calls that SAME origin calculation, performs the same checked captured-start/end translation and verifies unchanged bytes only AFTER provenance is established. Equality verifies the real producer's transport. It never discovers source identity. D3546-3555 retains field-origin availability, checked range proof, actual source_map.slice and Arc construction with the same optional failure convention. D3649-3659 retains initial_delivery and actual registry Arc clone only after successful captured_map.

D3662-3700 retains projected_aliases and actual cursor input guards, checked logical conversion, exact full-input suffix-length and pointer relation, checked opening conversion, actual binary-search key, complete opening and original width checks, actual source_map.original_range identity and header.matches_attributes. It then returns the SAME real header clone. It is not replaced by a range/name/model heuristic. D3602-3621 retains selector_ready, unchanged capture proof, actual selector lookup, whole-span match and exact ordered/result handback.

Scalar acquisition from the actual Reader is pure, but it can occur before a guard that formerly prevented a later pure getter. All checked conversions, predicate order, allocation, map lookup and None/error decisions stay inside the same substantive method in their old order. Do not claim identical instruction counts or measured funding from this extraction. There is no new fallible read, allocation, decoder or attribute work in constructing the borrowed observation.

## Exact eighteen-site replacement equation

Root's finite census is lexical plus direct context inspection for actual paragraph T21486-22351. It is not a global AST or caller census. The exact selected replacements are:

| Reader method calls | Source lines | Replacement |
|---|---|---|
| capture_element, five | 21561, 21588, 21642, 21721, 21944 | Invoke actual frame.capture on frame.cursor with SAME Reader/Start/opening |
| captured_map, six | 21652, 22151, 22156, 22161, 22166, 22171 | Same substantive cursor method with actual ephemeral CursorReadPosition |
| field_input, five | 21728, 21823, 21873, 22046, 22088 | Same substantive cursor method with actual ephemeral CursorReadPosition |
| simple_header, one | 21857 | Same substantive method with actual ephemeral position and existing opening/Start/prefixes |
| simple_selector, one | 21880 | Same substantive method with actual ephemeral position and existing capture/raw |

The sum is 5+6+5+1+1=18. All original branch guards remain: ordinary output gates, source_facts deferral, text-facts gates and post-event map extension. Do not route every capture through nonlinear mapped capture. Simple at T21867, Ruby T21819 and the other original plain captures remain plain first, with their original separate fixed-point field_input/captured_map afterward where requested. Using frame.capture there would widen old proof and is forbidden.

The slice capture method itself retains its old behavior. Its fixed-point fallback D3493 now constructs the same actual CursorReadPosition from its concrete slice Reader and invokes the changed field_input signature. Its nonlinear source4 call stays concrete and unchanged. It does not call generic public mapped capture, reconstruct a Reader or bypass core backing/BOM proof.

## Selector confirmation and raw subtrees

D3579-3600 confirm_standalone_paragraph remains concrete Reader<&[u8]> with its existing signature and body. It is not one of the eighteen generic paragraph sites. Its decoder equality, full suffix geometry and real root opening remain unchanged. No decoder boolean is added to CursorReadPosition. Existing slice callers perform actual confirmation before the paragraph as they do now. The generic grammar later sees the SAME selector_ready state in its borrowed cursor. Prepared plain chunks have no cursor and cannot claim selector readiness from that state.

The generic body must distinguish frame operations from ordinary cursor operations. For methods that do not take Reader, reborrow the SAME actual cursor field directly. No Deref forwarding implementation is added. When an existing raw-subtree parser receives control_facts, pass a short reborrow of frame.cursor at the original callsite and end that borrow before accessing the frame again. That subtree still constructs/uses its own actual Reader<&[u8]> over the captured raw Vec. It constructs its own real observations from that Reader as required by the adapted nongeneric methods. Never apply the outer frame.remaining to a child slice Reader or use the outer position to qualify child bytes.

This preserves actual control/revision/hyperlink/raw-subtree semantics and the same passed cursor, not a cloned cursor/map or new delivery. Imported subtree helper bodies were not granted or followed. The finite census explicitly limits itself to direct reader operands. A later full source caller check must reject any undiscovered direct incompatible Reader call before approval. It does not authorize assuming such a call is harmless because the new chunk request is None.

## Simple factory bridge and ordinary route priority

The existing Simple flat factory T11999-12012 always plain-captures a run first, then optionally uses cursor.field_input. Its mapped input still creates the actual cursor only at its original T11991 point, after the real selector/ordered/nested work. Do not hoist cursor construction or its possible errors before those old branches. Once that genuine cursor exists, the SAME nongeneric position proof permits its field_input call to type-check with the actual Reader<R> and a genuine slice accessor. The plain prepared request carries no observation and obtains no cursor. No nonlinear capture callback replaces its original plain capture.

Changing the Simple input/Reader signature and all byte-window/selector/Empty-root branches is a separate complete grammar input contract. The present bridge removes the concrete slice-cursor obstacle at its known flat capture edge, but does not claim the whole Simple factory was already generalized. Actual prepared producer, bounded input, complete selector adaptation and full-summary/current handback remain separately documented gates. An unsupported implementation cannot make mandatory Simple positives disappear.

## Borrow, error, work and no-observation behavior

The frame stores the original mutable cursor loan for exactly the same grammar call scope as the old cursor operand. It adds two statically known function pointers, no Arc clone, Vec, registry, heap allocation or model field. Copy pointer values before short cursor reborrows. The capture call needs an immutable cursor borrow and mutable Reader borrow over disjoint actual objects. End its remaining-slice observation before capture. After capture returns, create new post-read position observations from the updated SAME Reader at the original sites. Event/Start storage stays live under the old reusable buffer schedule.

Noncapture proof methods retain their old Option conventions and exact map/Arc allocation sites. Capture retains its old outer Result and core error ordering. New frame construction has no failure branch. Old Reader/Writer/parser/admission errors still precede optional new metadata failures within the actual adopted owner boundaries. No correspondence absence becomes healthy zero, completed source or permission to reset a ledger.

For actual None ordinary routes, there is no frame, cursor getter, capture callback, map/proof lookup, source-role activation, clone or new accounting allocation. The existing actual plain parser/capture work still runs. Fixed Option/frame layout, generic code, function-pointer calls and pure getter costs are real and unmeasured. This is not full allocation/stack identity or a funding claim. There is no new byte/attribute/parser scan.

The Q694 core common body remains four operands. Its public widths plain2/mapped4/birth4/checked-source5/accounted-birth6 and genuine slice-only core getter remain unchanged. This lower paragraph frame is not the core CaptureChannels and supplies no checked-source/birth/physical mode. Its mapped function pointer executes the existing ordinary source4 family only. A chunk no-frame call invokes public plain2 once and obtains no source transcript.

## Acceptance and remaining gates

The bridge is concrete at the actual direct sites and preserves one grammar, one core emitter and existing mapped proof. Eventual source must enumerate every changed private proof caller and paragraph initializer across the allowed files, preserve every old test body/assertion and resolve any protected caller without an undeclared adapter. No source-ready claim follows from this contract alone.

The actual two production instantiations remain mandatory and unimplemented: existing real slice grammar/capture R=&[u8], and actual prepared-reference measurement over real producer-owned bounded chunks R=WordXmlInput<'_>. Actual Start and SAME Reader must reach the existing flat Simple or paragraph run capture path. Ordinary chunk admission, a fake Start, coalesced final bytes, equal backing, a test double or an unused monomorphization cannot discharge the second.

Prepared producer/G3/G4, complete Simple/Complex metric completion, real current/summary parity, storage/funding, Native/upper/dependency qualification and all local/source/runtime/formal/final gates remain open. Different contract assessment is required. NORMAL END.


## Q-S961-INT-740, correct tracked F353 contract prose at line1331

Actual prose_check flags the newly mirrored sole-plan line1331 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ741.


## Q-S961-INT-741, correct tracked F353 contract prose at line1357

Actual prose_check flags the newly mirrored sole-plan line1357 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ742.


## Q-S961-INT-742, correct tracked F353 contract prose at line1359

Actual prose_check flags the newly mirrored sole-plan line1359 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ743.


## Q-S961-INT-743, correct tracked F353 contract prose at line1371

Actual prose_check flags the newly mirrored sole-plan line1371 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ744.


## Q-S961-INT-744, bind the real copy core to the explicit joined frame

The prepared-producer author found a second missing exact private callable. Frame-routing CONTRACT113 requires a substantive private joined composition body with the same frame, but supplies no exact declaration. Actual Source141 document.fixed.rs7356-7379 compose_sources_classified accepts only pieces and builds assembly internally. Scalar-lock CONTRACT15-40 and semantic closure CLOSURE-MATRIX168 require explicit stack ownership, so public calls or ambient frame presence cannot supply that missing argument. Root inspected the exact actual core and adopted routing row.

INT adopts the minimal private reconciliation: refactor that existing substantive classified copy core to accept the genuine already-built SourceAssembly and actual borrowed ProducerCallFrame. Existing public ordinary and additive entries own their real root frames, while actual private joined callers pass their existing frame. Preserve source_assembly once in original order before sticky/admission, actual typed errors, all old guards and one prepare/complete/materialization algorithm. Producer facts and completed measurement stay in that private assembly/map channel. No public argument, new forwarding-only facade, ambient frame or second copy. The exact return/signature/caller and both-outcome Pending equations require the normal producer contract and different assessment before source. Register this F353 remediation in S96.1. Source/type/borrow/caller/fullmetric/runtime/funding/provider/G3/G4/formal/final remain open. NextQ745.


## Q-S961-INT-745, preserve standalone and joined pending copy frontiers

Prepared-producer both-outcome analysis found a missing return boundary after Q744. G4 CONTRACT47 and sole-plan820 require standalone metadata Pending to finish old checks/reservation then return Err before materialization. A joined Pending instead needs the real unqualified temporary copy for later old errors. Routing CONTRACT113 preserves that distinction, while scalar-lock CONTRACT18-25 supplies frame identity and Pending only. The proposed shared Source-returning classified core cannot choose those distinct copy outcomes from frame presence or serial without an undeclared mode. Root adopts this cited gap without inventing such a flag.

INT selects the minimal substantive preparation and owned pre-copy handback. The common preparation performs old checks/reservation once and returns before copy. Actual standalone and joined callers make their existing G3 continuation choice at that genuine boundary, followed by one shared substantive actual copy completion where required. No check replay, purpose flag, callback, ambient owner, second buffer or public argument. Explicitly amend Q744 prospective private return/callable in the normal contract, with exact old-only versus qualifying G4 transaction, error/partial-effect and allocation ordering. Different assessment and Root adoption precede source. Register this F353 remediation in S96.1. Full producer/borrow/caller/metric/runtime/G3/G4/funding/provider/formal/final gates remain open. NextQ746.


## Q-S961-INT-747, name the shared Simple selector and byte append APIs

Independent Simple contract pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q694-simple-input-adaptation-contract-pass-1.md SHA256d79844b72ecd49f48169f158fdd928bf432b905f140802a95c290c33118217c0. D1 cites PROPOSAL19/39/91: new byte append and shared selector have duties/operands but no exact names, receivers, output or return/error handoffs. Root fully read the report.

INT adopts the recommendation to select exact substantive method/function signatures and ordinary/prepared equations. Keep the ordinary selector signature/coercion, same Reader/config/count/error projection and one shared loop. Preserve old source-copy allocation placement and no new recoverable ordinary append failure. An exact bounded normal correction, independent affected assessment and Root adoption precede source. No new source or protected body change. Register this F353 remediation in S96.1. Full Complex/producer/source/runtime/funding/provider/formal/final remain open. NextQ748.


F353 complete Simple input adaptation and Q-S961-INT-747 callable correction adopted after normal10/29 direct pins and correction5/5 pins authenticate, full19-call equation reproduced, and different affected pass2 at0 defects,0 smells,0 nitpicks. The original pass1 D1 remains historical. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q747-SIMPLE-ROOT-ADOPTION-20261123.json. One concrete input grammar, protected ordinary selector/coercion/EOF/error and late source-copy order, exact append_to and shared selector signatures govern. Current stays provisional until full factory/whole-window completion. Full Complex/producer/source/caller/type/borrow/runtime/funding/provider/G3/G4/formal/final remain open. No F353 whole-plan approval, source lease or formal status change. NextQ748.


### Adopted Simple input adaptation with Q747 exact callable correction

# F353 Q694 complete Simple input adaptation contract

NORMAL DESIGN END at seal. This is a concrete private adaptation against Root's qualified private Source141 lower snapshot. It is not source implementation or current canonical behavior. Root owns shared records, identifiers, source authorization and Rust/artifacts. The prior prepared-reader and cursor-bridge packets remain sealed.

## One substantive factory and unchanged outer widths

Keep parse_simple_field(raw: &[u8], scope, mapped) at width3 and parse_simple_field_with_summary(raw: &[u8], scope, prepared_header, prepared_selector, mapped) at width5. The latter still calls the real body, then performs its actual mapped.register(field) only after successful Some, at T11797-11799. It retains real registration work and is not replaced by a forwarding facade.

Change the SAME substantive parse_simple_field_body input from &[u8] to concrete WordXmlInput. Add only an optional actual metric-output borrow as its sixth operand. Existing with_summary constructs Contiguous(raw) at its one ordinary body call and passes no metric output. The actual prepared measurement entry passes the genuine bounded Pieces input, real initial scope, no prepared header/selector, no mapped input and its fresh local metric observation. There is no new grammar generic, reader trait, reader enum or duplicate Simple parser.

The body constructs one Reader<WordXmlInput> from an unchanged Copy of its actual input, keeps trim_text(false), reads the actual root Start/Empty and preserves the original root qualification and header behavior. Metadata and the existing selector each receive their own actual cursor copy where their preexisting passes require it. These are real existing passes, not a new input scan hidden as an adapter. The same body Reader that reads a run Start calls plain capture on THAT Reader and Start, then parses its actual emitted run Vec.

WordXmlInput::Contiguous is the actual existing slice, not a copied buffer. Reader<WordXmlInput> over it must qualify against old slice fixtures. Existing captured-run parsers still use their real emitted Vec as Reader<&[u8]>. Thus eventual core capture has actual production slice and actual WordXmlInput consumers. Only a genuine prepared producer reaching the body with bounded pieces satisfies the second prepared instantiation. Type existence, ordinary chunk admission and toy calls do not.

## Bounded input operations and real copies

Use the adopted checked WordXmlInput window representation, with len/chunks respecting the same bound. The private body accepts only Contiguous ordinary input or an actual checked bounded Pieces Field window. It does not accept an unvalidated arbitrary concatenation and invent a size. Ordinary Contiguous length is its actual slice length. A bounded Pieces length is its checked actual remaining byte bound. No new allocating chunks() call is used merely to obtain that scalar.

Add one substantive append operation on the existing concrete WordXmlInput for real byte copying into an existing destination Vec. Contiguous extends from the same slice. Pieces iterates its actual clipped descriptors through the exact remaining bound and extends from those borrowed bytes. It does no XML/attribute decode, new reader or preliminary Vec. The operation serves two actual duties: the existing successful Field-source constructor and the existing synthetic ordered-result paragraph buffer. It is not a wrapper that forwards to another producer.

Do not coalesce a whole Field before parsing. In each actual successful Field::parsed argument at T11765, T11903, T11978 and T12065, replace the old raw.to_vec expression with the actual source Vec copy from the same input at THAT late evaluation stage. Preserve earlier header/selector/subtree/admission/instruction-materialization order. Prefix ownership conversion and cache retention stay at their old stages. Infallible existing source Vec allocation/allocator-abort limits are disclosed, not converted into new recoverable errors or free storage.

Ordered results also retain their real normalized_xml copy from the actual result window at T11908. That is another genuine old semantic copy, not an ignored new intermediate. The actual semantic paragraph and source copies can each approach the Field size. Their Reader, Writer, copy, model and drop costs remain real and unmeasured.

## Header, Empty and late None

SimpleFieldHeader::read at T11685-11714 stays the same substantive header parser. A started root uses empty=false and preserves a syntactically present empty name until the original late checks. An Empty root uses empty=true and retains its original early syntax/name rejection. Prepared header reuse remains only the existing actual ordinary caller's handback. The new metric entry supplies None, so it cannot invent a header from an earlier Field/model.

parse_empty_simple_field keeps its existing four operands plus an optional fifth metric observation. Its raw operand becomes WordXmlInput. Its two existing ordinary production calls adapt the actual input to Contiguous or pass the body input, and pass no observation. No protected direct caller was found in Root's finite two-file census. The helper still reads header, returns early None on absent syntax, reads actual metadata, admits the empty cache, materializes instruction, performs the late source copy and constructs the real Field in the same order.

A metric Empty success observes the actual qualified Empty event in the body, with its actual before/after positions. It has no invented End. Only exact selected-window coverage, actual admission candidate and complete successful Empty factory can become Measured. Merely reading an Empty name does not grant a source role or credit.

Started ordinary paths preserve late syntax.name.is_empty checks at T11873, T11947 and T12035. Do not move them before the genuine ordered paragraph, nested paragraph or flat run pass. Their earlier namespace/read/admission errors must still occur. Metric observation is a real optional output, not an early bypass flag.

## Selector sharing with protected coercion intact

Keep the existing simple_result_ownership(raw: &[u8], prefixes, initial_start) signature and return exactly. This preserves the old byte-array-to-slice coercion and all protected call expressions. It still owns actual Reader construction, trim configuration and SelectorFailure-to-OxmlError conversion. It is not an added forwarding-only facade.

Factor the SAME substantive selector event loop into a private concrete reader operation with four operands: &mut Reader<WordXmlInput>, prefixes, initial_start and an optional completion observation borrow. The old selector constructs Reader<WordXmlInput::Contiguous(raw)> and passes no completion output. The prepared factory constructs the selector Reader over the actual bounded input and passes its actual output. Both execute the one shared loop, original action classifier, context stack and namespace/error schedule. No extra XML/semantic scan is introduced. The diagnostic selector count increments once per actual loop call as before.

Retain every actual Root, LeadingData, Traverse, Consume, Empty and End branch at T12751-12853. read_to_end_into remains at its original reached cases. A positive ordered decision cannot suppress a later namespace error. Started unknown owners remain consumed rather than recursively inspected. The original before position, contexts.pop/empty stopping point, buffer.clear, EOF and final map_err stay in their order.

The protected EOF result is deliberately reversed after leading data: raw.len()..opening. The existing ordinary selector still returns that exact tuple, including T32580-32581. Do not replace it with a checked window Err, clamp it, change start/end or modify that test. Ordinary Contiguous subslicing in the factory retains its old direct slice operation and error/panic boundary. This contract does not infer a public accepted fixture from the selector-only observation.

Only the metric request additionally records the actual first root action position and actual End completion after the old context stack empties. Store actual u64 positions until the metric's final checked conversion. EOF does not set completion. Do not allocate/record completion or acquire a new after-position on an ordinary no-output selector call. The output is captured at the SAME paid events, with no reader replay. The actual qualified body-root position and selector-root position must agree before final metric success.

A metric request whose actual selector returns an invalid/reversed result or lacks completed whole-window evidence is Unqualified, with no entitlement. It preserves any earlier real selector Err and does not clear Pending. It does not turn the ordinary selector or ordinary factory into a new Err branch. The actual old owner operation must still complete its own old semantics before outward pending handling. Complete mandatory ordinary Simple positives remain in the denominator.

## Conservative byte probe across pieces

The ordinary Contiguous possible_nested expression keeps its actual fldChar and fldSimple byte-window probes plus source_has_note_reference_name. The old note helper retains its signature and all three literal name patterns from T26916-26925. It is a conservative byte predicate, not a semantic owner proof.

For Pieces, implement that SAME disjunction over the actual result window with a fixed rolling suffix of at most16 bytes, because footnoteReference is17 bytes and the other selected patterns are no longer. Test the exact five existing patterns, including fldChar and fldSimple, across every actual chunk boundary. Match comments/opaque occurrences exactly as the old conservative byte probe does. Decode nothing and do not qualify namespaces or owners from a hit. Preserve boolean short-circuit semantics where practical and count all real byte/pattern work. No decoded String, XML Reader, attribute iterator, heap buffer or coalesced result is introduced.

The new byte traversal runs only on actual Pieces in this branch. Ordinary slice callers retain their existing pure probes and no new suffix state or collection allocation. The shared literal pattern definitions may be factored in the same source file without another module/API. A miss must be identical to the complete contiguous byte disjunction, never a per-chunk-only search that drops split names.

## Ordered and possible-nested branches

Preserve their actual sequence. Select result bounds, run actual admit_paragraph_result_field_input, derive actual mapped result_input only where genuinely supplied, construct the real ordered paragraph, compute actual cache, preserve late name None, read metadata and perform full initial admission before instruction/source/model/cache construction. The possible-nested branch still produces its one canonical paragraph before any flat run pass. No separate new paragraph parse is added after an unneeded flat pass.

Change parse_ordered_field_result's raw operand to WordXmlInput at the same width3. Its three production caller sites are T6927, T11867 and T11946. The existing normalization caller supplies Contiguous(&xml). The Simple body supplies its actual checked result window. No protected direct caller was found in the finite census. Keep its actual prefix selection/MissingElement error, opening shell, prefix_bytes, closing shell and mapped.with_shell operation. Append actual result chunks directly into THAT synthetic paragraph Vec at T12872. Do not first create a second result Vec. Its real slice Reader and paragraph parser remain at the original stage.

Change document::admit_paragraph_result_field_input's xml operand to WordXmlInput at the same width5. Use the actual checked domain length. Preserve D9301's reversed/out-of-domain/before-opening guard and its actual fallback admit_word_field_input on the SAME input. The fallback does not become a new refusal or new grant. For valid bounds retain WordSourceReader::SimpleParagraph and its exact opening/result coordinates.

Change admit_actual_field_reader's xml operand to WordXmlInput at width4. Preserve real inherited declarations, one existing plan_capture_with_context call on the SAME input, capture.admit(actual_length, pool), actual Arc constructors, existing classified admission on the SAME input and exact record_word_source_failure. Existing planner/classified entries already accept WordXmlInput in the supplied definitions. No downstream algorithm is altered or assumed beyond those visible call types.

Its other actual caller is admit_revision_field_input at D9278-9289. Keep that helper's width4, require_author, source role and existing admission/error order. Only its actual D9285 argument becomes Contiguous(xml). Root's finite two-file inventory gives exactly two actual-reader callers and no protected tests. No revision parser or wrapper is introduced. Resource recording remains only for actual WordSourceFailure::Resource, as D9355-9365 specifies.

## Flat branch and actual mapped proof

The body Reader is concrete Reader<WordXmlInput> on both ordinary and prepared paths. At the original T11991 point only, an ordinary mapped input obtains its cursor from the actual Contiguous slice. Do not hoist this construction before the ordered/nested decisions. The one ordinary body caller always constructs Contiguous. The prepared measure caller passes mapped=None. A caller pairing mapped input with Pieces is forbidden by this private callable contract and must be rejected during source assessment, not silently interpreted as a new mapped input.

At T12003, plain capture runs on the SAME Reader and real Start. Then use the adopted nongeneric cursor position proof with the actual Contiguous suffix of reader.get_ref, actual logical position and actual captured raw. Never project a Pieces chunk as if it were the whole remaining slice. The new metric Pieces path has no cursor, projection getter, field registry or fabricated WordFieldInput. The captured child is still parsed by the actual existing slice-based parse_run_raw_with_input. Cached text, segment properties, result_runs pushes, unknown-child read_to_end, End/EOF and late name check stay at their original stages.

This is not the nonlinear mapped-capture method. Replacing the old plain-first/field_input sequence with cursor.capture_element would widen old provenance and is forbidden. The separate generic paragraph frame contract remains as adopted, with no extra callback framework here.

## Exact provisional current channel

Keep ParsedFieldSummary's two existing fields affine and maxima unchanged. Keep both existing ParsedFieldCache variants Runs and Ordered with their exact existing fields. Keep admit_initial_field_capture's old eight arguments and Result<ParsedFieldSummary> return unchanged. Therefore the protected call at T41331 and its literal Runs construction/coercion require no adapter.

Add two metric-only cache variants. MetricRuns carries the SAME runs and summaries operands plus a reference to the actual caller-owned Cell<Option<usize>>. MetricOrdered carries the SAME paragraph and source_bytes operands plus that same actual output reference. They are real observed cache requests with a concrete output, not boolean mode flags or model quota. No heap, trait, generic or wrapper is added by these variants.

Inside the SAME substantive admission body, normalize only those two new variants to the corresponding old cache operand and retain their output reference locally. Ordinary Runs/Ordered have no output. Perform the existing scope check, current calculation, local source work, nested argument/switch child additions, actual cache summary/extra-summary checks, drawing maxima, ordered paragraph maxima/children, Simple owner cost and final checked affine sum in the exact original order.

Only AFTER T5218 succeeds set the fresh local output to the actual current value computed at T5085-5091, then return the SAME result summary. The successful local calculation already proves current is Some. Do not reverse affine arithmetic, use raw length as current, use OriginalFacts.current, read a model for equality or publish before any old child/maxima failure. The final summary returned is the actual fully completed result, including maxima and child terms.

The Simple body selects a metric cache variant only when it receives its actual metric observation. Every ordinary call retains its old Runs/Ordered construction and no current output. New metric branch cache operands are the exact locally parsed empty/runs/ordered values at the existing admission sites, not another model snapshot. The cell is initialized None for this one actual Field measurement and is not shared across nested Fields or reused as a quota. Existing nested semantic admission remains ordinary unless it has its own actual independent request, which this contract does not add.

## Concrete local observation storage

The actual sixth body operand is Option<&SimpleMetricObservation>. Its concrete private stack storage is three Cells: current: Cell<Option<usize>>, root: Cell<Option<SimpleRootObservation>> and selector: Cell<Option<(u64, u64)>>. SimpleRootObservation is a Copy scalar record with start: u64, opening_end: u64 and empty: bool. The boolean records the actual observed Event kind, not a parser purpose/configuration flag. Initialize all three Cells to None at the one actual measure call. Do not put this storage in a model, registry or Source.

Only after actual Word-root qualification does the body record its actual before-read start and after-read opening_end, with the actual Start/Empty discriminator. The shared selector loop records its own first actual Root-action start and final End position only into a supplied selector output. These are genuine existing events, not a new scan. The cache variant receives only &observation.current. It cannot mark root or selector complete or publish Measured.

Final completion checks checked-convert the actual observed positions after the old factory succeeds. For Empty require root.start=0 and root.opening_end=actual window length. For started Simple require root.start=selector.start=0, root.opening_end<=selector.end and selector.end=actual window length. Require an actual selector End observation. EOF leaves selector None. Every complete current/summary value still comes from the actual admission and returned factory, not from these position scalars. Extra prefix/trailing bytes do not become completed ownership by a numeric envelope.

An arithmetic/conversion failure follows the actual adopted F353 metadata Pending policy after old owner success. It cannot replace an earlier old Err, reset another failure or become a successful zero. Ordinary observation=None requests create none of these Cells and perform no new completion recording. New metric scalar storage/work remains real optional metadata cost, not measured funding.

## Candidate versus final Measured

The cell is provisional even after complete initial admission. A later body constructor/cache/cfg assertion/Result failure cannot yield Measured. The metric entry first requires successful complete factory return Some(field, summary). It then requires actual qualified Simple form, observed root/selector completion of the SAME entire selected window and checked actual raw length. Empty uses its real Empty event extent. Started roots require the same paid selector's real completion. Any actual body/parser/admission Err wins before optional metric handling.

Final DerivedFieldMeasure owns actual form Simple, exact raw length, actual same-admission current and actual returned completed summary. It contains no source buffer, model, key, grant or old-facts substitute. Only that final value may move into the actual producer's DerivedFieldImage/map row after the separately proved same-window binding. A cell value, root count, name, equal model, old current or initial admission success cannot fill that row.

This closes the Simple final handback contract, not Complex completion. Actual Complex grouping, current-owner/transfer/splitter/root checks remain their separate Root-owned contract before final Measured. The same helper's metric cache mechanism can supply only a provisional current there. It cannot by itself approve Complex measurement.

## Protected callers and proof limits

Root's finite Source141 text/document census has19 actual calls: body1, Empty2, selector7, ordered-result3 and initial-admission6. Source141 document contains no occurrences of those five private symbols. This is lexical/direct-context evidence, not global AST proof. Three actual protected test bodies were supplied. Keep them byte-exact: selector_groundwork_simple_bounds_and_full_scan, selector_groundwork_matching_end_precedes_inner_namespace_error and instruction_syntax_keeps_nested_occurrences_and_populated_caches.

All five protected selector call expressions retain the &[u8] signature and implicit byte-array coercion. The protected admission call retains old8arg/return/cache layout. Existing wrapper widths3/5 and register-after-body remain. Production adaptations are enumerated in CALLER-EQUATION.json. A different actual source caller or protected conflict stops source approval before editing. No blanket test adapter is granted.

All changes here are normal contracts. Actual implementation must preserve old diagnostic counts, byte/error behavior and protected functions, then compile and execute meaningful fixed and genuine behavioral controls. No compiler, parser, formatter, test, runtime or source image is supplied now. Real prepared producer ownership, shared-core union, full Complex metric closure, funding/provider/dependencies/Native/full-story/formal/final gates remain open. NORMAL END.


# Q747 exact Simple selector and append handbacks

NORMAL bounded correction to the sealed Simple adaptation contract. This closes pass1 D1's two missing callable declarations. It changes no source and preserves the original10 members and ended report. The completed Simple contract is the original normal10 plus this correction, subject to independent affected assessment and Root adoption.

## Exact byte append

Select this substantive method on the EXISTING concrete input representation:

```rust
impl<'input> WordXmlInput<'input> {
    pub(crate) fn append_to(self, destination: &mut Vec<u8>);
}
```

Its return is unit. WordXmlInput already copies only borrowed cursor/descriptor values, so consuming self consumes that local cursor value and does not move its source/replacement owners. The input lifetime remains the existing descriptor lifetime, and no reference escapes in the destination. The method copies bytes from the same actual clipped remaining domain into the actual destination.

The method implements the actual byte traversal directly. Contiguous extends from the actual slice. Pieces traverses its actual descriptors/index/offset within the already checked remaining bound, appending each real clipped slice. It creates no descriptor Vec, source object, Reader, callback or preliminary byte buffer. It must not call allocating chunks() to obtain these slices. A valid checked input provides the geometry. There is no new XML decode, fallible range validation or recoverable Result in this copy operation. Existing Vec allocation/allocator-abort limits remain real, with no universal allocation atomicity claim.

For the existing synthetic ordered-result paragraph, preserve prefix selection and its old MissingElement error, construct the opening Vec, retain prefix_bytes and construct the old closing string in their actual order. At the exact old extend_from_slice(raw) point call input.append_to(&mut xml), then append the old closing bytes and continue its genuine slice Reader and mapped shell path. The destination is that actual already-existing semantic paragraph Vec. No second result Vec is created first.

For successful Field source and ordered normalized_xml copies, retain the literal raw.to_vec() on the ordinary Contiguous route at its original evaluation point. For a genuine prepared Pieces route, create Vec::with_capacity(input.len()) at that SAME late copy point and call input.append_to(&mut source). Its checked bounded length is already available, and this introduces no new recoverable error. Prefix ownership remains after the source copy. Do not hoist either allocation before actual header/selector/subtree/admission/instruction-materialization/late None checks. Each existing legitimate normalized/source destination stays a distinct actual old semantic copy. The method therefore has two real duties, prepared successful source copying and synthetic result append, while ordinary direct source copying retains its original operation.

## Exact shared selector

Select this substantive private function in the existing text module:

```rust
fn simple_result_ownership_in(
    reader: &mut Reader<crate::document::WordXmlInput<'_>>,
    prefixes: &[String],
    initial_start: usize,
    completion: Option<&std::cell::Cell<Option<(u64, u64)>>>,
) -> std::result::Result<(bool, std::ops::Range<usize>), SelectorFailure>;
```

The four operands are the real already-constructed selector Reader, actual initial prefixes, existing initial result start and optional actual caller-owned selector Cell. The return is the old ordered/result tuple. SelectorFailure is the existing private error, not a new metadata error type. No reader or input reference is stored in that Cell. Only the actual u64 root-start and completed-End observations from this loop can populate it.

Move the SAME substantive existing selector event/action/context loop into this function. It owns the same diagnostic SIMPLE_SELECTOR_SCANS increment once per real loop invocation. Preserve actual before positions, context pushes/pops, read_to_end_into cases, namespace/helper visit order, clear, matching End and EOF. Old usize tuple arithmetic and the protected reversed EOF tuple remain literal. Optional completion records only at genuine Root action plus the same final End after contexts empties. It performs no new after-position query or recording when completion is None. No second parser or semantic loop is introduced.

The existing ordinary simple_result_ownership(raw: &[u8], prefixes, initial_start) -> Result<(bool, Range<usize>)> keeps its signature, byte-array coercion and old error projection. It constructs its real selector Reader from WordXmlInput::Contiguous(raw), applies trim_text(false), calls simple_result_ownership_in with None and maps SelectorFailure through the SAME OxmlError::from at that ordinary boundary. This existing operation still owns Reader/configuration/error work and is not a new forwarding facade.

The metric Simple body constructs its actual separate selector Reader from a Copy of its genuine checked bounded input, applies the SAME trim configuration, and calls simple_result_ownership_in with Some(&observation.selector). It applies the SAME SelectorFailure-to-OxmlError conversion before normal body Result propagation. This is the preexisting selector pass over that same Field, separate from the real body Reader that later reads and captures run Starts. It does not reuse, reset or repack the body Reader. No selector failure becomes Unqualified or a successful provisional value.

Only actual metric completion, after complete old body success, checked-converts recorded u64 positions and follows its selected metadata-frame failure policy. The shared selector itself introduces no new metadata Pending and has no authority to publish Measured. Existing provisional current and final actual form/raw-length/current/Summary rules remain unchanged.

## Caller and protection equations

The ordinary selector's two production and five protected expressions keep the same old entry signature and coercion. The new metric caller uses only the named shared loop with a genuine output borrow. The original19-call census, three full protected-body hashes and old eight-argument admission/cache shapes remain unchanged. No protected test adapter or broad caller replacement follows.

The byte append is substantive copying, and the shared selector is substantive semantic event processing. No new trait, generic type parameter, public API, input role, root, source certificate or quota is selected. All actual passes/copies/growth/drop and optional observation costs remain real under the same existing F353 work rules. This correction supplies no measured funding or runtime result.

Future source proof must enumerate both actual append duties and both selector callers, preserve ordinary copy/prefix/allocation order, keep one loop and actual diagnostic/error/EOF behavior, and show no new ordinary recoverable append error. Actual type/borrow/compiler/runtime, meaningful fixed tests and real prepared producer/full Complex/shared-core/G3/G4/provider/funding/formal/final remain open. Different affected assessment and Root adoption precede source. NORMAL END.


## Q-S961-INT-748, provide the real Source-operation owner at copy completion

Independent prepared-producer pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q694-prepared-producer-contract-pass-1.md SHA2569ecdda60e07c948e037c4a75d7e9243f6113886572219fe356c832c767583e0c. D1 cites CALLABLES15/19: completion takes only WordOperationWork but constructs ScopedWordSource, whose actual Source141 materializer clones ScopedWordOperation.identity. Assembly and frame registry/serial do not supply that actual identity. Root fully read the report.

INT adopts the minimal actual-owner channel: consuming PreparedComposedSource completion receives the actual same ScopedWordOperation instead of only its work field, at the same private operand count. Use that owner for its real work transaction and existing Source identity at the actual original construction frontier. No new identity/token/ambient lookup, public argument or second copy. Specify exact owner/caller/lifetime and clone/drop timing for qualifying preparation and OldAlreadyReserved, preserving standalone Pending before materialization and old-only Source-field order. Keep the explicit G4 capacity/generation proof gates. A bounded normal amendment and independent affected assessment precede adoption or source. Register this F353 remediation in S96.1. Source/type/borrow/caller/metric/runtime/funding/provider/G3/G4/formal/final remain open. NextQ749.


F353 producer Q-S961-INT-739, Q-S961-INT-744, Q-S961-INT-745 and Q-S961-INT-748 bounded contracts adopted after normal11/13 direct pins plus correction9/5 pins, governing section snapshots and full edit/inverse/diffs authenticate, different affected pass2 at0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q739-Q744-Q745-Q748-PRODUCER-ROOT-ADOPTION-20261123.json. Same-row final measured handback, explicit assembly/frame, real reservation-state pre-copy handback and actual Source-operation completion owner govern. Arc-backed capacity/generation/locking stability, same-owner pairing and complete caller/source feasibility remain REQUIRED UNPROVED stop gates. No post-choice new metadata or dropped mandatory positives. Full Complex/source/runtime/funding/provider/G3/G4/formal/final remain open. No F353 plan approval, source lease or formal status change. NextQ749.


### Adopted prepared producer with Q748 actual operation owner

# Genuine prepared producer and ownership contract

## Actual spine and prospective producer

Source141 D5829-5836 defines SourceAssembly with borrowed chunks, two maps, coverage, events and checked length. D7404-7509 derives them from actual checked source ranges and actual generated slices. D7356-7379 preserves assembly, sticky refusal, admission, coverage, classified copy reservation and materialization order. D7510-7531 allocates one actual output Vec and moves the real fields. These are existing mechanisms, not evidence that the selected new provider exists.

The consuming reference rewrite owns the actual input ScopedWordSource for the entire operation. The actual shared semantic reference recipe builds replacement Vec locals. Other edit operands remain immutable caller borrows. Borrowed pieces point into those separate owners and feed the existing source_assembly once. No struct stores references into itself. The owners remain live and immutable through assembly, measurement, prepare and completion. A completed output is never split to manufacture a prepared input. No preliminary coalesced derived Vec is built.

Only the adopted complete-image producer can issue a candidate row. The row binds the actual operation, collector, current Field owner, genuine producer kind and exact complete image atoms. Coverage envelopes, names, equal bytes, pointer coincidence and numeric windows cannot issue it. Generated edits outside the shared reference recipe invalidate new qualification while preserving actual demand and old semantic behavior. A shared or opaque image is not relabelled exclusive.

## Actual selected measurement

For each genuine candidate, form a checked bounded WordXmlInput window over the actual assembly chunks, using the actual complete Field range. Pass its real inherited initial scope and the same explicit ProducerCallFrame to measure_reference_derived_field. No cursor, mapped facts or observation frame is requested from Pieces. The same substantive parser must read the real qualified root, capture, construct/cache and finish the full selected window. Simple and isolated Complex remain mandatory positives. The real Simple and Complex completion implementations are separate pending source gates.

The exact call is measure_reference_derived_field(input: WordXmlInput<'_>, initial_scope: &[String], frame: &ProducerCallFrame) -> Result<DerivedFieldDisposition>. Only final Measured contains actual form, entire raw length, same-admission current and completed returned Summary. A provisional current Cell is never eligible. Original facts.current cannot replace changed derived current. NotTyped and genuinely Unqualified supply no new G. An actual metadata failure remains Pending, with Size dominance, rather than becoming Unqualified. Actual parser Result errors retain their old causal location.

## Q739 row handback

Amend private DerivedFieldImage by adding measurement: Option<DerivedFieldMeasure>. The Some value is installed only after successful complete measurement of that exact live row and window in this frame. This is transient metadata in the same real assembly map row, not a public certificate or an ambient queue. Existing four-input prepare reads that row. Do not add an input argument or infer a new Original, publication, model-input or source grant.

The immutable original facts and exclusive original image remain separate from this derived measurement. Entitlement identity and actual demand identity remain separate. An unqualified changed image can consume actual old B with G zero. The measurement itself earns zero. Only a genuinely fresh completed qualifying buffer can earn its original G4 delta once.


# Pre-copy transaction and error ordering

## Genuine reservation states

OldAlreadyReserved means actual original classified reservation has committed once. It contains the real assembly/admission fields needed by original materialization, with G and C zero and no byte allocation yet. It does not mean Pending. The clear unqualified or base-only path can have the same genuine reservation outcome.

QualifiedPrepared means actual qualifying staging has reserved the one real destination Vec and staged touched deltas, real field/constructor/map/event/publication ownership and checked capacities. It has not committed new credit or copied bytes. It contains the actual same-row measure and actual owner/frame proofs. These are real reservation outcomes, not caller modes.

At common preparation, preserve old ordering and old incompatible representability errors. New metadata staging failure is merged into the actual frame with Size dominance. It must select exactly one old-only reservation with G and C zero, preserving reached old errors/spend. It cannot replay admission or a committed reservation. If the source cannot stage this branch without replay, that is a stop gate.

## Counter equations

Retain the adopted per-key equations: final allowance L + U + sum(C), final emitted E + D, and each residual B + G - C. Unknown/base spend is first, exact same-owner work follows. Constructor allowance changes only by U. No original semantic current input is renewed. Pending old-only paths have G = C = 0. Preparation, cloning, request, replay, dropping or no-copy paths earn zero.

Qualifying completion consumes one owned packet. Check actual chunk sum and old bounds. Revalidate genuine live operation/current/collector/frame and demand ownership using the adopted registry-release-before-normalization-lock order. Recheck actual sticky owner state, balances, active part and actual generation under its real owner. Commit one staged delta and fill the already reserved destination directly. No new getter, allocation, callback, parse, Result or metadata failure is permitted between that commit and return.

OldAlreadyReserved completion performs the old single semantic Vec allocation and original direct fill only when the real caller continues. It does not reserve again or issue credit. Preserve original Source-field allocation order and infallible allocation limits on this old-only path. A standalone Pending path does not perform that allocation or construct an unused publication Arc. Qualified final Source fields must instead be genuinely prepared before caller choice, as required by adopted G4 staging.

## Explicit Q745 amendment to older G4 CONTRACT37

The older prospective completion clause permits staging changed totals or new metadata capacity during completion revalidation. For this selected pre-copy handback it is narrowed: all newly fallible metadata and required new capacities must be staged before caller choice. Completion may revalidate real owners/balances and refuse through the selected old classified Result, but may not newly record metadata Pending after a standalone caller has selected copy.

This is a REQUIRED source proof, not established isolation. A mutable outer operation does not prove Arc-backed normalized state, retained outputs or other live owner state immutable. Actual capacity and generation stability must be established under the genuine owner and locking protocol. If completion actually needs changed totals, new capacity or another fallible metadata action after the handback, stop for exact ownership/handback/locking closure. Do not silently suppress it, turn it into an old error or drop mandatory positive cases.

## Both-outcome precedence

Actual old source/range/admission/representability errors stay in place and win. Only actual producer-classified normalized-work refusal uses the selected inner Result, with typed SourceCopyFailure classification. Actual source and selected metadata failures retain the outer Result. No string matching or later sticky-state inference. Joined owners run their full old algorithm and preserve earlier or later old failure before metadata. New Pending is neither refunded nor promoted to old model/input work. Native nested-result propagation remains a separate unclosed integration gate.


# Measurement custody, clipping and fresh buffers

A same-frame by-value move of the actual assembly preserves its completed measurement only while every real owner, window, generation and immutable borrow remains valid. No replayable token or public measurement constructor exists. Preparing consumes the actual owned assembly handback, then completion consumes the reservation. No packet Clone is selected.

Map clone, slice, append and clipping may preserve immutable original facts, producer geometry, actual demand and existing failure transport. They must not copy the transient ready measurement into another eligible row. Clear measurement in copied/transported rows. A newly complete candidate must be genuinely reconstructed and remeasured in its actual source, operation and frame. Partial clipping has no complete image and cannot give new G. Metadata failure during real transport remains Pending rather than a healthy absent certificate. A by-value exact move is distinct from cloning. Same-map equality is never authority.

The actual prepare reads original owned assembly rows, not a measurement-clearing temporary slice. It stages the needed numeric transaction and exact owner proofs. Clear consumed transient measurement before a Source can leave the local frame. The normal immutable facts/image forwarding contract remains, but a subsequent actual producer must reconstruct its own complete image and actual derived measure. No old-frame readiness leaks through a public Source. This clearing and row traversal require actual source cost/borrow proofs and cannot add a new fallible cleanup after Pending.

Each genuinely fresh successfully completed qualifying destination may qualify under original G4, including a real intermediate later pruned. Reuse of a request, image packet or reservation does not earn. Copying unchanged bytes is not by itself a fresh producer or original-image proof. No-copy and zero insertion earn zero. A real fresh later completion must consume its own genuine reservation and current live owner proof.

Owners are separate actual source, replacement Vecs, caller edit operands and stack frame. Their immutable borrows dominate the chunk input, parser and prepare. The pre-copy packet borrows those owners and frame only locally. Public owned outputs store neither the frame nor WordXmlInput nor borrowed chunks. Drop paths release local metadata without materializing bytes or issuing credit.


# Explicit prospective amendments

## Q739

Before: complete-image CONTRACT55-61 private DerivedFieldImage has facts, raw_len, atoms and producer. G4 prepare obtains eligibility through map/facts without a specified completed derived-measure handback.

After: add transient measurement: Option<DerivedFieldMeasure> to that same genuine row. Install only actual final same-window Measured. Preserve original facts, exact producer binding, clipping/failure policy and public/core widths. The custody rules in CUSTODY close its selected normal semantics. No historical sealed document is edited.

## Q744 then Q745

Before actual Source141 D7356: compose_sources_classified accepts pieces, internally builds assembly and returns Source. Routing CONTRACT113 requires actual joins to use the same frame but lacks a declaration.

Q744 prospective intermediate: accept actual already-built SourceAssembly and explicit borrowed frame, returning Source.

Q745 replacement: the same substantive body accepts that assembly/frame and returns owned PreparedComposedSource before copy. Actual callers choose their existing G3 continuation, then one consuming substantive completion materializes if required. No caller mode, forwarding wrapper or duplicate algorithm. CALLABLES gives the exact proposed declaration. The earlier Source-return proposal is superseded only at this private boundary.

## Completion revalidation narrowing

Before: G4 CONTRACT37 allows staging changed totals or metadata capacity during completion before commit.

After for this boundary: newly fallible metadata/capacity is staged before handback and caller choice. Actual owner/generation/capacity stability remains required source proof. Completion revalidation cannot newly create Pending. Any actual need to restage after choice is an explicit stop. TRANSACTION states the unchanged old Result and no-credit/no-replay constraints. This is a bounded prospective amendment, not a claim that all Arc-backed state is isolated.


# Real work and source-order obligations

SourceAssembly retains a Vec of borrowed actual chunks, coverage, two real maps and actual events. Constructing it traverses actual pieces and clones/slices/extends selected map data. The producer builds replacement Vec locals through the real semantic recipe. Complete-image atoms, ready-measure metadata and touched transaction entries add real storage and traversal. None is described as free, funded or constant total work.

Measurement traverses each exact selected Field window through the real parser and may construct its genuine late Field source. That late parser-owned source is not the prohibited preliminary whole-derived coalescing. The final publication copy traverses all actual chunks once into one actual destination Vec. This packet claims no measured scan count, RSS result, timing or allocator capacity. Existing old map/Arc infallible-allocation limits remain disclosed rather than relabelled fallible.

Preserve actual old assembly, sticky refusal, admission, coverage and original incurable arithmetic locations. New candidate measurement and eligibility staging cannot make a metadata failure outrank an old failure that must win. Actual normalized reservation still occurs once with its selected genuine staged G4 data or old-only outcome. Exact placement of the new measurement relative to each actual old failure and per-caller later continuation is a required source-order proof, including the actual parser Result from the selected measure. This packet does not infer that reordering is safe from numeric equality or frame identity. Any incompatible placement is a stop requiring an exact contract closure.

Metadata touched-key, contribution, atom and measurement storage is bounded by actual current candidates/events/keys under adopted bounds, never operation history or whole-map rollback. New capacities use the adopted checked reserve policy against actual current length. Actual allocations, field copies, row clearing, locks and live-generation checks require source accounting. Mandatory positives cannot be converted to Unknown to avoid these costs or ownership gates.


# Required gates and meaningful cases

This finite normal is not source-ready. The following remain blocking:

- Genuine prepared producer implementation, complete original-image construction and reference recipe binding, including exact physical atoms and actual operation/current/collector proof.
- Full Simple and Complex metric completion using the same actual Reader, entire selected window, successful constructors/cache, group/transfer/splitter and real completed Summary. Parser bridge adoption alone does not establish it.
- Exact SourceAssembly/map row layout and measurement transport, full private/protected caller census, lifetime/borrow compilation, actual trait/API widths and old caller compatibility.
- Q745 no-replay old-only reservation, actual Arc-backed capacity/generation stability, locking order, changed totals and source-field allocation ordering. Any post-choice new fallible metadata requires a stop.
- Actual source-map generation/current owner live revalidation, source-copy funding, G3/G4 counter evidence, Native typed error propagation and full integrated provider gates.

Required future cases include mandatory genuine Simple and isolated Complex positives, actual changed derived current versus immutable old current, correct inherited scope, shared/opaque root, foreign or wrong recipe edits, clipping, exact move versus clone, old frame replay, wrong operation/current/collector, expired and Local/Exhausted frames, checked-size and real allocation failure, owner generation change, old-only unqualified clear and Pending, standalone Pending zero materialization with old reservation retained, joined Pending real temporary with later old failure, clear qualifying one copy, zero insertion, fresh intermediate completion later pruned, and actual multiple fresh buffers without request/replay earning. Each needs actual producer/admission/frontier witnesses. None has run in this phase.

All existing public signatures, old semantic input/accounting, error ordering and input roles remain. No new source, publication, Original, grant, allowance renewal, crate, module, trait, generic product mechanism, facade or ambient owner is selected. The lifetime parameters in the prospective private declaration describe real existing source/frame borrows, not a new abstract grammar.

The finite actual excerpts prove only the old assembly/materialization spine. Ownership and source feasibility assertions above are prospective obligations. No full F353, G3/G4, funding, provider, formal or final approval is claimed.


# Prospective private callables and actual callers

## Q744 amended by Q745

Refactor the existing substantive classified compose body, rather than add a forwarding facade. Its proposed declaration is:

```rust
fn compose_sources_classified<'s, 'f>(
    &mut self,
    assembly: SourceAssembly<'s>,
    frame: &'f ProducerCallFrame,
) -> std::result::Result<PreparedComposedSource<'s, 'f>, SourceCopyFailure>;
```

The new private PreparedComposedSource owns the actual assembly descriptors, real constructor/admission handback, genuine reservation outcome and explicit lexical frame borrow. It owns no borrowed self-field and stores no frame in a public Source or model. Its substantive consuming completion is:

```rust
impl PreparedComposedSource<'_, '_> {
    fn complete(self, operation: &mut ScopedWordOperation<'_>)
        -> std::result::Result<ScopedWordSource, SourceCopyFailure>;
}
```

This method owns real reservation consumption, direct one-buffer filling and actual Source field construction. It is not a forwarding alias. Exact Rust lifetime/type compatibility and caller compatibility are required source proofs, not established by this declaration.

Keep adopted G4 prepare_source_publication_copy(map, fields, bytes, destination_len) and complete_source_publication_copy(prepared, chunks) widths unchanged. PreparedSourceCopy remains private, owned and not Clone. An old-only reservation outcome must be produced substantively by the actual reservation algorithm once, not by replaying prepare or forwarding into a new facade. Exact placement of that outcome within the existing reservation body is a required source proof.

## Caller equations

Public ordinary compose first builds its actual root frame and assembly. Public additive compose and consuming reference rewrite do the same, using their actual producer operands where supplied. Actual private joins build assembly once and pass their existing frame. No public signature gains a frame or purpose flag. Actual nonzero namespace-close copy remains the other G4 consumer and requires the same substantive reservation/completion proof. Zero-insertion close has no copy and earns zero.

For every caller: actual source_assembly Result first, then the common old sticky/admission/coverage/representability/reservation frontier once, then the pre-copy handback. No frame identity chooses standalone versus joined semantics. The actual standalone caller tests its actual frame Pending at that boundary. Pending drops the handback before materialization and returns the selected metadata error after actual old checks and old spend. Clear continues once. The actual joined caller completes the real old temporary even when Pending, with G and C zero, and returns the actual temporary to its full old owner. That owner decides old Result before selected metadata failure. Local identity absence creates no synthetic Pending. Actual serial exhaustion remains Size.

Full private/protected caller census is still required. Frozen excerpts establish the old ordinary compose caller and copy core, not every additive, rewrite, close, Native or joined caller. No unseen caller body is claimed compatible.


# Q748 actual operation completion owner

NORMAL bounded documentary correction. Replace only the work-only operand in the prospective completion signature with the actual ScopedWordOperation owner. Keep the count, consuming packet, typed SourceCopyFailure return, one destination, actual frame, reservation and old Result policies unchanged. The original producer packet and ended review remain immutable.

## Exact owner and access

PreparedComposedSource::complete(self, operation: &mut ScopedWordOperation<'_>) -> Result<ScopedWordSource, SourceCopyFailure> is private in the existing document module, alongside the real private SourceAssembly and ScopedWordOperation implementation. No new file or module is a product selection. The self packet contains the actual assembly/admission/reservation handback specified by Q744/Q745. The supplied operation is the SAME actual local owner that prepared that packet, not a new wrapper, work object or frame identity.

Use operation.field_work for the actual selected reservation completion and transaction. End that field borrow before using operation.identity for the genuine Source field. The frame registry Weak/serial is not the Source operation identity. Neither chunk equality nor a candidate map may manufacture that identity. No new identity, token, public operand or ambient owner is introduced.

## Packet and live-owner guards

Keep the packet private, consumed once and confined to the preparing caller's lexical handback. Every actual caller must pass that same operation local, with no packet escape, store, clone, foreign-owner pairing or second completion. This is an explicit REQUIRED caller/source proof, not a claim that the signature alone prevents swapping two owners. Existing genuine map/current/collector/frame and operation binding proofs must be revalidated at their selected real frontiers. Preserve actual source/range checks and old typed refusal classification. A missing actual owner relation is a stop, never a new token, equal-content proof, default identity or fake Size.

No identity clone is added merely to implement a new guard on the old-only packet. If lexical custody and the genuine existing live proofs cannot establish same-owner pairing in actual source, stop for precise ownership closure before source acceptance. The packet's actual reservation owner and the operation.field_work used at completion must be that same real owner. A mutable outer owner does not establish isolation of Arc-backed normalized state.

## QualifiedPrepared timing

Qualified preparation stages the actual final Source fields, including the actual operation.identity clone and actual publication allocation, before the pre-copy handback and caller choice, as already required by G4. This is the sole existing identity object cloned through the actual preparing owner. No new identity is created. The clone is packet-owned only for this real staged Source construction. If preparation fails, the packet is dropped or a caller does not materialize, its staged fields and clone drop without credit. No public Source escapes.

Consuming completion revalidates the actual owner/frame/collector/current and source/demand proof under the selected lock ordering, uses operation.field_work, commits the one permitted delta and fills the already reserved destination. The Source operation field receives the genuinely prebuilt same-owner clone by move, not a second clone after commit. All newly fallible metadata/capacity work stays before caller choice. No getter/allocation/new Result/metadata Pending is added after qualifying commit. Actual Arc-backed capacity/generation stability is UNPROVED and remains a blocking source gate. A real post-choice need for restaging requires a stop.

## OldAlreadyReserved timing

On the old-only path, preserve the supplied materializer's exact frontier. The real original reservation has already happened once, with G and C zero, but no output byte Vec or unused publication Arc or Source-identity clone is created for the handback. A standalone Pending caller drops it and returns selected metadata after old checks/spend, before materialization. Dropping creates no Source or credit and does not roll back reached old spend.

A clear standalone or actual joined continuation consumes the packet through the same operation local. Fill the one old semantic Vec, construct the real publication field and move the real maps/events/constructors in original order. At the original operation field frontier, clone operation.identity once, after the preceding fields and fill, exactly as Source141 D7529 clones self.identity. Do not substitute the frame identity or carry an earlier clone merely because qualified staging does so. A joined Pending temporary remains real old-only work with no new G/C, and its full old owner still selects old errors before metadata. No reservation replay or second copy is permitted.

## Scope and remaining gates

This correction supplies the actual missing owner, not established implementation. It does not amend measurement, image custody, caller Pending choices, counters, typed public Result layers, metadata precedence or full G3/G4 requirements. Full source/private/protected caller proof, borrowing, real prebuild layout, locking/capacity/generation stability, full Simple/Complex metric completion, real producer, Native/error/funding/provider/formal/final gates remain open. Different affected assessment and Root adoption are required before dependent source authority.


## Q-S961-INT-750, preserve later same-key scalar spending outside preparation

Independent Q745 stability pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q745-owner-stability-contract-pass-1.md SHA25694749388a35bd5010724cd49e9aaf265f23d829c013108184c7875df392c0b96. D1 cites MUTATION-MATRIX5/14 and PROPOSAL29: the blanket no-balance-access and no-additional-debit language also excludes required later authenticated G=0 spending of genuine prior B outside a live prepared handback. Root fully read the report.

INT adopts the correction. Limit the strict structural/capacity and fixed-balance embargo to the live preparation-to-completion seam. Preserve the adopted actual later scalar route with genuine current Field/key authentication, same normalized mutex, old base first, only that key B for the remainder, simultaneous C consumption and allowance/emitted update, G zero and no global free credit or replay. Name exact owner/callable/demand gates still unclosed rather than prohibiting that required route. Add meaningful residual-B later-spend and wrong-key/replay/live-seam controls. Bounded normal correction and independent affected review precede adoption or source. Register this F353 remediation in S96.1. Actual source/borrow/caller/funding/provider/G3/G4/runtime/formal/final remain open. NextQ751.


F353 bounded Complex final metric contract adopted after normal10/26 direct pins, actual protected numbered body and two-helper-call equation authenticate, different independent0 defects,0 smells,0 nitpicks, report SHA256d61f19d2a4e1f1e65cf184d2dcb5b259c383495e1218f0b2ce27eb3b467902d2. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-COMPLEX-ROOT-ADOPTION-20261123.json. Same actual Field carries provisional current and real final shape-sensitive Summary through splitter/source/COW/forwarded work and whole paragraph Result. Existing projection width1/Q746 fields and helper width7/protected None remain. Mandatory isolated positives, actual current/window/source/caller/cfg/type/borrow/runtime/funding/provider/G3/G4/formal/final gates remain open. No F353 whole-plan approval, source lease or formal status change. NextQ751.


### Adopted Q694 actual Complex final metric completion

# F353 Q694 actual Complex metric completion

NORMAL DESIGN END at seal. This is a private completion contract against Root's selected qualified historical Source141 snapshot, not final integrated source. It preserves real semantic construction/copies and one actual paragraph parser. Root reports Simple/Q747 adoption, so its actual provisional current channel is available as a contract, not implemented source. No source or runtime permission follows.

## Actual completion chain

The real paragraph captures actual runs on its Reader, parses their emitted bytes, performs requested source-fact work and only then moves raw into run_sources at T21626. Actual End/EOF/error arms precede project_complex_fields. The projector consumes those actual arrays. It does not own the main grammar Reader, although its actual hyperlink branch creates a separate scope Reader at T15359. The bounded isolated profile excludes that actual hyperlink ownership. No global absence-of-Reader claim is made.

At actual Complex End, source parts/admission/metadata/full initial summary are produced at T15548-15599. Real Field source assembly, construction, normalization, cache and validity checks follow. A valid top-level Field moves into completed only at T15790-15797. Actual completed grouping and group summary follow. Source/model allocation and source Vec copies stay in the initial candidate. No fake empty-source model or first-End metric replaces them.

The real final Summary is produced again at T17054-17057 inside field_span_runs with the ACTUAL splitter shape. The earlier group summary at T15898 is not a substitute. Actual source Arc COW, raw replacement, forwarded-registration Results and the real Field-to-run move happen afterward. The projector then performs further registration, splice and boundary remapping. The paragraph tail still has real OfficeMath, root-attribute and namespace-binding Results through T22338 before returning CT_P. External Measured must follow this whole chain.

## Exact carrier amendment and final-union reconciliation

Keep project_complex_fields at one operand and Result<bool>. Append one optional borrowed complex metric state to its EXISTING ComplexFieldProjection lifetime carrier. Do not add another positional argument. Root has separately adopted F346 Q746 coverage_input plus state/budget fields in that same final carrier. Preserve those exact fields and policies. Source141 does not contain that final union implementation and is not treated as if it did.

Explicit Source141 updates are the carrier declaration T15234, projector destructure T15257 and three literals: inline reader T15008 supplies metric=None, internal owner_projection T15943 supplies metric=None, actual paragraph T22186 supplies its real local metric state reborrow. The two supplied partial destructures at T14210 and T14546 already have dotdot and remain exact. Existing fields and arrays are not widened into a second metric ledger or geometry handle.

The selected actual request families are separate. Ordinary F346 coverage may request its existing genuine coverage/budget state with metric=None. The new prepared F353 metric requests its real metric sink with coverage observation absent. No arbitrary simultaneous coverage-plus-metric mode is selected. Any future such actual consumer needs its own review, with no reused or reset budget. Root must reconcile this explicit field amendment with Q746 before source union.

Append complex_metric: Option<&mut ComplexMetricState> to WordParagraphReadOutput. Default yields None. The existing full ordinary adapter literal at T21476 adds explicit None. The four supplied dotdot-Default literals at T17637, T21252, T21322 and D13926 remain literal and inherit None. Add the field to the existing output destructure. Paragraph argument width remains five and its adopted actual slice observation frame is unchanged. No new facade, output trait or purpose flag is added.

ComplexMetricState is fresh private per-call stack state. It holds the actual expected checked window length, observed paragraph-consumption bounds and an owned optional candidate. It holds no Field/model/Root/input grant, source buffer or borrowed event. Its owned candidate has no Clone/Copy implementation. Actual current and Summary are scalars produced by the real operation. The expected length is coordinate data from the genuine bound input, not quota or proof by itself.

## Concrete private state and callable operands

ComplexMetricState has four fields: expected_window_bytes: usize, consumed: Option<(u64, u64)>, pending: Option<DerivedFieldMeasure> and unavailable: bool. The boolean is a witnessed sticky availability result, not a requested parser mode. Initialize consumed/pending to None and unavailable=false in the one actual prepared metric caller. No caller can prefill completion or current. The existing read-output metric field borrows this SAME state through paragraph/projection. The bound input and its actual owners remain live throughout that read.

The paragraph observes its actual initial logical position and final logical position on the SAME Reader it consumes. Record only on a requested metric. Conversion and comparison with the exact checked bound occur after old success. Actual Reader Err wins. EOF itself records consumption, not Complex completion. Real builder/End/valid/group evidence is independently required. There is no source role from consumed positions or length equality.

ComplexRootCandidate is an owned noncloneable private packet with actual admission current, expected window bytes and actual root start/end run coordinates. Its construction occurs only at the real valid completed push described below. Run coordinates are local revalidation data. They never discover an owner, become persistent row identity or escape into the final metric. Pending current Cell remains a temporary actual admission output before packet construction.

FieldSpanMetricRequest owns that real root packet and borrows a fresh local Option<DerivedFieldMeasure> output. FieldSpanReadOutput contains only the original optional ordinary output and this optional request. Both types are concrete, have no generic policy or custom Drop and add no new parser. The helper output uses the already selected DerivedFieldMeasure record type, not another wrapper with identical fields. The record remains provisional in its Option until the outer read succeeds. Creating that record is not creating Measured disposition or publication authority.

The existing field_span_runs signature remains seven operands. Its new seventh type is Option<FieldSpanReadOutput<'_>>. The existing project_complex_fields signature remains one ComplexFieldProjection operand. Its new optional state field is complex_metric: Option<&mut ComplexMetricState>. WordParagraphReadOutput uses that same field type. Existing lifetime carriers may shorten these actual loans to the call scope without equating the input, cursor or model domains. No borrowed event/model reference is placed in the owned metric.

## Genuine isolated root and provisional current

The prepared entry supplies actual bounded WordXmlInput, genuine initial scope and no slice cursor or fake mapped facts. It uses the SAME paragraph Reader/Start/capture path as the actual producer. A consumed-root paragraph call may parse real canonical run pieces without manufacturing a p opening/closing tag. Actual namespace bindings prevent the legacy unbound-owner recovery route. A real paragraph shell, if genuinely present in another input shape, must be handled as that actual shell and not counted as Field bytes. It is not silently substituted for the canonical Field window.

When the actual first top-level Complex Begin opens its real builder, bind an empty local metric candidate to THAT producer event. Actual nested Begin, another top-level root or a missing real run/source makes this isolated metric unavailable while old parsing continues. These are profile witnesses from existing events, not another XML walk. Do not clear arrays, skip old errors or reject every genuine isolated positive as unavailable.

At the matching actual root End, request the adopted metric Runs cache variant only for that real root admission. It contains the SAME actual cache operands and a fresh local current Cell. Existing ordinary/nested admissions keep ordinary cache variants. The helper retains old eight operands and Summary return. It stores actual T5085 current only after its final T5218 check. This remains provisional.

Require the actual valid predicate, real top-level completed push, complete run sources and empty final builder stack after the entire actual scan. A root count, nonempty name or matching ranges alone is not authority. The candidate exists only because the same actual builder produced its current and real Field, and that Field actually reached the valid completed push.

Do not widen the old completed/grouped Vec rows with ignored metric storage. Keep one new owned candidate locally only on the requested isolated path. At the actual sole completed-item iteration, move that candidate with the real Field's existing completed-to-group push. At the actual sole group iteration, move it into that group's splitter request. Sole-count/span checks revalidate this SAME movement, they do not discover another Field by row search, name, pointer, old facts or numeric identity. No Vec ordinal escapes into a later model or is treated as persistent row identity. If a second root/group or old skip is encountered, consume/discard optional candidate and continue the actual old algorithm without metric credit.

Require actual whole selected window consumption, the real root starting in the first retained physical source run, real completion in the last selected run and complete canonical parts. Check actual grouped raw length against the exact bound domain. These necessary geometry checks operate only after the real producer/read chain. Equal lengths/bytes alone do not create origin, image binding or source membership. The separately reviewed producer must still bind the final value to the SAME actual prepared image.

## Current-owner and mandatory positives

The bounded genuine isolated profile has no internal control/revision/hyperlink/bookmark ownership boundary, no nested/shared-root ownership and no unrelated typed boundary. Prove that from the ACTUAL produced arrays and real scope. Then the actual needs_current_owner expression at T15932 is false, so prepare_complete_complex_result and transfer_complete_complex_result are unvisited for THIS profile. Their bodies were not granted or assumed successful.

Do not modify that expression, erase arrays, bypass actual has_typed_boundary checks or relax completion. Existing annotation/cache/source checks still run. Required genuine isolated single-run and multi-run reference Fields remain positive obligations. A single run containing real Begin/instruction/Separate/cache/End is not excluded merely because all events share a run.

If a required positive actually needs current-owner transfer, this profile does not close it. Request the exact defining transfer/prepare bodies and amend the contract instead of dropping that positive. General wrapper/shared/nested/current-owner cases remain broader source gates. No fixture or runtime success is claimed here.

## Seventh helper output, old seven-argument test exact

Keep field_span_runs at seven arguments and Result<Vec<CT_R>>. Keep its first six operands, including the actual text output, unchanged. Replace only its seventh optional ordinary-output type with a cohesive private FieldSpanReadOutput containing ordinary: Option<&mut Vec<Option<WordOrdinaryFact>>> and metric: Option<FieldSpanMetricRequest>. The request owns the actual noncloneable root candidate and borrows a fresh local Option<DerivedFieldMeasure> destination. This is real output/custody, not a mode flag or callback.

At the one production call T16066, construct None if neither actual properties nor metric is requested. Otherwise construct a literal with the original actual ordinary output and optional owned metric request. The old protected test at T49732 still passes None in both final slots and its entire seven-argument expression/body/assertions stay byte-exact. A None literal coerces to the new private Option type without editing that body. No eighth argument, new generic, wrapper or protected adapter is introduced.

Inside the SAME substantive helper, split the actual ordinary loan and metric request before the old algorithm. Run the old ordinary code with that original loan only. A composite Some with ordinary=None must not activate ordinary property collection, allocate outside facts or change any old map/growth predicate. The sixth text output remains independent and exact.

Keep actual bare detection, full field_span_parts and its fallback behavior. field_span_parts Err/unsupported can select shape=None exactly as before. Do not turn those existing legacy fallbacks into new semantic errors. Both the bare path and real fallback shape=None can serve a genuine isolated single Field. Do not restrict acceptance to empty-form End markers. Started End forms may use the real full splitter before that fallback.

For one Field, a real shape=Some requires an actual Outside part under T17009-17018. Such a result is not the selected no-outside isolated profile. Execute its full old semantic helper and mark only the optional metric unavailable. This does not weaken required isolated positives, which must have no outside semantic owner. Broader outside/shared coverage remains open.

## Actual final Summary and same-Field move

Run T17054-17057 unmodified in meaning. It calls the actual Field's source_publication_summary(raw.len(), actual_shape) and collects the real completed Summaries. Keep the existing earlier checked refusal before COW copies. The protected test's overflow and zero-copy assertion still distinguish an early publication bug.

Then finish every actual COW/raw replacement/publication/forwarded-registration operation through T17133. Preserve real origins behavior when supplied. The plain prepared metric path supplies no origin registry and cannot synthesize OriginalFacts.current. No optional metric can hide an old Err in those branches.

At the existing fields.into_iter().zip(summaries) movement, move the SAME actual Field through its real field_run constructor. Obtain the ACTUAL paired _summary at that movement. Do not search the finished model, recalculate another summary, reverse affine arithmetic or use the earlier group summary. The root current comes from its actual earlier admission and remains valid in the selected shape=None/no-current-owner path because this helper changes source raw/publication/owner metadata, not the admitted instruction/cache/legacy values. If that nonmutation proof fails for another path, it remains unavailable rather than replacing current from model equality.

Create a local DerivedFieldMeasure only after the actual field_run returns. Finish actual Vec collection before assigning the borrowed helper output. Keep the old cfg test comparisons exactly in place and before candidate publication. Existing allocator/abort/unwind limits remain disclosed. A provisional output is not outward success on a failed helper/owner call.

The candidate owns actual Complex form, raw.len(), the actual admission current and the ACTUAL paired final Summary. It has no Field, buffer, source key, quota or grant. No Source or input authority follows from this numeric value.

## Projector and whole paragraph completion

The helper candidate remains provisional after field_span_runs returns. Preserve the projector's actual post-helper registry.register Result at T16081-16093, real run/source/maps splices, bookmark/current-origin checks and boundary remapping through its actual final Result. A skipped/declined branch or Err cannot set externally completed metric.

Move helper candidate into the local ComplexMetricState only after the actual selected group finishes all those operations. Do not return Measured inside project_complex_fields. Preserve its existing namespace-retention bool return.

The paragraph then executes its full actual old tail: nested output remapping, whitespace/extras selection, real OfficeMath::from_raw Results, root-attribute capture/alias retention, namespace-binding construction/serialization and ordinary/text/extra output filling. No tail error is waived because a numeric candidate exists. Build the real CT_P and return the existing Result at T22339-22350.

Only the outer actual measure caller, AFTER that paragraph Result returns Ok, may consume the fresh owned candidate. It checks the actual whole-window observation and grouped raw length, real form/current/actual final Summary and selected-profile readiness. Then it constructs final Measured(DerivedFieldMeasure). If any old Result failed, the candidate is dropped without success. If the metric is unavailable, return the existing Unqualified disposition without healthy zero or credit. Pending failure retains its actual adopted owner/error priority and cannot be cleared by unavailability.

Final DerivedFieldMeasure may move into the actual producer's SAME-window image row only under the separately reviewed producer contract. It is never replaced by old OriginalFacts.current, a local cell, count/name/model equality, an image envelope or an earlier summary. This normal packet does not read that separate sibling or grant G3/G4 credit.

## None, costs, cfg and final obligations

Ordinary WordParagraphReadOutput Default has metric=None. Ordinary projection calls and internal owner-projection literals explicitly have None. The old splitter protected None stays exact. No new metric Vec, current Cell, root/group token, image lookup, byte scan or budget/accounting allocation occurs for absent metric output. Fixed carrier/layout and branching costs remain real and unmeasured. Do not claim identical padding/inlining or funding.

Requested metric work uses actual existing events plus fixed local candidate storage. Real parser run Vecs, cache/source parts, Field source assembly, grouped source Vec, COW source replacement, splitter scans/model work and drops remain. No preliminary whole-derived byte buffer, fake root/source model, second parser or equal-byte grant is introduced. Preserve core common4 and public2/4/4/5/6. Both real slice and prepared WordXmlInput production instantiations remain necessary before the generic ships.

Root's25-occurrence inventory includes declarations, types and dotdot destructures, not25 calls. The actual paragraph entry has five supplied caller contexts. The actual helper has exactly two finite selected calls, one production and one protected test. All these source facts are limited to the two historical frozen files. Final-union private/protected/cfg caller qualification remains mandatory before source. No source image, compiler/parser/formatter/test/runtime or actual tree/artifact is supplied. Root owns the Q746 final carrier reconciliation, actual source, dependencies/provider/funding/Native/full-story/formal/final gates. NORMAL END.


F353 Q-S961-INT-745 and Q-S961-INT-750 bounded stability amendment adopted after original7/direct27 and correction15/direct13 authenticate, all literal forward/inverse edits and four complete diffs reproduce, four documentary ranges match and different affected pass2 reports0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q745-Q750-STABILITY-ROOT-ADOPTION-20261123.json. Strict B0, key/capacity and structural custody apply only while the prepared handback is live. Recompute actual shared old scalars under the same normalized mutex. After consumption/drop preserve real authenticated same-key later scalar demand with G zero, old base first, simultaneous own-B debit and no globally free credit. Actual owner/caller/demand/current Field/generation/lock/capacity/source, funding/provider/runtime/G3/G4/formal/final gates remain open. No source lease, whole-plan approval or formal status change. NextQ752.

### Adopted Q745 and Q750 live handback and later scalar protocol


# Prospective stable-capacity route under the real shared owner

NORMAL prospective same-placement protocol. Keep the selected entitlement HashMap inside NormalizedOutputWork. No operation-local alternative, new metadata Arc, public lifetime or escaping ledger handle is introduced. The existing Arc remains real shared state, not isolated state.

The proposed live-handback access rule is narrow. Between preparation and its consuming completion or drop, only that same genuine operation's current preparation/completion may structurally affect entitlement entries. Every retained Arc owner preserves its existing scalar/cursor duties but may not insert, remove, shrink, rekey, replace or debit entitlement state during this live seam. Outside this seam, retain the separately adopted authenticated later G=0 scalar debit route, using only existing same-key B under the actual normalized mutex. The supplied old Drop bodies restore individual old fields, not whole normalized state. The new access rule must be enforced by the actual implementation and its full owner/method census. It is not inferred from outer mutable exclusivity.

Within preparation, enumerate the real touched-key set and all possible actual demand owners before caller choice. Stage an owned row for each actual key, each contribution and each actual segment. Do not resolve owners again by allocating a new key after choice. Under the normalized mutex, reserve actual HashMap capacity for all absent touched keys using checked actual length policy. Release the mutex only after all newly fallible staging is complete. Do not insert hypothetical entitlement or commit new G/C merely to reserve storage.

The same caller keeps the operation local untouched between handback and immediate consuming completion. The only standalone action between them is the actual frame Pending choice. No callback, nested operation, second preparation or state setter is permitted in this lexical seam. A joined caller immediately completes its actual temporary before later old work. Another retained normalized writer may still mutate old normalized state, so no L/E/refused/cursor snapshot is treated as stable.

At completion take genuine source/current/frame facts in the adopted order, release registry access, then lock the actual normalized owner. Re-read old sticky refusal and the current scalar/cursor state. Recompute demand and checked U/D/B/G/C arithmetic into the existing fixed staged rows and actual reserved destination. Lookup/hash of concrete keys is nonallocating and calls no user code. Key insertion is delayed until the one final transaction and uses already proved capacity. No key may be inserted, removed, shrunk, rekeyed or replaced during this same-operation seam. Even zero-entitlement entries cannot be removed while prepared. Retained outputs/guards may not restore a whole ledger or alter new entitlement balances. The same actual operation cannot prepare a second copy before consuming/dropping this packet.

Recomputation is substantive validation, not replay of XML admission, old source-assembly scans or committed reservation. Old physical-union planning is staged once against actual operation-owned original_source_ranges. That map and constructor allowance remain unchanged in this lexical seam. The old original_source_union has real Vec/HashSet and interval work. Its existing infallible/BTreeMap allocation limits are preserved as disclosed old limits, not called fallible new metadata.

Any scalar shortage/checked overflow or actual old sticky refusal follows its genuine selected old Result. New source/current/collector/recipe/owner proof failure is not automatically an old refusal. If it requires a new metadata failure after caller choice, Q745 stops the route. No new generation counter is selected just to hide that distinction. Actual immutable source/replacement ownership and operation-held current Field borrows must provide the live-producer proof, with the adopted actual registry/Weak evidence. If they do not, exact ownership closure is required before source.

Under the genuine lock, final allowance is L+U+sum(C), emitted E+D and per-key residual B+G-C. Converted credit is simultaneously spent and leaves no new global free surplus for an unrelated retained writer. Unknown/base demand remains first and key-specific contribution cannot fund another owner. Commit the staged key/counter/union changes once and direct-fill the actual one reserved Vec before releasing the guard. No postcommit callback, allocator, parser, getter, Result or metadata failure is allowed.

OldAlreadyReserved is separate. It commits old-only G/C zero once at its original reservation frontier and retains that reached spend. Later Arc writes do not cause that reservation to replay. Standalone Pending still drops before actual bytes/publication/identity clone. Clear or joined continuation performs its real old copy exactly once with the actual operation identity timing from Q748.

## Selected fixed-row and current-owner protocol

Preparation retains the real immutable source/replacement borrows, exact complete candidate atoms, actual current Field borrow from the operation and already genuine original facts. It computes every touched owner and actual demand domain before caller choice. Allocate fixed rows for those owners plus the real Unknown/base accumulator and reserve actual absent-key insertion capacity using checked goal minus current length. Prevalidate each fixed coalesced G and each B0+G. No key or contribution can be discovered after choice. The actual current Field/registry/collector proof and immutable ownership must remain valid, with registry release before normalization. These are required actual-source proofs, not established by the declaration alone.

At completion, retained old role/cursor changes may change which bytes of the already enumerated actual demand domain are charged. Recompute scalars and accumulate directly into the existing rows in actual output order, without building another segment Vec or allocating new keys. All potential owner boundaries must have been staged. No widened domain or newly discovered owner is permitted. If the actual demand algorithm cannot do this with its existing bounded segment representation, stop for exact representation closure. Do not infer constant work or ignore repeated segment traversal.

The operation-local fields original_source_ranges, constructor allowance and activation/current model relations cannot be mutated in the immediate handback seam. Actual Arc writers have no reference to those ordinary fields in the supplied owner definitions. Public/protected caller proof must still establish the same local operation, no intervening call, callback, nested operation, invalidating Field mutation or escaped packet. Existing retained outputs may run concurrently, so completion still re-reads all genuinely shared scalar/cursor state under its mutex.

New ledger balances do not increase or decrease between stage and completion under this selected strict live-handback rule. This fixed B=B0 invariant ends when that packet is consumed or dropped. Outside the live seam, the required later authenticated same-key scalar route may spend prior B with G=0 under its actual current Field/key/demand and normalized-mutex protocol. It is not prohibited by this handback rule. No new generation counter is required to manufacture proof. If actual source/current identity can change despite the real retained borrows, stop. Do not translate an expired/newly missing metadata proof into an old budget refusal or create metadata Pending after choice.


# Actual old mutations and selected restrictions

| Actual owner or operation | Supplied actual behavior | Restriction during live handback |
| --- | --- | --- |
| NormalizedWordOutput | T3755 owns Arc, T3777 locks, T3802 refuses, T3832-33/3864/3873-84 updates mapped/payload/emitted/prepaid/retained state | Keep old behavior, no key/capacity/balance mutation during live handback. Outside it preserve authenticated G=0 debit |
| WordPayloadTransport | T3520-30 replaces word_payload, Drop T3538-44 restores it | Individual old role only, no whole-state replacement |
| FieldPublicationLease | Drop T3566-73 restores publication_field | No entitlement access during live handback |
| FinalValidationWriterLease | Drop T3579-86 restores final_validation_writer | No entitlement access during live handback |
| FinalMappedWriterLease | Drop T3646-50 restores local writer.final_writer | No entitlement access during live handback |
| PrepaidXmlTransport | Drop T3680-87 restores prepaid_xml | No entitlement access during live handback |
| MappedFieldTransport | Drop T3702-09 restores mapped_transport | No entitlement access during live handback |
| RetainedRevisionTransport | Drop T3723-30 restores retained_revision | No entitlement access during live handback |
| NewFieldEmission | Drop T3737-44 restores new_field | No entitlement access during live handback |
| TemplateWordCapture, TemplateWordTextInput, FieldXmlEmission | T3188-98/T3331-34/T5325-29 own real Arc fields. Root's module-finite Drop inventory has no associated Drop | Existing methods remain real work. During live handback prohibit structural/balance mutation. Outside it retain the required authenticated G=0 scalar debit route |
| WordOperationWork reservation | T4203 refusal, T4211-21 actual physical union and constructor planning, T4222-45 normalized lock/scalar update and original union commit | The current real prepare/complete owns structural staging and commit during its live handback. Later authenticated scalar debit is outside that seam and earns no G |
| publication_refusal | T4325-55 checks ordinary resource flag, releases normalized guard before registry | Do not call registry branch under normalized lock |

The last row matters for lock order. Preserve the old full accessor at its original pre-lock frontier. Completion gathers any required actual registry decision before acquiring normalized and never invokes that accessor's registry branch under normalized. It may inspect the actual old normalized refused flag under its current guard. No lock-order inversion or new lock-taking predicate is introduced after credit commit.

The49-row inventory covers token locators in exactly two frozen production prefixes. It is not a global type/method proof. Requested supplied Drop bodies establish individual-field restoration only. The prospective live-handback restrictions and separate later authenticated scalar route must be checked against every actual final normalized Arc owner method and constructor, including future integration changes. No blanket ban on later legitimate same-key balance spending is selected. No unseen old body is described as audited. This does not request blanket callee expansion or erase that implementation obligation.


# Q750 later same-key scalar spending outside the live handback

NORMAL bounded correction. The original strict B=B0, key/capacity and structural embargo applies only from preparation through consuming completion or drop. No other scalar credit debit may run in that live seam. Its accepted arithmetic remains unchanged. Outside the seam, preserve the adopted real later same-key demand route. A prior completed copy may leave genuine residual B. A later changed current Field/cache/value may be unqualified for contribution and still have authenticated demand. Such a scalar has G=0, never a renewed original input or new earning event.

## Exact adopted owner and callable

Use the existing selected private declaration, not a new scalar API:

```rust
impl WordOperationWork {
    fn field_owned_scalar_emission(
        &self, field: &Field, frame: &ProducerCallFrame,
    ) -> std::result::Result<FieldXmlEmission, ProducerMetadataFailure>;
}
```

The real synchronous FieldScalarPublication holds the actual Field/frame/emission borrows. Its selected reserve_payload(bytes, demand), write_value and write_text perform actual checked sizing, selected debit/event production and transport. The owned emission stores no borrowed frame. Preserve the actual original_for/current Field join, supported producer relation, existing facts/Weak, actual owner serial and emitter generation under the registry. Release registry and any temporary strong upgrade before normalization/writing. No stale stamp, equal value, unchanged predicate, enclosing Field flag or key lookup alone proves current demand.

Use the one existing selected FieldDemandSegment representation with actual output range, optional validated owner and explicit Unknown gaps. Selected scalar sites receive their actual Field-owned emitter. Mapped bytes receive only their own actual transported partitions, never the enclosing scalar stamp. Generic properties, raw/opaque children and nested Fields do not inherit parent entitlement. Ordinary field_xml_emission stays Unknown, and every nested Field obtains its own exact or Unknown relation. Active original scope remains mandatory. No public lifetime, new identity/token or Source/G4 grant is introduced.

The actual constructor metadata failure is merged into the actual frame and the old Unknown/base route continues to its complete old owner. Do not turn that failure into an early Err, ignore a prior Pending or fabricate successful qualification. New metadata staging is done before the actual scalar debit. Actual old sizing/local/aggregate and old map/capture/extension errors retain the adopted order and partial effects. A genuine old aggregate-only shortfall is repairable only by the staged authenticated same-owner B route. Checked aggregate overflow is not credit-cured.

## G=0 debit under the same mutex

Outside every live prepared handback, stage the exact actual encoded demand and its live owner relation. Under the same real normalized mutex revalidate active scope, current Field/key, owner serial/emitter generation, sticky state, staged lengths and touched balances. Ordinary base is consumed first. Unknown demand cannot consume another owner's B. For each authenticated key k, use only its existing B[k] for that key's remaining demand, with G[k]=0. A missing ledger entry gives no B and creates no entitlement or earning key.

Let A=L and T=E+D for this scalar transaction, after actual retained/prepaid/final-writer exemptions are applied once. Preserve genuine checked old arithmetic/local limits. On success with valid old E<=A, total converted C=max(0,T-A), and each C[k]<=B[k]. Commit allowance L+sum(C), emitted E+D and B[k]-C[k] together under that mutex. Final allowance is max(A,T). The converted credit is simultaneously consumed by this exact debit, so it leaves no new globally free allowance for an unrelated writer. No contribution, constructor-input renewal or physical-union U is earned by the scalar edit.

The actual immediate paid scalar buffer uses its existing exact prepaid transport once, preventing duplicate charge of that already reserved emission. It does not turn a retained pointer or replayed stamp into fresh authority. A later real source repetition is new demand under its own authenticated transport. Each real debit reduces its key's B once, under the mutex. A generic Writer callback runs after releasing normalization. Preserve the selected finite G3 reached-spend policy on old write errors, not a new rollback promise. No registry/capture lock is acquired beneath normalization.

The scalar route does not structurally insert/rekey/remove entries just to spend B. Its staged demand and map append obey the already selected prepared-append/error protocol. The copy handback is not weakened to permit this debit while its fixed B0 proof is live. Actual synchronous ownership/caller routing must make those domains disjoint without a new purpose flag, global token or public protocol.

## Existing concrete gates remain mandatory

The adopted signatures and semantic transaction are not implemented old Source141 APIs. Exact actual Field-owned scalar/event sites, live current/source/collector correspondence, emitter generation, explicit frame routing, real demand segmentation and both reserve consumers remain required source proof. The actual NormalizedWordOutput map transaction and FieldXmlEmission sizing/event implementation must preserve old diagnostic/error/partial-state order. Registry/capture and normalization lock order must close without a late live check or generic callback under the lock. If the actual owner/callable/demand bridge cannot satisfy those gates, stop for exact closure rather than prohibiting the required path or silently granting Unknown a key.

This correction claims no executed later scalar test, source lease, full G3/G4/funding/provider/formal/final approval. Mandatory copy positives remain, and this later G=0 case remains in the denominator.


# Required future discriminators

No test or runtime is performed in this normal correction. Future meaningful controls must use actual producer and scalar frontiers, not fake balances/caps/keys or an old error hook.

- Complete a genuine qualifying copy with residual B for key A, consume/drop its handback, exhaust actual ordinary base by legal work and emit a genuine later changed current scalar of A with G=0. Observe actual authenticated demand, simultaneous C debit and exact remaining B. No second contribution or input renewal.
- Reach a later second genuine A demand after the first consumed its required B. Charge new real demand and refuse when actual remaining base/B is insufficient. Replaying a prior paid buffer/stamp does not restore B or earn credit.
- Use key B or Unknown output with no own available balance while A has residual B. A's entitlement cannot fund it. Unproved current owner, expired/mismatched generation/frame or inactive original cannot obtain the debit.
- Keep a copy handback live and attempt a potentially interfering scalar route in the final actual caller graph. The ownership/caller proof must exclude authenticated balance mutation in that seam without a fake test-only lock/status. Ordinary old scalar/cursor state changes remain real and copy completion recomputes them.
- Preserve scalar encoded-length sizing, once-prepaid transport, old local/aggregate overflow and map/capture/append error order, including old write failure retaining its selected reached spend.

The accepted in-seam fixed B0 arithmetic is unchanged. Full current owner, actual producer, capacity, lock/caller/source and real workload tests remain required after independent assessment and Root adoption.

## Q-S961-INT-752, remove the adoption mirror trailing blank line

The actual git diff --check gate identified a new blank line at EOF in .claude/plans/F-X353-design.md:2147 after Root mirrored the Q745/Q750 protocol. INT adopts removal of that trailing blank line, preserving all contract text and immutable evidence. Root applied the bounded whitespace correction. Recheck prose and diff before checkpoint. No product, formal status or acceptance change. NextQ753.

F353 bounded prepared reader/producer composition independently assessed at0 defects,0 smells,0 nitpicks after all87 ordinary members and147 immutable direct pins authenticate. The mutable plan pin remains historical. Report4a76aab7cc564bb394fc44ad2b9f8bc6a3d4750aaba1be7fb2d6e380ed0bdb58, Root full consumption receipt .claude/scratch/S96.1-restart-20261116-1/F353-COMPOSITION-ROOT-ADOPTION-20261123.json. Genuine F362 LOCAL and exact F331/F360 ancestry remain claim barriers. Actual caller/type/borrow/current owner/generation/capacity/demand/lock/source/funding/runtime/G3/G4/formal/final proofs remain open. No whole-plan approval, source lease or status change. NextQ753.

## Q-S961-INT-761, distinguish typed normal authorship from source implementation

INT found inaccurate provenance at .claude/reviews/F-X353-q694-q732-typed-binding-contract-pass-1.md:11. It names q655_q656_design_resume as the source and normal implementer. q655 authored the F353 typed-binding normal, whose implementation is still unperformed. The inspected F346 source316 was authored by cleanup78_inventory. Root supplied imprecise role wording in the review task, which caused this description. The independent reviewer did not author either item and the bounded semantic assessment is unchanged.

INT adopts a reviewer-authored provenance correction addendum that names the actual normal author, actual candidate source author and unimplemented typed-binding state separately. Preserve the original ended report/hash and no source/runtime claim. This is a bounded factual correction, not a confirmation review or new source assessment. Root will authenticate and consume the addendum before adopting the clean typed contract. Register this F353 documentation remediation in S96.1. No source, formal status or test outcome changes. NextQ762.

## Q-S961-INT-765, correct the storage excerpt endpoint metadata

Root independently reproduced the numbered typed-binding source exports and found one endpoint mismatch. The D-cursor-storage export contains actual lines3416 through3430, including its closing brace, while the source316 bridge INDEX and copied F353 SOURCE-INDEX label end_exclusive_line as3430. The correct exclusive endpoint is3431. F353 READ-ACCOUNT describes the same export as3416-3429. Every numbered source line matches the exact source image, and the other eight endpoints match. No getter/type/code or semantic authority changes.

INT adopts corrected descriptor views for the two index entries and the read-account range, preserving immutable original packets, all export bytes/source hashes and the independently clean contract. Root will retain the exact before/fixed equations and nine actual numbered-line comparisons, then obtain independent affected metadata assessment before typed-contract adoption. The extra line closes the already granted storage declaration, not an imported callee or added source body. No source/runtime or formal status claim follows. Register this F353 metadata remediation in S96.1. NextQ766.

## Q-S961-INT-766, describe the storage closing brace accurately

Independent Q765 correction pass1 found0 defects,0 smells,1 nitpick at the correction HND: the final storage export line3430 is a closing brace, not a blank line. Root generated that inaccurate description. The independent proof already records last_line_blank false, every exported source line matches and the corrected exclusive endpoint3431 remains correct.

INT adopts a separate exact corrected HND view and current shared wording that identifies the closing brace. Preserve original packets/reports, all actual export/source bytes and all endpoint equations. No source or contract semantics change. Affected independent metadata reassessment must close N1 before adoption. Register this F353 metadata remediation in S96.1. NextQ767.

F353 Q694/Q732 typed-binding contract adopted after normal10/direct20, Q765 correction16/direct3 and Q766 correction7/direct3 authenticate. Nine numbered exports match exact source and corrected endpoints. Different contract review and affected metadata pass2 report0 defects,0 smells,0 nitpicks. Q761 provenance addendum distinguishes authors and unimplemented typed source. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-Q732-Q761-Q765-Q766-ROOT-ADOPTION-20261124.json. The fourth actual getter method-item field preserves guarded once32 debit, stored-input lifetime and missing-input-before-Reader order. Getter/Q746/public widths unchanged. Actual source/cfg/caller/borrow/two-reader/runtime/funding/provider/F362 LOCAL/full-plan/formal/final remain open. No source lease or status approval. NextQ767.

### Adopted Q694 and Q732 fourth typed binding operation

# F353 Q694 and Q732 actual slice binding into the generic paragraph

NORMAL DESIGN END at seal. This closes the prospective private typed call from the adopted generic paragraph to the real slice-only coverage binding operation. It changes no product source or current callable. Root's Source316 exports are a sealed retained candidate, unapplied, uncompiled and UNRUN under different source review. They are conditional candidate facts, not qualified APIs or final integrated source.

## Located exact call and borrowed input

Source316 D3496-3525 defines coverage_read_input on impl<'a> ControlSourceCursor<'a>. Its output is Result<Option<(&'a [u8], usize)>, CaptureObservationFailure>. The returned slice comes from the actual stored input at D3427. It is not tied to the temporary self or Reader loan. The getter first returns None for missing input, then checks unsupported expansion, actual suffix length/pointer, logical conversion and actual0/3 displacement. It allocates nothing and returns only Size on real representability failure.

The current candidate paragraph is concrete Reader<&[u8]> and calls that method at T24890. Merely replacing its Reader type by Reader<R> while leaving the method call in an if-Some branch cannot compile the concrete Reader argument. A runtime coverageNone request does not repair that type mismatch. Moving a guessed input/binding before the generic body would also change the selected initialization and could request positions before the missing-input guard.

The actual implementation supplied here has only the public Start-root coverage route as its coverageSome producer. T24479-24511 performs actual observing admission/owner validation, owns the real receipt/budget/ingress and controls, reads the actual qualified root and calls the paragraph with the SAME Reader and cursor. INDEX explicitly reports no implemented canonical-child input join. This contract does not invent one or claim full child-domain coverage.

## Minimal existing-frame amendment

Append one actual method-item field to the EXISTING adopted ParagraphSourceObservation<'cursor, 'input, R> frame. Keep its existing same mutable cursor borrow, genuine remaining projection and substantive mapped-capture method pointer unchanged. Select the new field name coverage_read_input and this exact type:

for<'c, 'i, 'r> fn(&'c ControlSourceCursor<'i>, &'r Reader<R>) -> std::result::Result<Option<(&'i [u8], usize)>, crate::raw_xml::CaptureObservationFailure>.

This is one actual existing operation, not a callback registry or generic policy. No new trait, reader enum, generic parameter, function wrapper, getter implementation or public argument is added. The field is a direct function pointer to the existing substantive method. Its independent input lifetime is the actual cursor storage lifetime, not the shorter cursor/frame/Reader borrow. Only ordinary actual slice constructors can supply the selected method item for R=&[u8].

The actual slice frame literal now has four concrete fields: cursor is its SAME original mutable cursor, remaining is the existing actual slice dereference, capture is ControlSourceCursor::capture_element, and coverage_read_input is ControlSourceCursor::coverage_read_input. There is no forwarding facade and no eager invocation in that literal. The four-field frame does not gain a builder.

Plain prepared WordXmlInput callers supply None for the entire frame, exactly as the adopted parser bridge requires. They cannot supply a fake binding, expose one piece as the whole remaining input, rebuild a slice or instantiate a new getter. Ordinary unmapped slice calls also supply None. Ordinary observed slice calls with coverageNone can carry the actual method item as inert fixed data but never invoke it merely because the frame exists.

## Exact generic-body invocation

Retain the actual paragraph's five operands and existing WordParagraphReadOutput coverage state/budget channel. The existing cursor operand is already replaced by the adopted optional typed observation frame. No new paragraph/public output argument or input-borrow field is added by this amendment.

At the existing T24890 point only, copy the genuine frame.coverage_read_input function pointer and invoke it with a short immutable reborrow of the SAME frame.cursor and the SAME Reader<R>. The generic call is to a correctly R-typed function pointer, not a concrete slice method expression. No attempt is made to cast Reader<R> into Reader<&[u8]>. The actual slice constructor's method item has the required concrete Reader type. No pointer value exists on the prepared no-frame route.

The result's &'i slice outlives the temporary reborrow only because it is the existing stored input reference. Do not change the getter to return data borrowed from Reader storage or from a newly allocated Vec. End the immutable frame/cursor/Reader reborrows immediately after the call. The old mutable cursor, Reader and event processing then proceed in their original order. The local binding is borrowed, not stored in a model, owned state, row, scope export or public result.

The method remains direct and concrete for any standalone slice tests/callers. Its signature/body do not change, so their two-operand self/Reader calls need no adapter. Actual final source must enumerate the new frame literals and retain those tests exactly. The candidate exports do not supply a global final caller census.

## Guard, payment and failure equation

Preserve the complete shown initialization order, not only the callback line:

1. Destructure the existing outputs, clear actual ordinary output and set the old trim_text(false).
2. In cfg(test), execute the actual historical-plus-coverage suppression first. Preserve historical execution and make effective coverageNone.
3. If effective coverage is None, do not inspect a frame, call the getter, obtain input/position or debit new work.
4. Preserve actual prior Pending, exhausted budget, source_unavailable and missing actual root guards. Mark existing requested unavailability and do not invoke the getter.
5. Require the actual slice observation frame, corresponding to the old real cursorSome branch. If absent, preserve source_unavailable and no getter call.
6. Debit the SAME existing32 Q732 work units. Failed debit preserves remaining balance/exhaustion semantics and skips invocation.
7. Only now invoke the actual method item. Keep its exact missing-self.input BEFORE any Reader config/get_ref/buffer_position access. Caller does not precompute a position/remaining/config snapshot. This is why the direct method item is selected over a numeric getter rewrite.
8. Preserve None as source_unavailable. Preserve typed Size as earliest InvalidData Pending, with the existing defensive Allocation match retained as its candidate policy. Do not introduce a new error or early semantic Result.
9. For actual Some(input, offset), retain the same local tuple. Perform the existing separate3-unit content-start conversion/addition before marker_read.begin. Do not hide that fee inside32 or apply offset twice.

These are the actual candidate T24867-24927 operations with one typed call substitution. The getter's own D3504-3524 order remains exact. This amendment does not correct or certify other candidate code under the active independent source review.

No new registry/source/Root/identity/input/grant is created by a callback or a getter Some. Observing admission, actual root, same-source birth, accepted factories and complete old read remain their own prerequisites. Actual old Root/namespace/parser/capture/factory/registry/projection/paragraph Err continues to win over optional new metadata failure. Earliest Pending remains before unavailable on whole old success.

## Local handoff, Q753 and Q746 unchanged

The local coverage_input remains Option<(&'input [u8], usize)> obtained from the actual method. It is not added to LegacyCoverageRead, LegacyMarkerRead, row/query, WordParagraphReadOutput or any owned Source/model. The actual input owner dominates the root read and all synchronous uses. Do not extend a child buffer by copying a reference or an annotation.

The Q753 semantic marker operation already receives a nongeneric borrowed remaining/logical tuple. In final generic source, that tuple may come only from the frame's EXISTING genuine slice remaining projection when a real slice binding/coverage request exists. Its kernel/fees/cfg4/6 and actual Start/Empty timing do not change. This packet does not reopen or qualify the candidate's marker/resolver implementation. Ordinary/preparedNone performs no new snapshot, record or debit.

At the actual T26145-26162 handoff, keep the existing32 Q746 bookkeeping debit, same coverage state/budget reborrow and coverage_input.map(|(input, _)| input). Offset is not re-added to the already input-coordinate bytes/births. Keep ComplexFieldProjection's optional coverage_input and its one-operand project call. No function width, borrowed-input owner or coverage/metric request family changes.

The public wrapper's actual xml remains alive through paragraph return, disposition and its final same-input resolver at T24531-24557. The local cursor getter binding does not replace that real input or mint a child join. The public Empty-root route T24513-24524 never enters the paragraph getter initialization and is unchanged by this binding amendment. Missing child producer/input remains debt, not a fabricated empty scope or new scope identity.

## Concrete caller and cfg matrix

Actual supplied public Start-root coverage slice: construct the adopted frame using its SAME controls borrow and three actual method/projection values, including this fourth existing-method field. Keep actual observing admission, owner validation, root event and confirmation before paragraph entry. CoverageSome is its actual existing state/budget receipt.

Other existing observed slice paragraph callers: add the direct actual getter method item to their already selected frame literals, without invoking it early. Their coverageNone guards remain inert. Prior Source141 five ordinary caller recipes are documentary scope, not a fresh Source316 global caller count. Every final initializer/private/cfg caller remains a source-assessment obligation.

Actual future prepared metric: Reader<WordXmlInput> enters the selected generic grammar with no slice observation frame and coverageNone. It cannot invoke this method pointer or claim Q732/legacy-form observation. Its own actual measure/current/completion/source contract remains separate.

Production and cfg(test) use the SAME new pointer field and HRTB. It has no historical geometry type or cfg-only output. Existing LegacyFormObservation/legacy_revision_domain fields remain cfg(test), with current mixed suppression unchanged. Their broader eventual generic Reader/capture caller compatibility is still a final-union gate, not established by this one input-binding closure.

Both genuine production core/grammar reader instantiations remain required before the generic ships: actual slice and actual prepared chunks. Source316 has not implemented the generic bridge and its nine excerpts do not prove either a final union or successful lifetimes. No test double, declared function pointer or unused monomorphization supplies runtime/source acceptance.

## Costs, signatures and readiness

The existing observation frame grows from three to four actual function/reference fields. It adds fixed transient stack/layout/indirect-call costs, not a heap allocation, borrow-owning model, second ledger or new work grant. No exact padding/inlining/funding claim follows. Coverage performs exactly the existing once-per-read32 getter debit, existing3 content-start debit and existing Q746/Q753 fees. No extra debit or repeated getter is selected.

Private paragraph width5, public coverage width2, selected wrapper/read/value widths, core common4 and public2/4/4/5/6 remain unchanged. The concrete getter's signature and stored &'a input lifetime remain exactly the candidate/adopted Q732 declaration. The new pointer field is the sole callable composition amendment.

Independent normal assessment, actual final source/cfg/private/protected caller/type/borrow review, coherent source union, genuine two-R implementation and actual tests remain required. Source316 is unapplied/uncompiled/UNRUN and may need unrelated repairs from its independent source review. Source141 remains only historical F353 ordinary evidence. This packet neither adopts those code images nor grants a source lease.

F353 remains draft/pending with its formal dependency/readiness gates. In particular genuine F362 LOCAL completion is still required before formal claim, with F331/F360 source/dependency qualification as governed by the sole plan. Parser/input/capture/private bridge design is not whole-plan approval. Native/provider/funding/SemVer/full verification/formal/final remain open. No new F-ID or formal dependency is created. NORMAL END.


## Current canonical provider closure checkpoint, 2026-11-30

This checkpoint reconciles the selected provider design with Root source at `3fd73d47feeae544e7ded24a159a8db82b9292c7`. It supersedes historical statements that an experimental callable, a clean bounded contract review or the seven selected additive callables closes the complete producer surface. Status remains draft. This is factual design work, not provider approval, an implementation lease or a claim of LOCAL evidence.

The current inputs are:

| Canonical input | SHA-256 |
|---|---|
| `crates/rdocx-oxml/src/document.rs` | `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c` |
| `crates/rdocx-oxml/src/text.rs` | `558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51` |
| `crates/rdocx/src/document.rs` | `a166573a7d84cc941e104134be06debcff119e40824405c992c676090c5fe9c3` |
| `crates/rdocx/src/field.rs` | `9a7d8f62a7f60b2b9bd05ee80172ddf8ab22faf6fccf3fea8b2d5ff63e73f397` |
| `crates/rdocx/src/template.rs` | `834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6` |

The shared target recipe, retained-note composition, consuming reference rewrite, typed repeat, typed note metadata reader and story entry remain prospective selected contracts. None is inferred available from a private Tree2, Source141 or Source316 image. Current canonical `compose_sources` at lower document.rs7497 and `repeat_source` at8559 still return an ordinary `Result<ScopedWordSource>`. F-X331 and F-X360 completion does not implement this provider. F-X362 remains a genuine formal prerequisite. F-X405's approved Body/account design does not supply an implemented context carrier or discharge F-X362 LOCAL.

### Known Q560 producer coverage, still open

The following is a source-backed closure matrix for the already registered Q560. It does not register another defect or approve new API signatures. Every original F-X333 named-refusal acceptance remains mandatory, including versioned, legacy, grammar, formatter and same-input Python coverage.

| Actual boundary | Actual behavior and caller | Remaining provider obligation |
|---|---|---|
| Ordinary and retained-note composition | Lower document.rs7497 performs source assembly before its refusal guard, admission, publication reservation and materialization | Share one substantive classified core. Preserve all earlier ordinary failures, the real second writer-error query, G3/G4 preparation and one actual materialization. The selected nested compose result carries only the reached normalized-work cause |
| Actual namespace completion | Lower document.rs7673 checks membership, then refusal, closure parsing, maps, coverage and the actual declaration insertion or move. Native template.rs1113/1141/1513/1871/1993, field.rs7786 and document.rs17407/17435/44069/44188 reach it | Define a producer-classified route and propagate it through actual enclosing helpers. Do not treat either zero insertion or successful namespace closure as copied-Field credit. Preserve the actual nonzero copy charge |
| Actual paragraph formatting | Lower document.rs8236 checks and sorts children, validates source ranges and lengths, optionally composes children, parses, prepares occurrences, registers original Fields, performs final writing, admits output and closes namespaces. Native template.rs1894 calls it | Preserve the earliest reached ordinary failure and all genuine formatter errors. Carry any actual normalized-work cause from nested composition, writer and namespace completion without flattening or a public render-entry catch |
| Source readers and current-model publication | Lower document.rs6552/6955/7002/7050/7114/7167/7227/7269/7321/7395/7458 and7790/7831/7877/7926/7996 are distinct actual constructors or readers | Inventory each actual source, model and read-facts owner. Preserve pointer, membership, map, parser, writer and publication failures and partial effects. The selected note metadata reader classifies new metadata independently and does not classify the other roots by implication |
| Inner XML and final writer | Lower text.rs6399 admits actual inner XML. `NormalizedWordOutput::write` at3989 returns an I/O error at its real local/aggregate refusal, while `final_word_source` at3866 invokes the substantive serializer through the final mapped lease | Transport the cause from the actual producer decision through its real writer/conversion path. Preserve lease destruction and original partial-write behavior. Same-text formatter or ordinary I/O errors remain ordinary |
| Independent template text-copy reservation | Lower document.rs6541 first checks actual field-work refusal, then invokes the separate template-copy budget. Native template.rs246/1148/1154/1302/1599/1915/3570/3612/3674/4500 call it | Distinguish an actually reached field-work refusal from the independent text-copy budget's own error. No text-copy allowance, Field credit or named-error relabel follows merely from sharing this entry point |

`WordOperationWork::resource_refused` at text.rs4522 combines constructor, normalized-output and registry state. `writer_error` at5164 makes an actual old producer choice to replace its operand when that real guard is reached. `reserve_source_publication_copy` at4401 has its own earlier guard, original-range arithmetic and normalized reservation. These are distinct ordering points. A classifier must preserve their actual short-circuit and mutex release schedule, including the Q564 output-before-registry guard release and any real second query. A later successful lock or sticky flag at a Native catch cannot identify which earlier error won.

The current normalized writer returns the same public message that an external formatter can legitimately return. A public `OxmlError` variant, message, I/O kind, arbitrary downcast supplied by an external callback or eventual sticky state is not authority to rename that callback error. Swallowed producer errors followed by an unrelated ordinary error must also preserve the latter. No new root-level catch-all classification is selected here.

### Minimum next contract decision and implementation order

Two mechanisms are possible but neither is silently added to the approved seven-callable inventory by this checkpoint. A typed sibling entry for each required public producer can share its substantive core with the unchanged legacy entry and carry nested outcomes through Native private helpers. Alternatively, producer-local cause transport could preserve a private cause across the actual lower writer/conversion stack before a selected typed public receiver consumes it. The second mechanism requires proof that arbitrary external errors cannot forge the cause and that a handled or swallowed error cannot leak it to a later unrelated result. A side-channel Boolean, a newest-error slot or an error-message test fails that requirement. Neither option may change old public payloads or first-error priority. The exact broader signature/type/storage/consumer census and SemVer impact must be selected and independently reviewed before this matrix can be marked closed.

Continue in this order:

1. Close Q560's actual namespace, formatting, model/read/writer and independent text-copy result transport, with precise selected callable and helper signatures, earlier/later error competitors and no callback attribution shortcut. Update the final public inventory rather than keeping a false count of seven after any additions.
2. Reconcile Q1667's actual nine Native body-identity edit consumers in the sole F-X333 plan. Ordinary merged edits retain their current owner. Only the actual consumed reference rewrite receives non-Field edits separately, with no double application, General/Bytes authority or credit from the recipe alone.
3. Retain the selected Q694/Q732 real generic capture and typed getter, Q744/Q745 owner preparation, Q748 same-operation completion and Q750 later G0 scalar spending. Obtain current-source complete caller/initializer, borrow, allocation, lock and one-buffer transaction proof. A toy generic call or private prototype is insufficient.
4. After genuine F-X362 LOCAL and source ancestry qualify, perform the approved test-first provider implementation in the existing named files. Exercise real qualified and unqualified producer cases, exact demand and funding, same-owner and cross-owner competition, old-error ordering, callback lookalikes, actual first-refusal transport, quoted and entity-split target operands and once-per-actual-copy controls. Preserve the full existing RED, mutant and Native A1-A21 denominator.
5. Require a different complete contract review before approval, then independent microscope and scoped provider qualification. Update the existing HLD03/04/10/14 list to final current intent, qualify public/auto-trait/three-host SemVer and F-X321 impact, and retain the unchanged49-entry harness and full integrated riders. None of those future gates has run in this planning checkpoint.

The bounded earlier reviews remain valid only for their exact assessed contracts. Their explicit zero findings do not close this known whole-plan gap. No historical packet, source image, test outcome, contract review or formal status is rewritten by this checkpoint.


## Q560 complete typed producer outcome direction, concrete draft

INT adopts typed producer outcomes and siblings for the complete actual producer surface. The mechanism and signatures in this section are a concrete prospective draft for different independent contract review. Direction adoption does not approve this mechanism, claim implementation availability or authorize source work. This section supersedes the earlier seven-callable count and the unresolved choice between broad public siblings and unqualified private cause transport. It retains every selected original recipe, credit, producer metadata, frame, G3/G4 and demand contract. The current-source checkpoint above supplies the unchanged source identities.

### Public result and signature inventory

There are31 new public operation siblings below, in existing `rdocx_oxml::document::ScopedWordOperation<'a>`. The two independent crates can call these `pub` methods without exposing a private carrier or changing the dependency direction. The original seven selected callables remain selected, including the original typed note metadata method and typed repeat. One additional combined note metadata/work method follows the31. Total proposed additive callables are39, comprising the original seven, these31 and the combined method. The existing plain capture generic is a changed existing signature and is counted separately. No Python, WASM, new module, trait, crate or feature is added. Additive methods remain a SemVer/public-surface obligation. This larger count is intentional and must be reflected in HLD03/04/10/14 and F-X321 before approval.

For every `_with_work_outcome` sibling, outer `Err(old)` is an actual non-normalized error selected by that producer's original algorithm, with its actual payload and reached effects. `Ok(Err(old))` is an actual selected local-constructor or normalized-output refusal, carrying that producer's actual old error. `Ok(Ok(value))` is the genuine original successful value, not a substitute model, equal Source, retry or continuation. A foreign owner, invalid range, registry refusal, map/admission error, independent text-copy error or new producer metadata failure is never normalized merely because it shares a payload. The registry-versus-local/output precedence remains the real producer's original choice.

These declarations copy the existing concrete operands and lifetimes exactly. `CT_P`, `CT_Document`, `BodyContent` and `ScopedWordSource` are their actual existing lower document imports. `crate::text::Field`, accepted paths, properties, notes, comments and glossary are their existing public types. The outer `Result` remains the existing OxmlError alias. No generic outcome alias or public error type is introduced.

```rust
impl<'a> ScopedWordOperation<'a> {
    pub fn reserve_template_text_copy_with_work_outcome(&mut self, bytes: usize) -> Result<Result<()>>;

    pub fn source_model_paragraph_with_work_outcome(
            &mut self,
            paragraph: &'a CT_P,
        ) -> Result<Result<(CT_P, ScopedWordSource)>>;

    pub fn prepare_template_field_with_work_outcome(
            &mut self,
            current: &crate::text::Field,
            frozen: &'a crate::text::Field,
            normalize: bool,
        ) -> Result<Result<crate::text::Field>>;

    pub fn install_template_prepared_fields_with_work_outcome(
            &mut self,
            paragraph: &mut CT_P,
            path: &crate::text::AcceptedRunPath,
            fields: Vec<(usize, crate::text::Field)>,
            frozen: Option<&'a CT_P>,
        ) -> Result<Result<bool>>;

    pub fn prepare_template_field_from_read_with_work_outcome(
            &mut self,
            current: &crate::text::Field,
            source: &ScopedWordSource,
            normalize: bool,
        ) -> Result<Result<crate::text::Field>>;

    pub fn source_model_body_item_with_work_outcome(
            &mut self,
            frame: &CT_Document,
            item: &BodyContent,
            ancestors: &[&[(String, String)]],
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_document_with_work_outcome(
            &mut self,
            document: &CT_Document,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_document_from_read_with_work_outcome(
            &mut self,
            document: &CT_Document,
            source: &ScopedWordSource,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_body_item_from_read_with_work_outcome(
            &mut self,
            frame: &CT_Document,
            item: &BodyContent,
            source: &ScopedWordSource,
            body_index: usize,
            ancestors: &[&[(String, String)]],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_notes_with_work_outcome(
            &mut self,
            notes: &crate::footnotes::CT_Footnotes,
            endnotes: bool,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            prepare_drawing_namespaces: bool,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_comments_with_work_outcome(
            &mut self,
            comments: &crate::comments::CT_Comments,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_comments_with_work_outcome(
            &mut self,
            source: &ScopedWordSource,
        ) -> Result<Result<crate::comments::CT_Comments>>;

    pub fn source_model_comments_from_read_with_work_outcome(
            &mut self,
            comments: &crate::comments::CT_Comments,
            source: &ScopedWordSource,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_glossary_with_work_outcome(
            &mut self,
            glossary: &crate::glossary::CT_GlossaryDocument,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn declare_source_w14_on_root_with_work_outcome(
            &mut self,
            source: ScopedWordSource,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn close_source_namespaces_with_work_outcome(
            &mut self,
            source: ScopedWordSource,
            scope: &std::collections::BTreeMap<String, String>,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_document_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<CT_Document>>;

    pub fn source_paragraph_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<CT_P>>;

    pub fn source_notes_with_work_outcome(
            &mut self,
            source: &ScopedWordSource,
        ) -> Result<Result<crate::footnotes::CT_Footnotes>>;

    pub fn source_model_notes_from_read_with_work_outcome(
            &mut self,
            notes: &crate::footnotes::CT_Footnotes,
            endnotes: bool,
            source: &ScopedWordSource,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_model_note_from_read_with_work_outcome(
            &mut self,
            note: &crate::footnotes::CT_Footnote,
            endnotes: bool,
            source: &ScopedWordSource,
            note_index: usize,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn template_replaceable_texts_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<Vec<String>>>;

    pub fn replace_original_template_literals_with_work_outcome(
            &mut self,
            source: &ScopedWordSource,
            excluded: &[std::ops::Range<usize>],
            replacements: &[(&str, &str, &[&'a serde_json::Value])],
        ) -> Result<Result<(ScopedWordSource, usize, Vec<String>)>>;

    pub fn template_row_replaceable_texts_with_work_outcome(
            &mut self,
            source: &ScopedWordSource,
        ) -> Result<Result<(Vec<String>, Vec<usize>, Vec<usize>, bool)>>;

    pub fn format_paragraph_with_work_outcome(
            &mut self,
            source: ScopedWordSource,
            children: Vec<(std::ops::Range<usize>, ScopedWordSource)>,
            occurrences: &[(
                usize,
                std::ops::Range<usize>,
                &str,
                Option<&crate::properties::CT_RPr>,
                Option<&std::cell::Cell<bool>>,
                &[&'a serde_json::Value],
            )],
        ) -> Result<Result<ScopedWordSource>>;

    pub fn source_imported_field_xml_with_work_outcome(
            &mut self,
            source: &ScopedWordSource,
            owner: std::ops::Range<usize>,
            value: &str,
            escape: bool,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn rewrite_imported_source_with_work_outcome(
            &mut self,
            source: ScopedWordSource,
            edits: Vec<(std::ops::Range<usize>, ScopedWordSource)>,
        ) -> Result<Result<ScopedWordSource>>;

    pub fn paragraph_with_work_outcome(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
        ) -> Result<Result<CT_P>>;

    pub fn document_block_with_work_outcome(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
        ) -> Result<Result<CT_Document>>;

    pub fn replace_block_with_work_outcome(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            paragraph: Option<usize>,
            placeholder: &str,
            replacement: &str,
        ) -> Result<Result<(Vec<u8>, usize)>>;

    pub fn replace_block_with_literal_input_with_work_outcome(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            paragraph: Option<usize>,
            placeholder: &str,
            replacement: &str,
            delivered: &std::cell::Cell<bool>,
        ) -> Result<Result<(Vec<u8>, usize)>>;

    pub fn source_notes_with_producer_metadata_and_work_outcome(
        &mut self, source: &ScopedWordSource,
    ) -> Result<Result<(crate::footnotes::CT_Footnotes, Result<()>)>>;
}
```

The combined notes method uses precisely the selected Q433 old-note-model plus new-metadata completion. Outer ordinary old error retains the actual Native zero-text-check/Default fallback. The middle error is the genuine reached normalized-work failure and has no returned note model. On actual old success, the same returned notes accompany the inner metadata completion, with its selected Allocation/Size and joined-owner priority. A new metadata failure never takes the old malformed-notes fallback. The existing selected `source_notes_with_producer_metadata` retains its signature, flattens the work channel into its old outer error, and preserves the original Q433 contract. Ordinary `source_notes` retains its signature and actual old result. No factory is called twice and no facts are installed on an unreached or failed old read.

The31 siblings include the independent text-copy entry because its actual FIRST field-work guard can select a normalized refusal. Its actual second `template_copy_work.reserve(bytes)` error remains outer ordinary error, even when an earlier field flag changes later. The separate budget, delivery flags, callback admission and allowance do not move or merge. In particular text-copy exhaustion does not receive the F333 normalized Field reason.

`compose_sources_with_retained_note_fields(..., None)` is the typed ordinary composition route, so another `compose_sources_with_work_outcome` adds no needed consumer. The existing selected typed repeat is the repeat route. Legacy compose/repeat flatten the same substantive producer cores. The reference rewrite retains its selected consuming signature and inner classification. Story entry and both pure reference recipe functions remain unchanged. The recipe emits no normalized classification or authority.

### Complete public operation disposition

The remaining public methods in the canonical operation do not get outcome siblings:

| Existing public operation | Actual disposition |
|---|---|
| `new`, `with_inputs`, `with_template_inputs`, `with_template_word_inputs` at lower document.rs6230/6263/6288/6301 | Preserve actual construction/enrollment/admission failures. They do not run a reached normalized publication producer. No new producer frame, getter, Source/current grant or final outcome is inferred from successful enrollment |
| `template_datum_key`, `template_datum_index` at6450/6465 | Preserve actual checked membership and selection, with no copied output or normalization cause |
| `template_scalar_input_bytes`, `register_template_callback_input` at6494/6515 | Preserve their separate template input/allowance/delivery behavior and actual ordinary errors. Successful external callback text is admitted only at its existing location. A callback error is never admitted or rewritten |
| `source_part`, `source` at6609/6634 | Preserve original part/range selection, `prepare_part` at8639, capture and namespace envelopes and exact Source/map construction. These are independent ingress/capture/namespace policies, not normalized output refusal or retained Field credit |
| `source_current_word_record` at7458 | Preserve actual frozen physical membership, range, admission, arithmetic and owned copy. Its admission error is ordinary and its Source does not create original or current input |
| `finish_source` at8625 | Preserve membership and consuming move. It does not reserve normalized publication output and cannot manufacture a work refusal |

The31 new roots cover every other fallible public operation in this impl, including the previously omitted field preparation/installation, root-w14 declaration, literal replacement and row/wrapper routes. `document_block_with_work_outcome` preserves its actual false-original-w branch into the ordinary independent document parser. That branch's own admission/parser failure stays ordinary. Only actual work performed by the same scoped operation or an expressly selected scoped producer carries its normalized channel. `paragraph_with_work_outcome` preserves source preparation before the actual classified paragraph read. `replace_block` retains its actual local delivery Cell and one invocation of the literal implementation.

### Concrete private producer cores

Use the existing prospective `pub(crate) SourceCopyFailure` in text.rs, with `NormalizedWork(OxmlError)` and `Other(OxmlError)`, and the selected `PublicationRefusal` NormalizedWork/Registry distinction. No new public error carrier is needed. The following exact private core declarations implement the31 public sibling and ordinary-method pairs. Each core contains the actual original substantive body, not a forwarding layer. Both actual ordinary and scoped consumers invoke that same body. Ordinary public entries flatten the private result, typed entries separate the two variants. Do not duplicate the parser, serializer, materialization, reservation or callback to construct another outcome.

```rust
impl<'a> ScopedWordOperation<'a> {
    pub(crate) fn reserve_template_text_copy_classified(&mut self, bytes: usize) -> std::result::Result<(), crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_paragraph_classified(
            &mut self,
            paragraph: &'a CT_P,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<(CT_P, ScopedWordSource), crate::text::SourceCopyFailure>;

    pub(crate) fn prepare_template_field_classified(
            &mut self,
            current: &crate::text::Field,
            frozen: &'a crate::text::Field,
            normalize: bool,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<crate::text::Field, crate::text::SourceCopyFailure>;

    pub(crate) fn install_template_prepared_fields_classified(
            &mut self,
            paragraph: &mut CT_P,
            path: &crate::text::AcceptedRunPath,
            fields: Vec<(usize, crate::text::Field)>,
            frozen: Option<&'a CT_P>,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<bool, crate::text::SourceCopyFailure>;

    pub(crate) fn prepare_template_field_from_read_classified(
            &mut self,
            current: &crate::text::Field,
            source: &ScopedWordSource,
            normalize: bool,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<crate::text::Field, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_body_item_classified(
            &mut self,
            frame: &CT_Document,
            item: &BodyContent,
            ancestors: &[&[(String, String)]],
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_document_classified(
            &mut self,
            document: &CT_Document,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_document_from_read_classified(
            &mut self,
            document: &CT_Document,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_body_item_from_read_classified(
            &mut self,
            frame: &CT_Document,
            item: &BodyContent,
            source: &ScopedWordSource,
            body_index: usize,
            ancestors: &[&[(String, String)]],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_notes_classified(
            &mut self,
            notes: &crate::footnotes::CT_Footnotes,
            endnotes: bool,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            prepare_drawing_namespaces: bool,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_comments_classified(
            &mut self,
            comments: &crate::comments::CT_Comments,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_comments_classified(
            &mut self,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<crate::comments::CT_Comments, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_comments_from_read_classified(
            &mut self,
            comments: &crate::comments::CT_Comments,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_glossary_classified(
            &mut self,
            glossary: &crate::glossary::CT_GlossaryDocument,
            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],
            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],
            raw_origins: &[(&[u8], &'a [u8])],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn declare_source_w14_on_root_classified(
            &mut self,
            source: ScopedWordSource,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn close_source_namespaces_classified(
            &mut self,
            source: ScopedWordSource,
            scope: &std::collections::BTreeMap<String, String>,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_document_classified(&mut self, source: &ScopedWordSource, output: crate::text::OutputOutcomeMode) -> std::result::Result<CT_Document, crate::text::SourceCopyFailure>;

    pub(crate) fn source_paragraph_classified(&mut self, source: &ScopedWordSource, output: crate::text::OutputOutcomeMode) -> std::result::Result<CT_P, crate::text::SourceCopyFailure>;

    pub(crate) fn source_notes_classified(
            &mut self,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
            metadata_failure: Option<&mut Option<crate::text::ProducerMetadataFailure>>,
        ) -> std::result::Result<crate::footnotes::CT_Footnotes, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_notes_from_read_classified(
            &mut self,
            notes: &crate::footnotes::CT_Footnotes,
            endnotes: bool,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_model_note_from_read_classified(
            &mut self,
            note: &crate::footnotes::CT_Footnote,
            endnotes: bool,
            source: &ScopedWordSource,
            note_index: usize,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn template_replaceable_texts_classified(&mut self, source: &ScopedWordSource, output: crate::text::OutputOutcomeMode) -> std::result::Result<Vec<String>, crate::text::SourceCopyFailure>;

    pub(crate) fn replace_original_template_literals_classified(
            &mut self,
            source: &ScopedWordSource,
            excluded: &[std::ops::Range<usize>],
            replacements: &[(&str, &str, &[&'a serde_json::Value])],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<(ScopedWordSource, usize, Vec<String>), crate::text::SourceCopyFailure>;

    pub(crate) fn template_row_replaceable_texts_classified(
            &mut self,
            source: &ScopedWordSource,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<(Vec<String>, Vec<usize>, Vec<usize>, bool), crate::text::SourceCopyFailure>;

    pub(crate) fn format_paragraph_classified(
            &mut self,
            source: ScopedWordSource,
            children: Vec<(std::ops::Range<usize>, ScopedWordSource)>,
            occurrences: &[(
                usize,
                std::ops::Range<usize>,
                &str,
                Option<&crate::properties::CT_RPr>,
                Option<&std::cell::Cell<bool>>,
                &[&'a serde_json::Value],
            )],
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn source_imported_field_xml_classified(
            &mut self,
            source: &ScopedWordSource,
            owner: std::ops::Range<usize>,
            value: &str,
            escape: bool,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn rewrite_imported_source_classified(
            &mut self,
            source: ScopedWordSource,
            edits: Vec<(std::ops::Range<usize>, ScopedWordSource)>,
        ) -> std::result::Result<ScopedWordSource, crate::text::SourceCopyFailure>;

    pub(crate) fn paragraph_classified(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<CT_P, crate::text::SourceCopyFailure>;

    pub(crate) fn document_block_classified(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<CT_Document, crate::text::SourceCopyFailure>;

    pub(crate) fn replace_block_classified(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            paragraph: Option<usize>,
            placeholder: &str,
            replacement: &str,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<(Vec<u8>, usize), crate::text::SourceCopyFailure>;

    pub(crate) fn replace_block_with_literal_input_classified(
            &mut self,
            range: std::ops::Range<usize>,
            scope: &std::collections::BTreeMap<String, String>,
            paragraph: Option<usize>,
            placeholder: &str,
            replacement: &str,
            delivered: &std::cell::Cell<bool>,
            output: crate::text::OutputOutcomeMode,
        ) -> std::result::Result<(Vec<u8>, usize), crate::text::SourceCopyFailure>;

}
```

The actual note read and metadata staging are one substantive `source_notes_classified` core. The ordinary and work-only note adapters pass metadata_failure=None. The two metadata adapters pass Some pointing to their actual local Option<ProducerMetadataFailure>, initialized None, and after genuine old success return the SAME notes with the selected metadata completion. The actual old factory stages any reached new metadata failure into that supplied slot under the selected joined-owner/Size rules. It never infers a producer Read from None alone. An old error discards that local completion and retains its own actual error/partial effects. This exact optional borrow is non-owning and synchronous. The old reader and its ordinary path perform no new producer-metadata allocation or extra read. There is no extra forwarding-only private notes layer, ambient observation state or ownership grant.

For source construction, return each genuine old value or Source only after exactly the original checks, admitted inputs, owner registrations, clone/normalization, writer, output admission and read-facts installation succeed. Owning the typed result never renews admission, registers generated bytes as original input, adds Field demand credit or converts unqualified Source into qualified Source. Every copy retains its existing source/current/generation distinctions and bounds. The selected G3/G4 pending transaction and old-only continuation still apply before result construction. An old failure wins at its actual point and no complete value is fabricated for the metadata channel.


### Private writer and nested helper error transport

Select explicit typed errors throughout each substantive producer stack. `SourceCopyFailure` is crate-private and available to existing document/text and the actual lower serializer modules. Its `From<OxmlError>` produces `Other` only. Do not add a broad From implementation that guesses normalization from OxmlError, an I/O kind, message or existing refusal flag. A producer branch constructs `NormalizedWork` itself at the exact reached reservation/constructor decision. Registry and independent-budget branches construct `Other`. Actual `writer_error` sites get a substantive classified counterpart which repeats the same real guard decision, with its old lazy evaluation, guard release and actual replacement payload. It does not classify an arbitrary earlier error using a new later query. The selected first refusal gate retains its first cause while the old second writer_error query still runs and selects its actual payload.

Private root cores that can construct or forward a nested normalization writer take explicit `OutputOutcomeMode`. Pure copy/reservation cores omit it, as their exact declarations above show. This is a two-value enum `Legacy` and `Classified` in existing text.rs. It controls only the representation of an actual normalized sink failure, never funding, admission, event routing, pointer validation, source provenance or a refusal decision. The ordinary root adapter passes Legacy. The typed public sibling passes Classified. Nested substantive cores forward the same explicit operand. It is not a mutable ambient operation field, a callback, token, current-story scope, budget or evidence of eligibility. Existing protected parser/capture signatures and their selected widths stay unchanged. Where such an entry needs a classified implementation, its unchanged old entry flattens a separately named substantive private core with its existing operands and explicit output mode. Do not add the mode to protected public reader or generic capture signatures.

The existing private `NormalizedWordOutput` receives one stored `output_outcome: OutputOutcomeMode` field. This supersedes the older zero-new-stored-fields claim only for this concrete writer transport. The field holds no error, history, identity or sticky cause. Its sole read is at the actual already-reached refusal branch of `Write::write`, before that failure returns. Legacy emits the exact old `std::io::Error` directly. Classified creates that same actual old error first, then wraps it in a private non-public `NormalizedWriteRefusal` transport for the unavoidable std::io::Write boundary. A bare bool is never consulted at a consumer to decide whether an arbitrary error was normalized.

The private marker has exactly `old: std::sync::Arc<std::io::Error>`. It implements the existing standard Debug, Display and Error traits, with Display delegating to that actual old error. No new trait is defined. The real quick_xml I/O conversion wraps the returned marker in its ordinary Arc. At the immediate typed serializer conversion, the actual private marker is recognized by concrete type, and the classified failure owns the original old Arc within `OxmlError::Xml(quick_xml::Error::Io(old_arc))`, or the original Io variant if that is the actual old conversion at the site. No new public OxmlError variant, allocated text sentinel, marker string or public marker constructor exists. Preserve the original old variant and exact wrapper shape at each actual conversion. The original old error is not synthesized from Display text. Ordinary nonmarker writer errors remain exactly Other. All fallible XML event writes and writes of raw/escaped bytes in the classified stack perform that typed conversion before any old match/catch inspects the error. No marker may flow through an ordinary OxmlError-only helper or public return and then be rediscovered at a public root.

The marker is created only by that actual Classified normalized sink. There is no external callback inside lower serialization that can obtain or return it. Both public ordinary and public typed adapters remove private transport before returning. A callback can construct any public Native/Oxml/Io error and can replay an error previously returned to it, but receives no private marker in either API and cannot make one. No operation serial, allocation address, arbitrary downcast provided by a callback, latest error slot or process-wide registry is used as proof. A swallowed private producer error is destroyed by its actual old catch and cannot tag a later unrelated error. An ordinary custom generic writer returning any nonmarker I/O error remains ordinary.

The precise central private declarations are:

```rust
pub(crate) enum OutputOutcomeMode { Legacy, Classified }

struct NormalizedWriteRefusal {
    old: std::sync::Arc<std::io::Error>,
}

impl SourceCopyFailure {
    pub(crate) fn from_xml_write(error: quick_xml::Error) -> Self;
    pub(crate) fn from_io_write(error: std::io::Error) -> Self;
    pub(crate) fn into_old_error(self) -> OxmlError;
}

impl WordOperationWork {
    pub(crate) fn publication_refusal(&self) -> Option<PublicationRefusal>;
    pub(crate) fn writer_error_classified(
        &self, error: SourceCopyFailure,
    ) -> SourceCopyFailure;
    pub(crate) fn reserve_source_publication_copy_classified(
        &mut self,
        map: &crate::document::WordSourceMap,
        fields: &[std::ops::Range<usize>],
        bytes: usize,
    ) -> std::result::Result<(), SourceCopyFailure>;
    pub(crate) fn reserve_publication_copy_classified(
        &self, bytes: usize,
    ) -> std::result::Result<(), SourceCopyFailure>;
    fn reserve_inner_xml_classified(
        &self, bytes: usize,
    ) -> std::result::Result<bool, SourceCopyFailure>;
    pub(crate) fn produce_imported_xml_classified(
        &self, value: &str, escape: bool, field: bool,
    ) -> std::result::Result<Vec<u8>, SourceCopyFailure>;
    pub(crate) fn normalized_output_classified(
        &self, local_limit: Option<usize>, output: OutputOutcomeMode,
    ) -> NormalizedWordOutput;
    pub(crate) fn model_source_output_classified(
        &self, output: OutputOutcomeMode,
    ) -> NormalizedWordOutput;
}

impl FieldXmlEmission {
    pub(crate) fn reserve_inner_xml_classified(
        &self, bytes: usize,
    ) -> std::result::Result<bool, SourceCopyFailure>;
}

pub(crate) fn final_word_source_classified(
    block: FinalWordBlock<'_>,
    work: &mut WordOperationWork,
    output: OutputOutcomeMode,
) -> std::result::Result<
    (Vec<u8>, crate::document::WordSourceMap, Vec<TemplateWordEvent>),
    SourceCopyFailure,
>;

pub(crate) fn write_final_word_block_classified<W: std::io::Write>(
    block: FinalWordBlock<'_>, writer: &mut Writer<W>,
    work: &mut WordOperationWork, output: OutputOutcomeMode,
) -> std::result::Result<(), SourceCopyFailure>;
```

`from_xml_write` recognizes only the real quick_xml Io arm's private marker, while `from_io_write` recognizes only the direct Io marker. Other variants retain the original object. Both perform real conversion, not classification by a forwarded flag. `into_old_error` returns the actual contained old error for both enum variants. Constructor/coverage/range arithmetic still uses explicit ordinary conversions at its old question-mark point, including WordSourceFailure to OxmlError before Other. Both real existing Writer<Vec<u8>> and Writer<NormalizedWordOutput> justify the retained generic writer. No additional generic parameter, generic failure type or output trait is introduced.

The two output constructors contain the original sink initialization, with only the explicit enum field added. They must not be forwarding-only wrappers around a second unchanged constructor. Move the substantive constructor into the selected core and have old callers choose Legacy. Similarly the classified reservation contains its original substantive lock/debit/union body and the old entry flattens it. Existing lease constructions and destruction remain at their literal positions. Every return, including ordinary error and new work-channel error, drops final-mapped, final-validation, prepaid, field-publication, new-field, retained-revision and mapped-transport leases exactly as before. No lock is held across a new error conversion or allocation.

### Actual lower caller migration and scope

The lower source change scope expands from the earlier nine-file parser/frame selection to the existing serializer and real optional-wrapper consumers required by the complete outcome path. In addition to the named nine files, existing table.rs, footnotes.rs and comments.rs are permitted only for substantive classified serializer/parser propagation and actual adapters. Existing core error.rs is not changed. No new module or file is selected. This expansion and the31 public roots are review subjects, not an implicit shipping implementation lease.

At text.rs958/967/1288/1423/1657/1745, the existing real namespace/event copy helpers must preserve typed reservation failures instead of flattening before their classified parent. The same applies to actual FieldXmlEmission helpers at5595/5717/5799/5823/5847/5879/5903/5927/5950/5977/6001/6032/6073/6096/6178/6215/6228/6298/6358/6387/6451, actual cached/new Field writers at22980/24855/24897, projected result writers at18070/28674/29109/29291/31286 and scalar/raw emission at31401/31405/31554/31885/31919/32072. Document raw writer reservations at14067/14084/14096/14141 and revision.rs1373 are part of the same actual pipeline. These old debit locations do not move or run twice.

The selected private return transformation is exact: each substantive helper on these real producer-to-root paths gets a `_classified` core with the same original concrete operands/lifetimes and return value T, plus explicit OutputOutcomeMode only where it constructs or forwards a nested normalization writer, returning `std::result::Result<T, crate::text::SourceCopyFailure>`. Its existing ordinary entry keeps its exact signature and flattens at its actual ordinary boundary. Existing generic parameters remain exactly those of the original function. Calls within the classified path select the substantive classified callee and use typed question marks. `Err(OxmlError)` literals and conversions become Other at the same original point. Actual normalized refusal assignments construct NormalizedWork at that same point. Successful Option/false/empty values remain genuine old successes. This is a fixed error-type/call migration rule over the pinned actual source, not permission to invent providers or new helper operands. An actual function where this rule cannot retain its old algorithm is a source-qualification stop, not permission to flatten and infer later.

Preserve the actual error-selection sites, particularly text.rs12584/21066/30627 writer_error replacements, wrapper_resource_failure at17874, placeholder.rs3281 and content_control.rs1809. Their classified counterparts reproduce the actual original guard/match and old fallback choice. A catch that ignored every old error still ignores the corresponding complete private error, unless an explicitly selected Native consumer boundary changes that result. An actual match that separately examined a public old variant examines the contained actual old error before making the same branch choice. It then preserves that selected error's existing classification only if that exact error is returned. It does not borrow a tag from another failure. No global conversion, Try implementation, new trait, generic callback adapter, new recursion or whole-XML reparse is selected.

This exact source transformation and all old adapters must be expanded into an actual complete final function/caller/initializer inventory and independently checked before source freeze. The pinned location set is the initial reached producer inventory, not a claim that literal line numbers constitute every enclosing caller. In particular typed parser, nested revision/control/drawing/ruby and notes/comments/table callers must not escape through an Oxml-only helper. The full source/static/type/borrow/old-result tests remain qualification, not private prototype evidence or a waived provider gate.


### Native typed consumer and legacy dispositions

Keep the new lower result tagged across any shared Native helper until the actual template policy owner is reached. Select one crate-private enum in existing Native document.rs, accessible to field.rs and template.rs:

```rust
pub(crate) enum NativeProducerFailure {
    Ordinary(crate::Error),
    NormalizedWork(rdocx_oxml::OxmlError),
}
```

This is error transport, not a public Error variant, binding, framework, Source carrier or grant. Conversion from arbitrary Native/Oxml errors creates Ordinary only. A `NormalizedWork` variant is constructed solely from the inner failure of a selected lower typed producer. Its payload is the genuine actual old error, never a callback-supplied Native error. Public non-template Native methods flatten it back to `crate::Error::Oxml(old)`. Public render roots and their actual selected physical-story owners map only this variant to the exact F333 historical `invalid template: a rendered field needs more work than the template admitted` reason. F336 applies the existing selected actual-part suffix only where its actual checked related owner exists. No suffix or credit comes from a filename or optional part name alone.

At each shared helper below, put the substantive existing algorithm into a private `_with_producer_outcome` body. Its parameters, receiver, lifetimes and existing generics are exactly unchanged from its cited current declaration. Its existing Result<T> return becomes `std::result::Result<T, NativeProducerFailure>`. This exact return transformation includes the original successful T, not a nested model substitute. Its existing ordinary adapter keeps its old signature and flattens once. Template parents call the typed body and propagate the actual private enum. Any non-template parent calls the ordinary adapter. Actual old matches/fallbacks inspect the contained old error and make their original choice before returning a selected failure or genuine success. Do not flatten in the middle and tag the resulting Native Error later.

The following current call-site inventory covers actual method names in the three F333 Native source files, before their large test banks. Each row is a concrete helper/call disposition and retains every listed original producer order. It is not an instruction to migrate unrelated same-named model methods or cfg(test) test helpers. Actual source typing must confirm each receiver is the real ScopedWordOperation before editing. Where the same substantive helper is reachable from both template and ordinary paths, the two entries above share its algorithm. Where it is template-only, preserve the existing signature at its public boundary and select the typed private body internally. Direct pure recipe users keep the Q1667 disposition, not a work-error channel.

| Current helper and existing source file | Actual operation calls, in existing order | Selected disposition |
|---|---|---|
| `namespace_replay_copy`, `crates/rdocx/src/document.rs` | `repeat_source` at5484 | Typed body for template owner, ordinary adapter for other callers |
| `replay_nested_namespace_declarations_in`, `crates/rdocx/src/document.rs` | `compose_sources` at6070, `compose_sources` at6156, `repeat_source` at6157 | Typed body for template owner, ordinary adapter for other callers |
| `apply_borrowed_template_source_edits`, `crates/rdocx/src/document.rs` | `compose_sources` at8485 | Typed body for template owner, ordinary adapter for other callers |
| `read_document`, `crates/rdocx/src/document.rs` | `source_document` at12194 | Typed body for template owner, ordinary adapter for other callers |
| `document_source`, `crates/rdocx/src/document.rs` | `source_model_document_from_read` at12326, `source_model_document` at12333 | Typed body for template owner, ordinary adapter for other callers |
| `serialize_in`, `crates/rdocx/src/document.rs` | `source_model_body_item_from_read` at12822, `repeat_source` at12829, `source_model_body_item` at12840, `repeat_source` at12850, `repeat_source` at12906 | Typed body for template owner, ordinary adapter for other callers |
| `assemble_in`, `crates/rdocx/src/document.rs` | `compose_sources` at12965, `declare_source_w14_on_root` at12966, `repeat_source` at12967, `repeat_source` at13012 | Typed body for template owner, ordinary adapter for other callers |
| `package_authoritative_body_source`, `crates/rdocx/src/document.rs` | `compose_sources` at17400, `compose_sources` at17406, `close_source_namespaces` at17407, `compose_sources` at17410, `compose_sources` at17434, `close_source_namespaces` at17435, `compose_sources` at17437, `compose_sources` at17447 | Typed body for template owner, ordinary adapter for other callers |
| `set_story_source_xml_in`, `crates/rdocx/src/document.rs` | `declare_source_w14_on_root` at19094, `repeat_source` at19095, `source_comments` at19195, `source_notes` at19225 | Typed body for template owner, ordinary adapter for other callers |
| `serialized_note_fragment_in`, `crates/rdocx/src/document.rs` | `source_model_note_from_read` at19464, `source_model_notes` at19483, `compose_sources` at19499, `close_source_namespaces` at19503 | Typed body for template owner, ordinary adapter for other callers |
| `append_story_sources_to_root`, `crates/rdocx/src/document.rs` | `compose_sources` at19749 | Typed body for template owner, ordinary adapter for other callers |
| `append_generated_note_sources_to_root`, `crates/rdocx/src/document.rs` | `compose_sources` at19990 | Typed body for template owner, ordinary adapter for other callers |
| `paired_text_box_projection`, `crates/rdocx/src/document.rs` | `document_block` at20557 | Typed body for template owner, ordinary adapter for other callers |
| `copy_template_source_range`, `crates/rdocx/src/document.rs` | `compose_sources` at20789 | Typed body for template owner, ordinary adapter for other callers |
| `retain_template_source_range`, `crates/rdocx/src/document.rs` | `compose_sources` at20804 | Typed body for template owner, ordinary adapter for other callers |
| `prepare_template_source_programs_in`, `crates/rdocx/src/document.rs` | `compose_sources` at21022, `close_source_namespaces` at21024 | Typed body for template owner, ordinary adapter for other callers |
| `paired_scoped_edits`, `crates/rdocx/src/document.rs` | `replace_block_with_literal_input` at21418 | Typed body for template owner, ordinary adapter for other callers |
| `canonicalize_all_drawing_ids`, `crates/rdocx/src/document.rs` | `repeat_source` at31340 | Typed body for template owner, ordinary adapter for other callers |
| `canonicalize_related_story_relationships`, `crates/rdocx/src/document.rs` | `repeat_source` at31781 | Typed body for template owner, ordinary adapter for other callers |
| `from_package_reusing`, `crates/rdocx/src/document.rs` | `source_document` at32244, `source_notes` at32436, `reserve_template_text_copy` at32439, `source_comments` at32467 | Explicit scoped-note/metadata completion, preserve actual ordinary fallback |
| `prepare_current_field_models`, `crates/rdocx/src/document.rs` | `prepare_template_field_from_read` at32975, `prepare_template_field` at32981, `install_template_prepared_fields` at33007 | Typed body for template owner, ordinary adapter for other callers |
| `serialized_main_part_with_scans`, `crates/rdocx/src/document.rs` | `repeat_source` at33747 | Typed body for template owner, ordinary adapter for other callers |
| `canonical_source_in`, `crates/rdocx/src/document.rs` | `repeat_source` at33792 | Typed body for template owner, ordinary adapter for other callers |
| `flush_dirty_related_story_models_in`, `crates/rdocx/src/document.rs` | `source_notes` at35050, `repeat_source` at35078, `repeat_source` at35099, `source_model_notes` at35123, `repeat_source` at35131, `source_model_comments_from_read` at35168, `source_model_comments` at35174, `repeat_source` at35181 | Typed body for template owner, ordinary adapter for other callers |
| `refresh_related_story_caches_in`, `crates/rdocx/src/document.rs` | `source_notes` at35499, `source_comments` at35517 | Typed body for template owner, ordinary adapter for other callers |
| `project_fragment_part_source`, `crates/rdocx/src/document.rs` | `compose_sources` at36611, `repeat_source` at36620 | Typed body for template owner, ordinary adapter for other callers |
| `omit_glossary_selected_body_comments_in`, `crates/rdocx/src/document.rs` | `compose_sources` at44064, `close_source_namespaces` at44069, `compose_sources` at44108, `repeat_source` at44117 | Typed body for template owner, ordinary adapter for other callers |
| `omit_glossary_fragment_note_comments_in`, `crates/rdocx/src/document.rs` | `compose_sources` at44183, `close_source_namespaces` at44188, `compose_sources` at44192, `repeat_source` at44201 | Typed body for template owner, ordinary adapter for other callers |
| `fragment_note_dependency_in`, `crates/rdocx/src/document.rs` | `compose_sources` at44250, `close_source_namespaces` at44251, `repeat_source` at44252 | Typed body for template owner, ordinary adapter for other callers |
| `ensure_fragment_note_part_staged_in`, `crates/rdocx/src/document.rs` | `source_model_notes` at44404, `repeat_source` at44412 | Typed body for template owner, ordinary adapter for other callers |
| `publish_fragment_note_staged_in`, `crates/rdocx/src/document.rs` | `compose_sources` at44490, `source_notes` at44499, `repeat_source` at44504 | Typed body for template owner, ordinary adapter for other callers |
| `replace_scoped_candidate`, `crates/rdocx/src/document.rs` | `replace_block_with_literal_input` at55462 | Typed body for template owner, ordinary adapter for other callers |
| `template_note_identities`, `crates/rdocx/src/document.rs` | `source_notes` at56214 | Typed body for template owner, ordinary adapter for other callers |
| `template_fragment_program_from_source`, `crates/rdocx/src/document.rs` | `close_source_namespaces` at56288, `compose_sources` at56291 | Typed body for template owner, ordinary adapter for other callers |
| `template_require_cell_source`, `crates/rdocx/src/document.rs` | `repeat_source` at56320, `close_source_namespaces` at56338, `compose_sources` at56345 | Typed body for template owner, ordinary adapter for other callers |
| `template_publish_program_source`, `crates/rdocx/src/document.rs` | `compose_sources` at56412, `repeat_source` at56417 | Typed body for template owner, ordinary adapter for other callers |
| `template_import_repeated_blocks`, `crates/rdocx/src/document.rs` | `compose_sources` at56608, `close_source_namespaces` at56615, `repeat_source` at56668, `source_model_comments` at56801, `repeat_source` at56824 | Typed body for template owner, ordinary adapter for other callers |
| `template_publish_scalar_source`, `crates/rdocx/src/document.rs` | `repeat_source` at57031 | Typed body for template owner, ordinary adapter for other callers |
| `apply_fragment_xml_edits`, `crates/rdocx/src/field.rs` | `compose_sources` at5838, `repeat_source` at5846 | Typed body for template owner, ordinary adapter for other callers |
| `import_fragment_content_with_state`, `crates/rdocx/src/field.rs` | `repeat_source` at6356, `source_notes` at6683, `source_notes` at6707, `repeat_source` at7336, `source_notes` at7734, `compose_sources` at7778, `close_source_namespaces` at7786, `repeat_source` at7788, `repeat_source` at8240, `compose_sources` at8497, `repeat_source` at9355, `source_model_comments` at9485, `source_comments` at9521, `source_model_comments` at9577, `repeat_source` at9668 | Typed body for template owner, ordinary adapter for other callers |
| `remap_fragment_style_collisions`, `crates/rdocx/src/field.rs` | `repeat_source` at10908 | Typed body for template owner, ordinary adapter for other callers |
| `remap_fragment_companion`, `crates/rdocx/src/field.rs` | `compose_sources` at11789, `compose_sources` at11806, `repeat_source` at11812 | Typed body for template owner, ordinary adapter for other callers |
| `fragment_selected_dependency_owners`, `crates/rdocx/src/field.rs` | `source_notes` at12047 | Typed body for template owner, ordinary adapter for other callers |
| `patch_bookmark_source`, `crates/rdocx/src/field.rs` | `compose_sources` at21524 | Typed body for template owner, ordinary adapter for other callers |
| `reserve`, `crates/rdocx/src/template.rs` | `reserve_template_text_copy` at246 | Template typed propagation, callback errors remain Ordinary |
| `parse_program`, `crates/rdocx/src/template.rs` | `compose_sources` at1112, `close_source_namespaces` at1113, `template_replaceable_texts` at1114, `compose_sources` at1140, `close_source_namespaces` at1141, `template_row_replaceable_texts` at1143, `reserve_template_text_copy` at1148, `reserve_template_text_copy` at1154 | Template typed propagation, callback errors remain Ordinary |
| `evaluate_program_blocks`, `crates/rdocx/src/template.rs` | `reserve_template_text_copy` at1302 | Template typed propagation, callback errors remain Ordinary |
| `validate_program_numbering`, `crates/rdocx/src/template.rs` | `compose_sources` at1508, `close_source_namespaces` at1513, `source_paragraph` at1514 | Template typed propagation, callback errors remain Ordinary |
| `format_program_execution`, `crates/rdocx/src/template.rs` | `reserve_template_text_copy` at1599 | Template typed propagation, callback errors remain Ordinary |
| `replay_program_blocks`, `crates/rdocx/src/template.rs` | `compose_sources` at1750, `compose_sources` at1789, `compose_sources` at1857, `close_source_namespaces` at1871, `format_paragraph` at1894, `reserve_template_text_copy` at1915, `compose_sources` at1941, `compose_sources` at1978, `compose_sources` at1984, `close_source_namespaces` at1993, `compose_sources` at2002, `repeat_source` at2030, `compose_sources` at2083, `compose_sources` at2100, `compose_sources` at2141 | Template typed propagation, callback errors remain Ordinary |
| `restore_paired_copy_root`, `crates/rdocx/src/template.rs` | `compose_sources` at2164 | Template typed propagation, callback errors remain Ordinary |
| `replay_program`, `crates/rdocx/src/template.rs` | `repeat_source` at2226, `compose_sources` at2271 | Template typed propagation, callback errors remain Ordinary |
| `exclusions`, `crates/rdocx/src/template.rs` | `replace_original_template_literals` at2632, `replace_original_template_literals` at2691, `repeat_source` at2693 | Template typed propagation, callback errors remain Ordinary |
| `evaluate_expression`, `crates/rdocx/src/template.rs` | `reserve_template_text_copy` at3570, `reserve_template_text_copy` at3612, `reserve_template_text_copy` at3674 | Template typed propagation, callback errors remain Ordinary |
| `scalar_text`, `crates/rdocx/src/template.rs` | `reserve_template_text_copy` at4500 | Template typed propagation, callback errors remain Ordinary |


The inventory includes importer/first-note/shared factory routes and legacy source/replay/canonicalization owners, rather than assuming only the final public render catches matter. Current unrelated `restart_numbering` paragraph access at document.rs49208 stays ordinary. Existing differential/model paragraph APIs and all test banks also stay ordinary unless their concrete test intentionally exercises a new typed entry. The canonical source call list and cfg-expanded final caller census, including indirect nested local functions and any public methods outside these three files, must agree at source freeze. A syntactic same-name match is not receiver or Source proof.

At document.rs32436 the scoped note factory's actual old Err branch runs a zero-text reservation before Default. Retain that exact reservation and its old winning error for the old/ordinary note channel. The new combined producer metadata/work entry separates actual normalized refusal before deciding the selected F333 consumer outcome. The independently named text-copy error at that zero reservation remains ordinary. On old success install the SAME notes and metadata completion before any successful return. On old ordinary failure keep the old zero-text check and fallback, and do not fabricate a successful producer Read or a note-source binding. New metadata never enters that fallback. This is the selected consumer distinction, not a change to the ordinary note reader's public Result.

All external formatter callbacks still execute at their exact actual Native location, frequency and order. A callback error is Ordinary immediately, including identical InvalidValue, Io(Other), Io(OutOfMemory), XML-I/O and historical template-error payloads. If it occurs before a producer, no producer runs to supply a tag. If it occurs after an earlier successful producer, success is not a retained tag. If a real producer error is intentionally caught by an old fallback and a later callback fails, the later callback remains Ordinary. No `NativeProducerFailure` escapes a public Native or Python boundary.

### Outcome work and genuine discriminators

The larger public/private error surface does not authorize more source materialization, XML parsing, metadata repair scans, callback calls, publication, pending replay or getters. Successful Legacy output has no marker allocation and no new error probe. Its only new sink storage is the explicit outcome enum. Successful Classified output also allocates no error marker. At a genuine Classified normalized writer failure, the actual old error, its Arc and the marker's unavoidable I/O envelope have real bounded error-path allocation and drop costs. Enumerate and measure their actual capacities and allocation bytes under the selected work/probe contract. They are failure transport only and grant zero work. No clone of whole XML, Source, model, Field collection or original registry is added. No fallible metadata work follows G4 commit. Allocation failure here follows the actual existing infallible-allocation limitations unless a selected real fallible allocation is reached, never a healthy-zero or Unknown substitute.

Add the following discriminators to the existing provider bank. These supplement every existing G1-G4, Q694/Q732, Q744/Q745/Q748/Q750, scope/funding/once-per-copy, quote/entity/split instruction, Native A1-A21, mutant and unchanged49 harness requirement.

| ID | Genuine setup and expected observable outcome | Required evidence |
|---|---|---|
| Q560-P01 | For every31 sibling and original typed compose/rewrite/repeat, genuine valid inputs return the actual value and unchanged owned bytes/maps/ordered model content compared with an independent same-input ordinary operation | Per-root collected/executed cases and actual output facts, no shared Source between operations |
| Q560-P02 | Real same-operation local constructor refusal and actual normalized output refusal reach their producer branches and return only the work channel with the actual old payload | Separate producer site and actual branch evidence, no assigned internal quota/refusal flags |
| Q560-P03 | Genuine registry refusal is ordinary even with identical text, and earlier invalid membership/range/checked arithmetic wins before an unreached work guard | Actual reached competitor order and legacy payload/effects |
| Q560-P04 | Actual first local/output guard classification and real second writer_error payload preserve the old lock release, query order and old result | Reuse genuine Q564 control plus current affected routes, no lock-overlap inference |
| Q560-P05 | Genuine namespace zero-insertion and paid nonzero-insertion, w14 no-op and insertion, nested child composition and paragraph final-writing branches preserve output roles and charge exactly their real copies | Real branch pairs, no equal-byte Source reconstruction |
| Q560-P06 | Actual note/comment/document/paragraph readers install read facts only after old success, and actual model writers retain existing pointer/current-origin/constructor checks | Each constructor/from-read family, malformed/foreign and genuine successful model pairs |
| Q560-P07 | The actual note old malformed fallback and zero-reservation error priority remain ordinary, while new metadata and real normalized work use their separate selected channels | Same actual returned notes and installed paired source, no second read |
| Q560-P08 | Independent template-copy exhaustion stays ordinary, successful callback text is admitted once, and a preexisting actual field-work guard uses only its own reached work outcome | Genuine separate-budget controls and actual old order |
| Q560-P09 | An external formatter returns each public error shape with identical historical text before and after successful producer work | Exact callback class/payload/order and atomic state, no normalized relabel |
| Q560-P10 | An old optional wrapper/catch swallows its real producer failure and later ordinary work or callback fails | The later error remains ordinary with no residual tag |
| Q560-P11 | Classified normalized sink failure is decoded at each real quick_xml/direct-I/O conversion with the old Io/XML wrapper preserved, and arbitrary generic Writer errors remain ordinary | Actual Writer<Vec<u8>> and Normalized instantiations plus real custom writer control, no private marker construction by the test |
| Q560-P12 | All public ordinary, typed lower, Native and installed Python exits contain no private marker or private enum and preserve old ordinary errors | Exact error-shape traversal and callback replay of an actually returned public error |
| Q560-P13 | Original no-op, optional None and legacy paths keep original parse/getter/callback/copy counts, no extra error observation allocation on success, and selected resource upper bounds hold | Actual counter/work/capacity data and current-source qualification |
| Q560-P14 | Original mandatory versioned/legacy/grammar/formatter/loop-only and same-input Python refusal and success matrix all runs over the final actual provider and Native consumer source | Provider LOCAL plus affected Native/installed Python, with every original acceptance row retained |

Mutants must independently flatten a reached inner work outcome early, classify by public text, classify registry as normalized, tag a callback lookalike, leak an ignored error tag, misclassify the independent text-copy budget, omit one namespace/format/model-root channel, renew generated Source/input, apply a Field rewrite twice, retain the output mutex into the registry decision, or lose an actual old error to new metadata. Every mutant needs an actual discriminating case and observed outcome. A semantic failure is not inferred from compilation failure. Unavailable genuine setup remains pending, not a fabricated exercised case.

This concrete complete-surface direction is ready for independent contract assessment, not approval or implementation. Actual private enclosing-call closure, marker conversion, borrow/type/cfg and protected-width compatibility, successful and failure-path resource measurements, current canonical union, F-X362 LOCAL, formal dependency ancestry, independent review and every provider/full final gate remain unperformed. The work does not create any General/Bytes Source credit, wider allowance, new source role, approval status or qualified historical runtime.


### Source checkpoint limits for this concrete draft

The known direct local/output refusal assignments are current text.rs4016/4433/4516/5584/6409. The registry assignment at2914 remains Registry/Other. Direct producer guard decisions at4242 and the actual wrapper decision at17879 are also typed at their old branch, not recovered from a later root. Constructor action reservation at4508 gets a substantive `prepare_leaf_actions_classified(&mut self, actions: usize) -> std::result::Result<usize, SourceCopyFailure>` with the identical checked comparison, refused assignment and actual error. Typed originals/model registrations propagate this real classification at their current boundary. These are additional mandatory seeds in the enclosing-call closure, alongside the listed serializer reservations.

For direct-I/O marker conversion, first inspect the concrete private marker by borrowed type. If absent, return the original error untouched. If present, consume that marker and recover its actual uniquely held old error, with no Display reconstruction or fresh error payload. For quick_xml's shared Io error, retain an Arc clone of the actual marker's old error in the original quick_xml Io arm. No private marker is Clone or exposed. This precise ownership/conversion claim must pass an actual type/borrow and original-wrapper test before implementation qualification. It is not proved by the proposed signatures alone. An inability to recover the actual old direct-I/O error is a mechanism defect to fix before approval, not permission to substitute a textual copy.

The current-source consumer table is a complete direct-call inventory for its explicitly bounded three-file production ranges, not a finished transitive/cfg source qualification. Private enclosing-helper propagation and any unchanged public wrapper must be enumerated during actual source preparation, with every existing ordinary entry bound to its exact old signature and every scoped entry bound to the actual type. No existing helper is claimed available merely because its proposed name occurs in this draft. No source preparation, compiler invocation, test execution or approval occurred while writing this design.


## Q1670 nested property, border and numbering producer closure

Independent typed-producers contract pass1 found one defect, zero smells and zero nitpicks in the concrete Q560 draft. The selected actual run and paragraph writers reach nested normalized producers outside its permitted file list. Root registered Q-S961-INT-1670 and adopts extending the real existing-file scope and substantive typed producer paths. The ended report `.claude/reviews/F-X353-typed-producers-contract-pass-1.md` remains unchanged. This correction is prospective for different affected pass2. Status stays draft and neither compiler, runtime, source feasibility nor whole-plan approval is inferred.

The current provider change scope is19 existing files: the original nine text.rs, document.rs, revision.rs, placeholder.rs, content_control.rs, drawing.rs, glossary.rs, ruby.rs under crates/rdocx-oxml/src and crates/oxml-core/src/raw_xml.rs, the already selected table.rs, footnotes.rs and comments.rs, and the following five lower files plus properties.rs and math.rs expressly selected by the pass2 closure below. The original source hashes and public39 inventory remain unchanged. No new callable in a public property, style, border or numbering API is selected. Existing ordinary public signatures and ordinary optional-emission/style behavior remain exact. The expanded private scope and work/tests must appear in the final HLD03/04/10/14 implementation impact and risk-routing record, not only in an incidental code diff.

| Additional current source | SHA-256 |
|---|---|
| `crates/rdocx-oxml/src/run_properties.rs` | `3784fa75d8bf66aee32ff74e0312c10e3fe5dc0d50a2e78aec60983c175a2637` |
| `crates/rdocx-oxml/src/paragraph_properties.rs` | `f5684a8509c93b7ef1d41b86778cc2776dc719fd13e309d5cce1cb2f1805b738` |
| `crates/rdocx-oxml/src/numbering.rs` | `06559344185e57f3ac9e8fbdac6da0b0d03efe3cd37f1acdde3291ed16a04e2c` |
| `crates/rdocx-oxml/src/borders.rs` | `465106f21495849fece5fe3f289a4ff0bacd616ba93ff730070cbc0786dc0b88` |
| `crates/rdocx-oxml/src/styles.rs` | `f8ff259ac225091d44ea577a90a38aa0241fc8a734109b198979c004aa6b4d1b` |

### Complete current nested-output constructor census

A whole lower-source search finds exactly two NormalizedWordOutput struct initializers, both in text.rs, at4559 and6251. The model constructor at4571 mutates the first constructor's returned sink. The existing FieldXmlEmission::new_source_record_output at6236 is therefore a substantive constructor and prepaid-lease handback in its own right. It must select the explicit actual output mode and must not inherit the ordinary initializer by omission.

The production calls of new_source_record_output are:

| Existing source and actual owner | Current call sites | Required classified disposition |
|---|---|---|
| text.rs actual namespace/raw and Field paths |1112,5523,21030,25116,30618 | Explicit inherited output mode and immediate typed nested event/direct-I/O error conversion, with the same actual outer lease |
| content_control.rs actual nested control serializer |1070 | Same mode-bearing constructor, nested typed serializer and original result/fallback order |
| run_properties.rs CT_RPr::write_xml_role_core |1894 | Preserve positioned revision and modeled record branch, actual PropertyReplayContext, RPrWriteMode and style observation |
| paragraph_properties.rs write_num_pr_transformed_leaf |834 | Preserve complete-frame Publication versus ordinary/Source selection, actual typed leaf writer and its real emission |
| paragraph_properties.rs CT_PPr::write_xml_role_core |2075 | Preserve positioned revision/model/style precedence and actual paragraph-mark RPr path |
| numbering.rs rewrite_generated_prefix_in |504 | Preserve prefix=w paid direct copy versus genuine generated-prefix nested writer |
| numbering.rs merge_tabs_source_observed |2619 | Preserve original equality/occurrence copy route versus actual tab snapshot writer |
| numbering.rs merge_repeated_property_with_work_in |2917 | Preserve styles-first observation branch, then real emission writer, then Vec writer |
| numbering.rs write_repeated_property |3019 | Preserve actual direct-tab retained attribute merge and child writer, without a second clone or changed matching |
| borders.rs CT_BorderEdge::snapshot |276 | Actual selected name/local/include-retained operands and same guarded attribute writer |
| borders.rs CT_PBdr::snapshot |710 | Same selected actual border model, context and optional emission |
| styles.rs merge_style_border_source_observed |6064 | Preserve actual styles-first branch and its observation, then genuine emission writer, then ordinary Vec writer |

The remaining five current text.rs uses at33193/33294/33328/33491/33570 are existing tests. They keep Legacy through the ordinary method unless a new genuine discriminator explicitly invokes the classified constructor. They are not five extra shipping producer roots. Every production constructor row above must appear in the actual frozen source/cfg caller and initializer census. No row can be discharged by a constructor elsewhere sharing the same normalized ledger.

Select the exact additional constructor contract in existing text.rs:

```rust
impl FieldXmlEmission {
    pub(crate) fn new_source_record_output_classified(
        &self, output: OutputOutcomeMode,
    ) -> (NormalizedWordOutput, PrepaidXmlTransport<'static>);
}
```

This core CONTAINS the old substantive constructor: acquire the existing output mutex, take its actual previous prepaid_xml, construct the same PrepaidXmlTransport with the same empty produced borrow and shared owner, initialize the same new-source-record sink/map/capture/work fields, and return that sink with that actual lease. Set only the explicitly selected output_outcome field in the sink. Release the mutex at the same original point before any writer activity. The old method invokes the core with Legacy and returns its actual tuple, with no second lease, buffer, ledger take or capture clone. Classified consumers pass their explicit current mode and preserve the returned lease's literal scope through their nested write and result selection. No mode is stored in FieldXmlEmission, PropertyReplayContext, registry, operation or ambient thread state. No getter, parse, origin, Source role, quota or work credit follows from the constructor.

### Exact additional substantive core signatures

The following declarations are the concrete selected counterparts of the actual current functions. Each remains in its existing module and impl, with its original value/borrow/observer types and existing W generic. All have real ordinary and scoped consumers. The old method retains its exact original signature and flattens this substantive core with Legacy at its existing ordinary boundary. The classified parent calls the actual core and propagates SourceCopyFailure, not an ordinary OxmlError. The new output operand controls only nested sink error representation. `mut` local bindings may remain in the implementation but are not extra operands. Existing positioned/style/mode operands are not replaced by this output mode.

`crates/rdocx-oxml/src/run_properties.rs:1828`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        foreign_word_namespace: Option<&str>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1850`, existing `write_paragraph_mark_xml_role`:

```rust
pub(crate) fn write_paragraph_mark_xml_role_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        foreign_word_namespace: Option<&str>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1871`, existing `write_xml_role_core`:

```rust
pub(crate) fn write_xml_role_core_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        context: &crate::text::PropertyReplayContext<'_>,
        mode: RPrWriteMode,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3038`, existing `write_modeled_record`:

```rust
fn write_modeled_record_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        context: &crate::text::PropertyReplayContext<'_>,
        mode: RPrWriteMode,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3526`, existing `write_word_value`:

```rust
fn write_word_value_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    local: &str,
    value: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3545`, existing `write_rpr_with_positioned_raw`:

```rust
fn write_rpr_with_positioned_raw_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    generated: &[u8],
    rpr: &CT_RPr,
    mode: RPrWriteMode,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3778`, existing `write_rpr_raw_before`:

```rust
fn write_rpr_raw_before_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    rpr: &CT_RPr,
    raw_order: &[usize],
    raw_index: &mut usize,
    before: (u8, usize),
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:810`, existing `write_num_pr_transformed_leaf`:

```rust
fn write_num_pr_transformed_leaf_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:917`, existing `write_num_pr_leaf`:

```rust
fn write_num_pr_leaf_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    original: Option<u32>,
    current: Option<u32>,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:1000`, existing `write_num_pr_extras`:

```rust
fn write_num_pr_extras_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extras: &[(usize, usize, Vec<u8>)],
    boundary: usize,
    scrub_local: Option<(&[u8], &[String])>,
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2038`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2047`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2057`, existing `write_xml_role_core`:

```rust
pub(crate) fn write_xml_role_core_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        positioned: bool,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3221`, existing `write_modeled_record`:

```rust
fn write_modeled_record_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3517`, existing `write_justification`:

```rust
fn write_justification_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    value: ST_Jc,
    context: &crate::text::PropertyReplayContext<'_>,
    retained: &[(String, String)],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3550`, existing `write_ppr_with_positioned_raw`:

```rust
fn write_ppr_with_positioned_raw_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    generated: &[u8],
    ppr: &CT_PPr,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3784`, existing `write_ppr_raw_before`:

```rust
fn write_ppr_raw_before_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    ppr: &CT_PPr,
    raw_order: &[usize],
    raw_index: &mut usize,
    before: (u8, usize),
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:492`, existing `rewrite_generated_prefix_in`:

```rust
fn rewrite_generated_prefix_in_classified(
    raw: &[u8],
    prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:515`, existing `write_rewritten_prefix`:

```rust
fn write_rewritten_prefix_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:551`, existing `write_xml_events`:

```rust
fn write_xml_events_classified<W: std::io::Write>(writer: &mut Writer<W>, raw: &[u8], output: crate::text::OutputOutcomeMode) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:561`, existing `write_extras_at`:

```rust
fn write_extras_at_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    position: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1056`, existing `write_typed_leaf_raw_in`:

```rust
pub(crate) fn write_typed_leaf_raw_in_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1075`, existing `write_typed_leaf_raw_observed_in`:

```rust
pub(crate) fn write_typed_leaf_raw_observed_in_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2575`, existing `merge_tabs_source_observed`:

```rust
pub(crate) fn merge_tabs_source_observed_classified(
    original: &[u8],
    current: Option<&crate::borders::CT_Tabs>,
    forced_occurrence: Option<usize>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2662`, existing `write_tabs_snapshot`:

```rust
fn write_tabs_snapshot_classified<W: std::io::Write>(
    generated: &mut Writer<W>,
    current: &crate::borders::CT_Tabs,
    original_typed: &crate::borders::CT_Tabs,
    overlay: &OccurrenceOverlay,
    forced_occurrence: Option<usize>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2719`, existing `merge_direct_tab_attributes`:

```rust
fn merge_direct_tab_attributes_classified<'e>(
    original: &BytesStart<'_>,
    generated: &[u8],
    inherited_prefixes: &[String],
    emission: Option<&'e crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<crate::text::FieldXmlStart<'e, 'static>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2876`, existing `merge_repeated_property_with_work_in`:

```rust
fn merge_repeated_property_with_work_in_classified(
    original: &[u8],
    generated: &[u8],
    word_prefixes: &[String],
    kind: PropertyKind,
    depth: usize,
    generated_sources: Option<&[Option<usize>]>,
    preservation: (
        &PreservationPrefixes,
        bool,
        Option<&crate::text::FieldXmlEmission>,
        Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, usize), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2949`, existing `write_repeated_property`:

```rust
fn write_repeated_property_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    original: &[u8],
    generated: &[u8],
    word_prefixes: &[String],
    kind: PropertyKind,
    depth: usize,
    generated_sources: Option<&[Option<usize>]>,
    preservation: (
        &PreservationPrefixes,
        bool,
        Option<&crate::text::FieldXmlEmission>,
        Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<usize, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:3113`, existing `merge_property_child`:

```rust
fn merge_property_child_classified(
    original: &[u8],
    generated: &[u8],
    word_prefixes: &[String],
    kind: PropertyKind,
    depth: usize,
    tab_sources: Option<&[Option<usize>]>,
    preservation_prefixes: &PreservationPrefixes,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:3237`, existing `write_level_property`:

```rust
fn write_level_property_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    property: LevelProperty<'_>,
    preservation: Option<(LevelProperty<'_>, &[u8], &[String])>,
    word_prefix: &str,
    preservation_prefixes: &PreservationPrefixes,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:247`, existing `write_snapshot`:

```rust
fn write_snapshot_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        name: &str,
        local: bool,
        include_retained: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:268`, existing `snapshot`:

```rust
fn snapshot_classified(
        &self,
        name: &str,
        local: bool,
        include_retained: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:298`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        name: &str,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:309`, existing `write_xml_in_observed`:

```rust
pub(crate) fn write_xml_in_observed_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        name: &str,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<(
            &mut crate::styles::StylesWriterObservation<'_>,
            crate::styles::StylesLayerFamily,
            u8,
        )>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:645`, existing `merge_source_in`:

```rust
pub(crate) fn merge_source_in_classified(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:662`, existing `merge_source_observed`:

```rust
pub(crate) fn merge_source_observed_classified(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:708`, existing `snapshot`:

```rust
fn snapshot_classified(&self, emission: Option<&crate::text::FieldXmlEmission>, output: crate::text::OutputOutcomeMode) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:730`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:740`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:1111`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:1121`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        output: crate::text::OutputOutcomeMode,
    ) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/styles.rs:6034`, existing `merge_style_border_source_observed`:

```rust
pub(crate) fn merge_style_border_source_observed_classified(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: &[u8],
    inherited: &[String],
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/styles.rs:6091`, existing `write_style_border_source`:

```rust
fn write_style_border_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: &[u8],
    inherited: &[String],
    selected_owner: bool,
    context: (
        Option<&crate::text::FieldXmlEmission>,
        Option<&mut StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

These declarations extend the already selected exact source transformation to the enclosing property, border and numbering stack. Actual shared helpers further inside these substantive bodies use the same pinned-operand/type return transformation when they can emit, reserve or forward one of these actual failures. No new public property/numbering API, existing generic width change or callback adapter follows from an internal classified core. In particular styles observation already called observed is not normalized-error observation. The two remain separate operands and no StylesWriterObservation becomes proof of a Field refusal.

At text.rs11127, the actual classified run writer calls CT_RPr::write_xml_role_classified. At text.rs23150, the actual classified paragraph writer calls CT_PPr::write_xml_role_in_classified. Paragraph-mark formatting calls the actual CT_RPr paragraph-mark core, not the ordinary run-mode core. Numbering-leaf consumers use the actual typed leaf classified chain. Snapshot and merge consumers listed above select the corresponding substantive classified callee whenever they are inside the same classified producer stack. All ordinary public border/numbering/style/Run/Paragraph writers keep their original adapters and actual legacy branch behavior.

An optional None emission does not fabricate a sink, frame, origin, callback or work admission. Optional styles Some keeps its actual existing branch priority, observation initialization, completion/invalidation and output. When both options are genuinely supplied, retain the actual styles-first choice where that is the original algorithm, and still propagate any real classified reservation failure at its existing emission call. Do not silently select the normalized sink instead because its mode is Classified. Any independent style writer admission/error remains ordinary. No style registry/budget/refusal is renamed to normalized Field refusal.

Every actual Quick XML event write and direct write_all in these classified bodies decodes the private normalized sink marker at its immediate real conversion. Ordinary attribute, namespace, UTF-8, parser, range, occurrence, prefix, missing child and style errors remain Other and keep their actual original order and values. A public old-error fallback examines the actual contained old error at its same original point. A swallowed failure dies there. No tag is retained after a healthy snapshot or used for a later error. No marker may cross an OxmlError-only helper to a property/root catch, and SourceCopyFailure::From<OxmlError> stays Other-only.

### Q1670 work, errors and discriminators

The actual constructor continues to clone precisely its existing word_capture and work Arcs, initialize precisely its existing source map and Vec, and own the same prepaid lease. The explicit enum adds only its previously disclosed sink storage. Successful Legacy and Classified property/numbering writes allocate no error marker, scan XML no extra time, copy no extra property/source image and acquire no extra ledger lock. Count the same actual original nested generated Vec/String capacities and actual old copies. On a genuine Classified nested refusal, account for the already selected error-owned wrapper/Arc and drop costs exactly once. A child failure is not another successful publication or grant. No old input, original/current Source admission, selected metadata, G3/G4 commit, emitted/constructor allowance, template-copy budget or retained-revision prepayment is changed by this propagation.

Extend P01/P02/P05/P06/P10/P11/P13 and their actual source/cfg inventories with:

| ID | Genuine nested input and required observable discriminator |
|---|---|
| Q1670-P01 | Real positioned run-property retained revision with an actual FieldXmlEmission: compare actual ordinary/scoped successful XML and retained raw order, then reach a genuine nested normalized writer failure with its actual old payload in the work channel |
| Q1670-P02 | Real positioned paragraph-property retained revision and paragraph-mark properties: preserve old order, source bindings, mode and error competitors, with a genuine nested writer refusal distinguished from ordinary invalid properties |
| Q1670-P03 | Actual scoped-publication numPr transformed leaf and both prefix=w copy and renamed prefix branches: preserve actual scoped selection, values, namespaces, copied/generated output and exact work outcomes |
| Q1670-P04 | Actual tabs equality/occurrence copy and changed tab snapshot, repeated-property emission and retained direct-tab attribute child writer: each nested constructor route forwards the selected mode and typed failure without renewal, early flattening or an extra snapshot |
| Q1670-P05 | Real border-edge and paragraph-border source snapshots plus selected retained border merge: preserve unchanged edge/container payload and actual namespace/attribute errors, with a genuine emission-backed refusal in the work channel |
| Q1670-P06 | Real optional-style None/Some and emission None/Some as actually reachable through the existing style/property consumers: preserve styles-first branch and completion invalidation and keep independent style errors ordinary, without inventing an unreachable combination |
| Q1670-P07 | A genuine earlier ordinary namespace/typed-leaf/prefix/attribute error wins before an unreached nested reservation, while a real nested failure swallowed by an old optional path leaves no tag on a later ordinary failure |
| Q1670-P08 | Public ordinary and typed property-containing producer errors expose no marker. Source/read facts, registry identity, original/retained/current roles, held snapshots and old publication bytes remain exact on success/refusal |

Use actual admitted fixtures/constructors and the existing bounded work model. No test may assign refusal, allowance, emitted, constructor or Source internals, manufacture a marker or hardcode a failure to claim coverage. If a genuine mandatory branch is not yet constructible, its qualification remains pending and cannot be replaced by Unknown or a healthy-zero case. Mutants omit mode at EACH constructor family above, flatten a nested property/numbering error, convert an ordinary style error to work refusal, move the prepaid lease scope, alter old styles-first priority or drop actual retained attributes. Require actual semantic discriminators, never compilation/setup failure as a kill.

Before freeze, reconcile the actual full constructors, enclosing callers, optional branches, ordinary adapters, event/direct-I/O conversions and protected signature/cfg widths against the expanded19-file set. The cited real omitted constructors are now explicitly inside the allowed scope and exact propagation contract. This design amendment does not pretend that writing a constructor census is successful Rust or executed resource proof. Different affected contract pass2 is mandatory before approval, and F-X362 genuine LOCAL, current provider ancestry, full Source/work/funding/error/source union, Native/Python adoption and all final riders remain unchanged and pending.


## Q1670 pass2 complete enclosing-emitter closure

Independent typed-producers contract pass2 retained one defect, zero smells and zero nitpicks. Its shading path is an actual enclosing fallible serialization boundary. The ended report is preserved. This amendment corrects the same Q1670 propagation invariant across the actual nested call graph, rather than treating the constructor census as enclosing closure. The scope and exact declarations below supersede the former17-file count and vague unnamed-helper instruction. Status remains draft and different affected contract pass3 is mandatory. No callable is claimed implemented, compiled, qualified or approved.

The exact existing-file scope is19: text.rs, document.rs, revision.rs, placeholder.rs, content_control.rs, drawing.rs, glossary.rs, ruby.rs, table.rs, footnotes.rs, comments.rs, run_properties.rs, paragraph_properties.rs, numbering.rs, borders.rs, styles.rs, properties.rs and math.rs under crates/rdocx-oxml/src, plus crates/oxml-core/src/raw_xml.rs only for its already selected capture work. Public39 remains exact. No new public property, shading or Math API, type, module, generic parameter or allowance is selected. Existing HLD03/04/10/14 implementation impact must include this full private nested propagation scope. Existing serialization, namespace, retention, order, resource and public API/SemVer risk riders apply to both added files. All49 baselines stay immutable.

### Exact current enclosing boundary inventory

This inventory includes actual generic writer/Write nodes, emission-bearing reconstruction helpers and FieldXmlStart primitives. Locations identify their existing impl or nested function owner. Every substantive classified core contains its actual original work and preserves the exact old ordinary adapter signature. Ordinary entry uses Legacy and into_old_error only at that ordinary boundary. Classified parents invoke actual substantive typed bodies. For forwarding-only original adapters the declaration specifies a classified caller disposition into the substantive callee with identical literal defaults, not another forwarding-only wrapper to implement. No original parser, serializer, snapshot or callback is duplicated. All counterparts are crate-private even where the original adapter is public. Existing W and owner lifetimes stay exact.

The explicit output operand selects only existing Legacy/Classified transport and is forwarded along the same actual operation. It grants no Source role, admission, eligibility, context, callback, allowance or funding. It is never stored in FieldXmlEmission, a model, parser, PropertyReplayContext, Styles observer or ambient state. If the old signature already names a destination output, outcome_mode names this distinct enum. Each signature is the current authority for that enclosing source node if an older partial excerpt disagrees. Public39 and protected capture signatures/widths remain unchanged. This is static design inventory, not compiled source/cfg evidence.

#### text.rs enclosing nodes

Actual source SHA-256 `558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51`.

`crates/rdocx-oxml/src/text.rs:755`, existing `write_raw`:

```rust
pub(crate) fn write_raw_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    raw: &[u8],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:922`, existing `generated_word_start_in`:

```rust
pub(crate) fn generated_word_start_in_classified<'name>(
    start: BytesStart<'name>,
    original: &[String],
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(BytesStart<'name>, String), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1103`, existing `emit_in`:

```rust
pub(crate) fn emit_in_classified(
    self,
    bindings: &[(&str, &str)],
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Option<Vec<u8>>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1124`, existing `write_record`:

```rust
pub(crate) fn write_record_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    bindings: &[(&str, &str)],
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1163`, existing `capture_root_attribute_record_in`:

```rust
pub(crate) fn capture_root_attribute_record_in_classified(
    start: &BytesStart<'_>,
    prefixes: &[String],
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Option<Vec<u8>>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1268`, existing `push_source`:

```rust
pub(crate) fn push_source_classified(
    &self,
    target: &mut BytesStart<'_>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1483`, existing `push_root_attribute_record_in`:

```rust
pub(crate) fn push_root_attribute_record_in_classified(
    target: &mut BytesStart<'_>,
    raw: &[u8],
    replaced: Option<(&str, &str)>,
    role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:1519`, existing `merge_root_attributes`:

```rust
pub(crate) fn merge_root_attributes_classified(
    target: &mut BytesStart<'_>,
    input: &RootMergeInput<'_>,
    replaced: Option<(&str, &str)>,
    role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:3805`, existing `write_prepared_validation_xml`:

```rust
pub(crate) fn write_prepared_validation_xml_classified(
    paragraph: &CT_P,
    writer: &mut Writer<Vec<u8>>,
    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:3822`, existing `write_final_word_block`:

```rust
pub(crate) fn write_final_word_block_classified<W: std::io::Write>(
    block: FinalWordBlock<'_>,
    writer: &mut Writer<W>,
    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5674`, existing `finish`:

```rust
pub(crate) fn finish_classified(
    self,
    emission: &FieldXmlEmission,
    word_map: Option<(
    &crate::document::WordSourceMap,
    &mut Option<crate::document::WordSourceMap>,
    )>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Cow<'a, [u8]>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5797`, existing `new`:

```rust
pub(crate) fn new_classified(
    name: &'name str, emission: Option<&'a FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Self, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5810`, existing `word`:

```rust
pub(crate) fn word_classified(
    prefix: &str,
    local: &str,
    emission: Option<&'a FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Self, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5834`, existing `planned_word`:

```rust
pub(crate) fn planned_word_classified(
    plan: GeneratedWordName<'_>,
    local: &str,
    emission: Option<&'a FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Self, String), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5862`, existing `push_planned_word`:

```rust
pub(crate) fn push_planned_word_classified(
    &mut self,
    plan: GeneratedWordName<'_>,
    local: &str,
    value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5889`, existing `push_planned_namespace`:

```rust
pub(crate) fn push_planned_namespace_classified(
    &mut self,
    plan: GeneratedWordName<'_>,
    namespace: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5914`, existing `push`:

```rust
pub(crate) fn push_classified(
    &mut self, name: &str, value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5941`, existing `push_raw`:

```rust
pub(crate) fn push_raw_classified(
    &mut self, name: &str, value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5963`, existing `push_raw_attribute`:

```rust
pub(crate) fn push_raw_attribute_classified(
    &mut self,
    attribute: quick_xml::events::attributes::Attribute<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:5986`, existing `push_raw_word`:

```rust
pub(crate) fn push_raw_word_classified(
    &mut self, prefix: &str, local: &str, value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6015`, existing `push_word`:

```rust
pub(crate) fn push_word_classified(
    &mut self, prefix: &str, local: &str, value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6046`, existing `qualify`:

```rust
pub(crate) fn qualify_classified(
    &mut self,
    original: &[String],
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<String, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6060`, existing `restore_word_binding`:

```rust
pub(crate) fn restore_word_binding_classified(
    &mut self,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6067`, existing `from_start`:

```rust
pub(crate) fn from_start_classified(
    start: BytesStart<'name>,
    emission: Option<&'a FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Self, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6084`, existing `from_raw_spans`:

```rust
pub(crate) fn from_raw_spans_classified(
    name: &str,
    attributes: &[&str],
    emission: Option<&'a FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Self, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6117`, existing `root_record`:

```rust
pub(crate) fn root_record_classified(
    &mut self,
    raw: &[u8],
    replaced: Option<(&str, &str)>,
    role: XmlWriteRole,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6132`, existing `write`:

```rust
pub(crate) fn write_classified(
    self, writer: &mut Writer<impl std::io::Write>, empty: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6165`, existing `write_xml_pieces`:

```rust
pub(crate) fn write_xml_pieces_classified<W: std::io::Write>(
    &self,
    output: &mut W,
    pieces: &[FieldSourcePiece<'_>],
    outcome_mode: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6210`, existing `write_copy`:

```rust
pub(crate) fn write_copy_classified(
    &self,
    writer: &mut Writer<impl std::io::Write>,
    bytes: &[u8],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6223`, existing `write_end_name`:

```rust
pub(crate) fn write_end_name_classified(
    &self,
    writer: &mut Writer<impl std::io::Write>,
    name: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6265`, existing `write_word_attributes`:

```rust
pub(crate) fn write_word_attributes_classified(
    &self,
    writer: &mut Writer<impl std::io::Write>,
    plan: GeneratedWordName<'_>,
    local: &str,
    attributes: &[Option<(&str, &str)>],
    empty: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<String, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6335`, existing `write_word_end`:

```rust
pub(crate) fn write_word_end_classified(
    &self,
    writer: &mut Writer<impl std::io::Write>,
    prefix: &str,
    local: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6345`, existing `write_word_end_planned`:

```rust
pub(crate) fn write_word_end_planned_classified(
    &self,
    writer: &mut Writer<impl std::io::Write>,
    plan: GeneratedWordName<'_>,
    local: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<String, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6368`, existing `write_word_value`:

```rust
pub(crate) fn write_word_value_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    prefix: &str,
    local: &str,
    value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:6437`, existing `write_text`:

```rust
pub(crate) fn write_text_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    value: &str,
    word: Option<TemplateWordTextInput>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:9814`, existing `write_special_character`:

```rust
pub(crate) fn write_special_character_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    character: SpecialCharacter,
    word_prefix: &str,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:10949`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:10953`, existing `to_xml_with_word_override`:

```rust
pub(crate) fn to_xml_with_word_override_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:10968`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&FieldXmlEmission>,
    word_capture: Option<&Arc<std::sync::Mutex<TemplateWordCapture>>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:11453`, existing `run_xml_root_in`:

```rust
pub(crate) fn run_xml_root_in_classified<'emission>(
    run: &CT_R,
    foreign_word_namespace: Option<&str>,
    localized: &mut Vec<(String, String)>,
    role: XmlWriteRole,
    emission: Option<&'emission FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(FieldXmlStart<'emission, 'static>, Vec<(String, String)>), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:11658`, existing `write_run_raw_source`:

```rust
pub(crate) fn write_run_raw_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    context: &mut RunRawContext<'_, '_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:11737`, existing `write_run_raw_boundary`:

```rust
pub(crate) fn write_run_raw_boundary_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    run: &CT_R,
    boundary: usize,
    context: &mut RunRawContext<'_, '_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:12560`, existing `paragraph_content_mapped_in`:

```rust
pub(crate) fn paragraph_content_mapped_in_classified(
    paragraph: &CT_P,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    local_limit: Option<usize>,
    emission: Option<&FieldXmlEmission>,
    extra_maps: Option<&WordExtraSourceMaps>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, crate::document::WordSourceMap), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:18015`, existing `with_run_wrapper_content_in`:

```rust
pub(crate) fn with_run_wrapper_content_in_classified(
    raw: &[u8],
    paragraph: &CT_P,
    source_context: Option<&[(&str, &str)]>,
    mapped: Option<&crate::document::WordFieldInput>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    content_maps: Option<&WordExtraSourceMaps>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, crate::document::WordSourceMap), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:19670`, existing `replace_accepted_run_segments_in`:

```rust
pub(crate) fn replace_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    replacement: CT_R,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    prepared_fields: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:19736`, existing `split_accepted_run_in`:

```rust
pub(crate) fn split_accepted_run_in_classified(
    &mut self,
    path: &AcceptedRunPath,
    accepted_index: usize,
    offset: usize,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<usize, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:19976`, existing `split_accepted_run_segments_in`:

```rust
pub(crate) fn split_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    offset: usize,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:20722`, existing `remove_runs_core_in`:

```rust
pub(crate) fn remove_runs_core_in_classified(
    &mut self,
    removed: &[bool],
    source_context: Option<&[(&str, &str)]>,
    extra_maps: Option<&mut WordExtraSourceMaps>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:22914`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:22918`, existing `to_xml_with_para_id`:

```rust
pub(crate) fn to_xml_with_para_id_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    para_id: Option<&str>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:22945`, existing `write_xml_core`:

```rust
pub(crate) fn write_xml_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    para_id: Option<&str>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:22956`, existing `write_xml_core_in`:

```rust
pub(crate) fn write_xml_core_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    para_id: Option<&str>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:22989`, existing `write_xml_core_prepared_in`:

```rust
pub(crate) fn write_xml_core_prepared_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    para_id: Option<&str>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23100`, existing `write_xml_content`:

```rust
pub(crate) fn write_xml_content_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23110`, existing `write_xml_content_in`:

```rust
pub(crate) fn write_xml_content_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23121`, existing `write_xml_content_mapped_in`:

```rust
pub(crate) fn write_xml_content_mapped_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    extra_maps: Option<&WordExtraSourceMaps>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23785`, existing `write_run_field`:

```rust
pub(crate) fn write_run_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    result_properties: Option<&CT_RPr>,
    source_context: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23885`, existing `write_published_run_field`:

```rust
pub(crate) fn write_published_run_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    result_properties: Option<&CT_RPr>,
    scope: &[(&str, &str)],

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:23911`, existing `write_field_raw_output`:

```rust
pub(crate) fn write_field_raw_output_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    field: &Field,
    foreign_word_namespace: Option<&str>,
    publication_scope: Option<&[(&str, &str)]>,
    work: &WordOperationWork,
    word_map: Option<&crate::document::WordSourceMap>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:24028`, existing `write_mixed_field_run`:

```rust
pub(crate) fn write_mixed_field_run_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    run: &CT_R,
    foreign_word_namespace: Option<&str>,
    publication_scope: Option<&[(&str, &str)]>,
    source_context: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:24093`, existing `write_run_content_segment`:

```rust
pub(crate) fn write_run_content_segment_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    run: &CT_R,
    range: std::ops::Range<usize>,
    first: bool,
    last: bool,
    foreign_word_namespace: Option<&str>,
    publication: bool,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&FieldXmlEmission>,
    capture: Option<&Arc<std::sync::Mutex<TemplateWordCapture>>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:24212`, existing `write_field`:

```rust
pub(crate) fn write_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:24525`, existing `write_field_with_result_properties`:

```rust
pub(crate) fn write_field_with_result_properties_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    result_properties: Option<&CT_RPr>,
    publication_scope: Option<&[(&str, &str)]>,
    source_context: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25127`, existing `write_legacy_form_source`:

```rust
pub(crate) fn write_legacy_form_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    form: &LegacyFormFieldData,
    emission: &FieldXmlEmission,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25602`, existing `write_legacy_word_empty`:

```rust
pub(crate) fn write_legacy_word_empty_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    value: Option<&str>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25619`, existing `write_legacy_info`:

```rust
pub(crate) fn write_legacy_info_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    text: &LegacyFormInfoText,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25636`, existing `write_legacy_form_ff_data`:

```rust
pub(crate) fn write_legacy_form_ff_data_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25752`, existing `write_missing_legacy_result_region`:

```rust
pub(crate) fn write_missing_legacy_result_region_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    source_run_start: &BytesStart<'_>,
    display: &str,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25789`, existing `write_legacy_form_value_element`:

```rust
pub(crate) fn write_legacy_form_value_element_classified<W: std::io::Write>(
    output: &mut W,
    prefix: &str,
    name: &str,
    value: &str,
    emission: &FieldXmlEmission,
    outcome_mode: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:25825`, existing `write_patched_value_event`:

```rust
pub(crate) fn write_patched_value_event_classified<W: std::io::Write>(
    output: &mut W,
    element: &BytesStart<'_>,
    word_prefixes: &[String],
    value: &str,
    empty: bool,
    emission: &FieldXmlEmission,
    outcome_mode: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:27153`, existing `write_updated_instruction_text`:

```rust
pub(crate) fn write_updated_instruction_text_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    source: &BytesStart<'_>,
    value: Option<&str>,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:27412`, existing `write_typed_cached_runs`:

```rust
pub(crate) fn write_typed_cached_runs_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    runs: &[CT_R],
    ranges: &[CommentRangeMarker],
    foreign_word_namespace: Option<&str>,
    publication_scope: Option<&[(&str, &str)]>,
    source_context: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:27599`, existing `insert_legacy_cache_before_end_run`:

```rust
pub(crate) fn insert_legacy_cache_before_end_run_classified(
    writer: &mut Writer<FieldXmlRecord>,
    source_run_start: &BytesStart<'_>,
    (run_start, content_start): (usize, usize),
    display: &str,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28204`, existing `write_rewritten_field_element`:

```rust
pub(crate) fn write_rewritten_field_element_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    source: &BytesStart<'_>,
    name: Option<&'static str>,
    word_prefixes: &[String],
    replacements: &[(&str, &str)],
    dirty: Option<bool>,
    canonical_word_binding: bool,
    empty: bool,
    emission: &FieldXmlEmission,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28238`, existing `write_updated_text_element`:

```rust
pub(crate) fn write_updated_text_element_classified<W: std::io::Write>(
    reader: &mut Reader<&[u8]>,
    writer: &mut Writer<W>,
    source: &BytesStart<'_>,
    value: Option<&str>,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28261`, existing `write_updated_empty_text_element`:

```rust
pub(crate) fn write_updated_empty_text_element_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    source: &BytesStart<'_>,
    value: Option<&str>,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28283`, existing `write_field_result_content`:

```rust
pub(crate) fn write_field_result_content_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    value: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28292`, existing `write_field_result_content_with_binding`:

```rust
pub(crate) fn write_field_result_content_with_binding_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    value: &str,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28370`, existing `write_field_result_content_inner`:

```rust
pub(crate) fn write_field_result_content_inner_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    value: &str,
    source: Option<&BytesStart<'_>>,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28413`, existing `write_field_text_with_source`:

```rust
pub(crate) fn write_field_text_with_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    value: &str,
    source: Option<&BytesStart<'_>>,
    canonical_word_binding: bool,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28626`, existing `write_simple_field`:

```rust
pub(crate) fn write_simple_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    result_properties: Option<&CT_RPr>,
    publication_scope: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28712`, existing `write_complex_field`:

```rust
pub(crate) fn write_complex_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    result_properties: Option<&CT_RPr>,
    publication_scope: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28808`, existing `write_nested_instruction_field`:

```rust
pub(crate) fn write_nested_instruction_field_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    publication_scope: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28849`, existing `write_instruction_run`:

```rust
pub(crate) fn write_instruction_run_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    instruction: &str,
    foreign_word_namespace: Option<&str>,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28871`, existing `write_field_char_run`:

```rust
pub(crate) fn write_field_char_run_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    kind: &str,
    dirty: Option<bool>,
    locked: Option<bool>,
    foreign_word_namespace: Option<&str>,
    legacy_field: Option<&Field>,
    work: &WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:28905`, existing `write_field_result_run`:

```rust
pub(crate) fn write_field_result_run_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    field: &Field,
    foreign_word_namespace: Option<&str>,
    properties: Option<&CT_RPr>,
    publication_scope: Option<&[(&str, &str)]>,
    source_context: Option<&[(&str, &str)]>,

    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:29000`, existing `write_word_run_start`:

```rust
pub(crate) fn write_word_run_start_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:29271`, existing `write_field_lock_update`:

```rust
pub(crate) fn write_field_lock_update_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    field: &Field,
    foreign_word_namespace: Option<&str>,
    publication_scope: Option<&[(&str, &str)]>,
    work: &WordOperationWork,
    word_map: Option<&crate::document::WordSourceMap>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30534`, existing `write_paragraph_boundary`:

```rust
pub(crate) fn write_paragraph_boundary_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    boundary: ParagraphBoundary<'_>,
    run_index: usize,
    work: &mut WordOperationWork,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30672`, existing `write_hyperlink_record`:

```rust
pub(crate) fn write_hyperlink_record_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    boundary: &ParagraphBoundary<'_>,
    index: usize,
    run_index: usize,
    work: Option<&mut WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30710`, existing `write_hyperlink_boundary`:

```rust
pub(crate) fn write_hyperlink_boundary_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    revisions: &[(usize, usize, CT_Revision)],
    hyperlink_index: usize,
    hyperlink: &HyperlinkSpan,
    run_index: usize,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30753`, existing `write_hyperlink_start_in`:

```rust
pub(crate) fn write_hyperlink_start_in_classified<'a, W: std::io::Write>(
    writer: &mut Writer<W>,
    hyperlink: &'a HyperlinkSpan,
    role: XmlWriteRole,
    source_context: Option<&[(&'a str, &str)]>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(RootBindingScope, GeneratedWordName<'a>), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30910`, existing `prepare_raw_with_word_override_in`:

```rust
pub(crate) fn prepare_raw_with_word_override_in_classified<'raw>(
    raw: &'raw [u8],
    foreign_word_namespace: Option<&str>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Cow<'raw, [u8]>, bool), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:30924`, existing `write_raw_with_word_override_in`:

```rust
pub(crate) fn write_raw_with_word_override_in_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    foreign_word_namespace: Option<&str>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31053`, existing `published_field_roots_in`:

```rust
pub(crate) fn published_field_roots_in_classified<'a>(
    raw: &'a [u8],
    field: &Field,
    publication_scope: &[(&str, &str)],
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Cow<'a, [u8]>, bool), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31249`, existing `emit_retained_roots_in`:

```rust
pub(crate) fn emit_retained_roots_in_classified<'a>(
    raw: &'a [u8],
    plan: RetainedRootPlan<'_>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Cow<'a, [u8]>, bool), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31258`, existing `emit_retained_roots_mapped_in`:

```rust
pub(crate) fn emit_retained_roots_mapped_in_classified<'a>(
    raw: &'a [u8],
    plan: RetainedRootPlan<'_>,
    emission: Option<&FieldXmlEmission>,
    source_map: Option<&crate::document::WordSourceMap>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Cow<'a, [u8]>, bool, Option<crate::document::WordSourceMap>), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31375`, existing `write_retained_roots_final_transport`:

```rust
pub(crate) fn write_retained_roots_final_transport_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    plan: &RetainedRootPlan<'_>,
    emission: &FieldXmlEmission,
    word_map: Option<(&WordOperationWork, &crate::document::WordSourceMap)>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31537`, existing `raw_with_external_bindings_in`:

```rust
pub(crate) fn raw_with_external_bindings_in_classified(
    raw: &[u8],
    external_bindings: &[(String, String)],
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31545`, existing `raw_with_external_bindings_and_map`:

```rust
pub(crate) fn raw_with_external_bindings_and_map_classified(
    raw: &[u8],
    external_bindings: &[(String, String)],
    emission: Option<&FieldXmlEmission>,
    source_map: Option<Arc<crate::document::WordSourceMap>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, Option<Arc<crate::document::WordSourceMap>>), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31859`, existing `raw_with_root_bindings_in`:

```rust
pub(crate) fn raw_with_root_bindings_in_classified(
    raw: &[u8],
    bindings: &[(String, String)],
    source_values: bool,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:31868`, existing `raw_with_root_bindings_and_map_in`:

```rust
pub(crate) fn raw_with_root_bindings_and_map_in_classified(
    raw: &[u8],
    bindings: &[(String, String)],
    source_values: bool,
    emission: Option<&FieldXmlEmission>,
    source_map: Option<Arc<crate::document::WordSourceMap>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, Option<Arc<crate::document::WordSourceMap>>), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:32049`, existing `raw_with_root_word_binding_in`:

```rust
pub(crate) fn raw_with_root_word_binding_in_classified<'raw>(
    raw: &'raw [u8],
    namespace: &str,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Cow<'raw, [u8]>, bool), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/text.rs:32087`, existing `write_empty_hyperlinks`:

```rust
pub(crate) fn write_empty_hyperlinks_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    hyperlinks: &[HyperlinkSpan],
    revisions: &[(usize, usize, CT_Revision)],
    run_index: usize,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &mut WordOperationWork,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### document.rs enclosing nodes

Actual source SHA-256 `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c`.

`crates/rdocx-oxml/src/document.rs:12735`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:12739`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:12748`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:12758`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13493`, existing `write_raw_position`:

```rust
pub(crate) fn write_raw_position_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    slot: usize,
    occurrence: usize,
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13514`, existing `write_story_reference_boundary`:

```rust
pub(crate) fn write_story_reference_boundary_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    references: &[HdrFtrRef],
    header: bool,
    boundary: usize,
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13567`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13690`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13704`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13715`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13755`, existing `write_xml_core`:

```rust
pub(crate) fn write_xml_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    start: crate::text::FieldXmlStart<'_, '_>,
    word_prefix: &str,
    local: &str,
    publication_end: Option<&str>,
    observation: (
    &crate::text::PropertyReplayContext<'_>,
    Option<&crate::styles::StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13886`, existing `write_retained_children`:

```rust
pub(crate) fn write_retained_children_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    slot: usize,
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:13902`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:14055`, existing `replace_page_number_start_in`:

```rust
pub(crate) fn replace_page_number_start_in_classified(
    raw: &[u8],
    start: Option<u32>,
    attribute_name: Option<&[u8]>,
    insertion_prefix: Option<&[u8]>,
    reserved_prefixes: &[Vec<u8>],
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:15113`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:15120`, existing `write_marked`:

```rust
pub(crate) fn write_marked_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    mode: PartWrite,
    mark: &mut dyn FnMut(&Writer<W>),
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:15162`, existing `write_body_content`:

```rust
pub(crate) fn write_body_content_classified<W: std::io::Write>(
    item: &BodyContent,
    writer: &mut Writer<W>,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:15603`, existing `write_part_contents`:

```rust
pub(crate) fn write_part_contents_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    mode: PartWrite,
    mark: &mut dyn FnMut(&Writer<W>),
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/document.rs:15675`, existing `write_body_item_in`:

```rust
pub(crate) fn write_body_item_in_classified<W: std::io::Write>(
    &self,
    item: &BodyContent,
    ancestors: &[&[(String, String)]],
    writer: &mut Writer<W>,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### revision.rs enclosing nodes

Actual source SHA-256 `17d0f08ca3f78a9acd36ea323c24b589f4e61df9353f655e0ed3008f6b87b543`.

`crates/rdocx-oxml/src/revision.rs:1035`, existing `replace_accepted_run_segments_in`:

```rust
pub(crate) fn replace_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    replacement: CT_R,
    work: Option<&crate::text::WordOperationWork>,
    emission: Option<&crate::text::FieldXmlEmission>,
    prepared_fields: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/revision.rs:1088`, existing `split_accepted_run_segments_in`:

```rust
pub(crate) fn split_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    offset: usize,
    work: Option<&crate::text::WordOperationWork>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/revision.rs:1148`, existing `edit_accepted_paragraph_in`:

```rust
pub(crate) fn edit_accepted_paragraph_in_classified(
    &mut self,
    work: Option<&crate::text::WordOperationWork>,
    emission: Option<&crate::text::FieldXmlEmission>,
    edit: impl FnOnce(&mut CT_P, Option<&crate::text::WordOperationWork>) -> crate::Result<bool>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/revision.rs:1285`, existing `refresh_accepted_content_in`:

```rust
pub(crate) fn refresh_accepted_content_in_classified(
    &mut self,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    scoped: bool,
    clone_from: Option<&CT_P>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/revision.rs:1442`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &quick_xml::Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/revision.rs:1509`, existing `write_xml_with_role_override`:

```rust
pub(crate) fn write_xml_with_role_override_classified<W: std::io::Write>(
    &self,
    writer: &quick_xml::Writer<W>,
    foreign_word_namespace: Option<&str>,
    role: crate::text::XmlWriteRole,
    _source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### placeholder.rs enclosing nodes

Actual source SHA-256 `4156eb334a405163e44b96564627599bc2948a913396c7abb4465808197e51d1`.

`crates/rdocx-oxml/src/placeholder.rs:2520`, existing `write_wrapper_back`:

```rust
pub(crate) fn write_wrapper_back_classified(
    paragraph: &mut CT_P,
    source: &WrapperSource,
    content: &CT_P,
    content_maps: Option<&WordExtraSourceMaps>,
    source_context: Option<&[(&str, &str)]>,
    source_map: Option<&crate::document::WordSourceMap>,
    extra_maps: Option<&mut WordExtraSourceMaps>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/placeholder.rs:2656`, existing `remove_paragraph_emptied_runs`:

```rust
pub(crate) fn remove_paragraph_emptied_runs_classified<'a>(
    para: &mut CT_P,
    paths: impl DoubleEndedIterator<Item = &'a AcceptedRunPath>,
    context: Option<&[(&str, &str)]>,
    extra_maps: Option<&mut WordExtraSourceMaps>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/placeholder.rs:2697`, existing `remove_paragraph_run`:

```rust
pub(crate) fn remove_paragraph_run_classified(
    para: &mut CT_P,
    path: &[AcceptedRunPathSegment],
    context: Option<&[(&str, &str)]>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/placeholder.rs:2727`, existing `remove_control_run`:

```rust
pub(crate) fn remove_control_run_classified(
    sdt: &mut CT_Sdt,
    path: &[AcceptedRunPathSegment],
    context: Option<&[(&str, &str)]>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/placeholder.rs:2753`, existing `remove_revision_run`:

```rust
pub(crate) fn remove_revision_run_classified(
    revision: &mut CT_Revision,
    path: &[AcceptedRunPathSegment],
    context: Option<&[(&str, &str)]>,
    work: Option<&mut WordOperationWork>,
    emission: Option<&FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/placeholder.rs:4861`, existing `write_text_box_paragraph`:

```rust
pub(crate) fn write_text_box_paragraph_classified<W: std::io::Write>(
    writer: &quick_xml::Writer<W>,
    paragraph: &CT_P,
    source: &quick_xml::events::BytesStart<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### content_control.rs enclosing nodes

Actual source SHA-256 `0b03fa178123a06f1a7c65acaec802056336c27f873617edf48506655f011b85`.

`crates/rdocx-oxml/src/content_control.rs:126`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    original: &[String],
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:944`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:1055`, existing `write_type`:

```rust
pub(crate) fn write_type_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:1132`, existing `write_type_record`:

```rust
pub(crate) fn write_type_record_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    control_type: SdtType,
    original: Option<&TypeElement>,
    role: XmlWriteRole,
    word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:1822`, existing `write_inline_child`:

```rust
pub(crate) fn write_inline_child_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    content_index: usize,
    run: &CT_R,
    role: XmlWriteRole,
    budget: usize,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2182`, existing `replace_accepted_run_segments_in`:

```rust
pub(crate) fn replace_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    replacement: CT_R,
    work: Option<&crate::text::WordOperationWork>,
    emission: Option<&crate::text::FieldXmlEmission>,
    prepared_fields: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2237`, existing `split_accepted_run_segments_in`:

```rust
pub(crate) fn split_accepted_run_segments_in_classified(
    &mut self,
    path: &[AcceptedRunPathSegment],
    offset: usize,
    work: Option<&crate::text::WordOperationWork>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<bool, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2704`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2850`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2860`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:2941`, existing `write_content`:

```rust
pub(crate) fn write_content_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    budget: usize,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:3941`, existing `write_owned_raw_in`:

```rust
pub(crate) fn write_owned_raw_in_classified<W: Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    original: &[String],
    role: XmlWriteRole,
    budget: usize,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/content_control.rs:3984`, existing `write_val_element`:

```rust
pub(crate) fn write_val_element_classified<W: Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    local: &str,
    value: Option<&str>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### drawing.rs enclosing nodes

Actual source SHA-256 `acc5a69b643925ac82e72a179b013fcd9a34e5298860cf7330b321445050c53d`.

`crates/rdocx-oxml/src/drawing.rs:252`, existing `write_doc_pr`:

```rust
pub(crate) fn write_doc_pr_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    id: u32,
    name: Option<&str>,
    description: Option<&str>,
    title: Option<&str>,
    decorative: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:292`, existing `write_wrap_element`:

```rust
pub(crate) fn write_wrap_element_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    wrap: WrapType,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:1265`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:1269`, existing `to_xml_in`:

```rust
pub(crate) fn to_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:1593`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:1597`, existing `to_xml_in`:

```rust
pub(crate) fn to_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:2031`, existing `write_graphic_element`:

```rust
pub(crate) fn write_graphic_element_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    payload: DrawingPayload<'_>,
    cx: Emu,
    cy: Emu,
    name: Option<&str>,
    source_rect: Option<SourceRect>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:2582`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/drawing.rs:2586`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### glossary.rs enclosing nodes

Actual source SHA-256 `75e1627df37b7e8a5d7adc490b67be154d4ebec9b57c5c1363713761683dee88`.

`crates/rdocx-oxml/src/glossary.rs:299`, existing `write_property_slot`:

```rust
pub(crate) fn write_property_slot_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    value: &CT_DocPartPr,
    slot: usize,
    prefix: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/glossary.rs:335`, existing `write_optional_value`:

```rust
pub(crate) fn write_optional_value_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    value: Option<&str>,
    prefix: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/glossary.rs:347`, existing `write_value`:

```rust
pub(crate) fn write_value_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    value: &str,
    prefix: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### ruby.rs enclosing nodes

Actual source SHA-256 `5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21`.

`crates/rdocx-oxml/src/ruby.rs:226`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/ruby.rs:540`, existing `write_start`:

```rust
pub(crate) fn write_start_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<crate::text::RootBindingScope, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/ruby.rs:579`, existing `write_end`:

```rust
pub(crate) fn write_end_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### table.rs enclosing nodes

Actual source SHA-256 `30d040dd74bec49bdc97c790e1cf4a38c35aa6bf3909236c4b7d1a5c505d6ef7`.

`crates/rdocx-oxml/src/table.rs:215`, existing `write_extras_at`:

```rust
pub(crate) fn write_extras_at_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    pos: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:229`, existing `write_boundary`:

```rust
pub(crate) fn write_boundary_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    controls: &[(usize, usize, CT_Sdt)],
    pos: usize,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:394`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>, tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:398`, existing `write_xml_core`:

```rust
pub(crate) fn write_xml_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:409`, existing `write_xml_observed`:

```rust
pub(crate) fn write_xml_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:632`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:636`, existing `to_xml_with_tag`:

```rust
pub(crate) fn to_xml_with_tag_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>, tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:640`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:649`, existing `write_xml_observed`:

```rust
pub(crate) fn write_xml_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:668`, existing `write_edge`:

```rust
pub(crate) fn write_edge_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    tag: &str,
    val: Twips,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:805`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>, tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:809`, existing `write_xml_core`:

```rust
pub(crate) fn write_xml_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:994`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:998`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1007`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1198`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1202`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1516`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1520`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1529`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:1539`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2107`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2111`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2120`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2408`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2412`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2421`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2431`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:2790`, existing `write_revision_xml_at`:

```rust
pub(crate) fn write_revision_xml_at_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    position: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3136`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3140`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3149`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3159`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3907`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3923`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:3933`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4354`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4369`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4379`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4889`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4904`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/table.rs:4914`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    work: &crate::text::WordOperationWork,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### footnotes.rs enclosing nodes

Actual source SHA-256 `097ff0800ba28f91a06f8edfae20e803a6b2bf0f091c553605982d20c26b1100`.

`crates/rdocx-oxml/src/footnotes.rs:216`, existing `write_xml_root_in`:

```rust
pub(crate) fn write_xml_root_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    root_tag: &str,
    item_tag: &str,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/footnotes.rs:232`, existing `write_notes_root_in`:

```rust
pub(crate) fn write_notes_root_in_classified<W: std::io::Write>(
    notes: &[&CT_Footnote],
    writer: &mut Writer<W>,
    root_tag: &str,
    item_tag: &str,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### comments.rs enclosing nodes

Actual source SHA-256 `941249062a1ea55bda1b8be358122ceb94cecfc78b17ee6317533254c9ad60d4`.

`crates/rdocx-oxml/src/comments.rs:219`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/comments.rs:486`, existing `write_comment`:

```rust
pub(crate) fn write_comment_classified<W: Write>(
    writer: &mut Writer<W>,
    comment: &CT_Comment,
    work: Option<&crate::text::WordOperationWork>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/comments.rs:604`, existing `write_raw_at`:

```rust
pub(crate) fn write_raw_at_classified<W: Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    position: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### run_properties.rs enclosing nodes

Actual source SHA-256 `3784fa75d8bf66aee32ff74e0312c10e3fe5dc0d50a2e78aec60983c175a2637`.

`crates/rdocx-oxml/src/run_properties.rs:441`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:517`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1810`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1814`, existing `to_xml_with_word_override`:

```rust
pub(crate) fn to_xml_with_word_override_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1828`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1850`, existing `write_paragraph_mark_xml_role`:

```rust
pub(crate) fn write_paragraph_mark_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    foreign_word_namespace: Option<&str>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:1871`, existing `write_xml_role_core`:

```rust
pub(crate) fn write_xml_role_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    context: &crate::text::PropertyReplayContext<'_>,
    mode: RPrWriteMode,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3038`, existing `write_modeled_record`:

```rust
pub(crate) fn write_modeled_record_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    context: &crate::text::PropertyReplayContext<'_>,
    mode: RPrWriteMode,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3472`, existing `write_word_toggle`:

```rust
pub(crate) fn write_word_toggle_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    local: &str,
    value: bool,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    retained: &[(String, String)],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3526`, existing `write_word_value`:

```rust
pub(crate) fn write_word_value_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    local: &str,
    value: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3545`, existing `write_rpr_with_positioned_raw`:

```rust
pub(crate) fn write_rpr_with_positioned_raw_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    generated: &[u8],
    rpr: &CT_RPr,
    mode: RPrWriteMode,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/run_properties.rs:3778`, existing `write_rpr_raw_before`:

```rust
pub(crate) fn write_rpr_raw_before_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    rpr: &CT_RPr,
    raw_order: &[usize],
    raw_index: &mut usize,
    before: (u8, usize),
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### paragraph_properties.rs enclosing nodes

Actual source SHA-256 `f5684a8509c93b7ef1d41b86778cc2776dc719fd13e309d5cce1cb2f1805b738`.

`crates/rdocx-oxml/src/paragraph_properties.rs:228`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:810`, existing `write_num_pr_transformed_leaf`:

```rust
pub(crate) fn write_num_pr_transformed_leaf_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:917`, existing `write_num_pr_leaf`:

```rust
pub(crate) fn write_num_pr_leaf_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    original: Option<u32>,
    current: Option<u32>,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:1000`, existing `write_num_pr_extras`:

```rust
pub(crate) fn write_num_pr_extras_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extras: &[(usize, usize, Vec<u8>)],
    boundary: usize,
    scrub_local: Option<(&[u8], &[String])>,
    context: &crate::text::PropertyReplayContext<'_>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2034`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2038`, existing `write_xml_role`:

```rust
pub(crate) fn write_xml_role_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2047`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:2057`, existing `write_xml_role_core`:

```rust
pub(crate) fn write_xml_role_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    positioned: bool,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3221`, existing `write_modeled_record`:

```rust
pub(crate) fn write_modeled_record_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3517`, existing `write_justification`:

```rust
pub(crate) fn write_justification_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    value: ST_Jc,
    context: &crate::text::PropertyReplayContext<'_>,
    retained: &[(String, String)],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3550`, existing `write_ppr_with_positioned_raw`:

```rust
pub(crate) fn write_ppr_with_positioned_raw_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    generated: &[u8],
    ppr: &CT_PPr,
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/paragraph_properties.rs:3784`, existing `write_ppr_raw_before`:

```rust
pub(crate) fn write_ppr_raw_before_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    ppr: &CT_PPr,
    raw_order: &[usize],
    raw_index: &mut usize,
    before: (u8, usize),
    context: &crate::text::PropertyReplayContext<'_>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### numbering.rs enclosing nodes

Actual source SHA-256 `06559344185e57f3ac9e8fbdac6da0b0d03efe3cd37f1acdde3291ed16a04e2c`.

`crates/rdocx-oxml/src/numbering.rs:463`, existing `prefixed_start_in`:

```rust
pub(crate) fn prefixed_start_in_classified<'e, 'input>(
    element: &'input BytesStart<'_>,
    prefix: &str,
    emission: Option<&'e crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<crate::text::FieldXmlStart<'e, 'input>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:492`, existing `rewrite_generated_prefix_in`:

```rust
pub(crate) fn rewrite_generated_prefix_in_classified(
    raw: &[u8],
    prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:515`, existing `write_rewritten_prefix`:

```rust
pub(crate) fn write_rewritten_prefix_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:551`, existing `write_xml_events`:

```rust
pub(crate) fn write_xml_events_classified<W: std::io::Write>(
    writer: &mut Writer<W>, raw: &[u8],
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:561`, existing `write_extras_at`:

```rust
pub(crate) fn write_extras_at_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    position: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:917`, existing `typed_leaf_start_observed_in`:

```rust
pub(crate) fn typed_leaf_start_observed_in_classified<'e, 'input>(
    element: &'input BytesStart<'_>,
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    emission: Option<&'e crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(crate::text::FieldXmlStart<'e, 'input>, bool), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1046`, existing `write_typed_leaf_raw`:

```rust
pub(crate) fn write_typed_leaf_raw_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1056`, existing `write_typed_leaf_raw_in`:

```rust
pub(crate) fn write_typed_leaf_raw_in_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1075`, existing `write_typed_leaf_raw_observed_in`:

```rust
pub(crate) fn write_typed_leaf_raw_observed_in_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    output_word_prefix: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesNumberingLeafObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:1478`, existing `project_word_element`:

```rust
pub(crate) fn project_word_element_classified(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    inherited_prefixes: &[String],
    writer: &mut Writer<Vec<u8>>,
    kind: PropertyKind,
    depth: usize,
    has_producer: &mut bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2566`, existing `merge_tabs_source_in`:

```rust
pub(crate) fn merge_tabs_source_in_classified(
    original: &[u8],
    current: Option<&crate::borders::CT_Tabs>,
    forced_occurrence: Option<usize>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2575`, existing `merge_tabs_source_observed`:

```rust
pub(crate) fn merge_tabs_source_observed_classified(
    original: &[u8],
    current: Option<&crate::borders::CT_Tabs>,
    forced_occurrence: Option<usize>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2662`, existing `write_tabs_snapshot`:

```rust
pub(crate) fn write_tabs_snapshot_classified<W: std::io::Write>(
    generated: &mut Writer<W>,
    current: &crate::borders::CT_Tabs,
    original_typed: &crate::borders::CT_Tabs,
    overlay: &OccurrenceOverlay,
    forced_occurrence: Option<usize>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2719`, existing `merge_direct_tab_attributes`:

```rust
pub(crate) fn merge_direct_tab_attributes_classified<'e>(
    original: &BytesStart<'_>,
    generated: &[u8],
    inherited_prefixes: &[String],
    emission: Option<&'e crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<crate::text::FieldXmlStart<'e, 'static>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2876`, existing `merge_repeated_property_with_work_in`:

```rust
pub(crate) fn merge_repeated_property_with_work_in_classified(
    original: &[u8],
    generated: &[u8],
    word_prefixes: &[String],
    kind: PropertyKind,
    depth: usize,
    generated_sources: Option<&[Option<usize>]>,
    preservation: (
    &PreservationPrefixes,
    bool,
    Option<&crate::text::FieldXmlEmission>,
    Option<&crate::styles::StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(Vec<u8>, usize), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:2949`, existing `write_repeated_property`:

```rust
pub(crate) fn write_repeated_property_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    original: &[u8],
    generated: &[u8],
    word_prefixes: &[String],
    kind: PropertyKind,
    depth: usize,
    generated_sources: Option<&[Option<usize>]>,
    preservation: (
    &PreservationPrefixes,
    bool,
    Option<&crate::text::FieldXmlEmission>,
    Option<&crate::styles::StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<usize, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/numbering.rs:3237`, existing `write_level_property`:

```rust
pub(crate) fn write_level_property_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    property: LevelProperty<'_>,
    preservation: Option<(LevelProperty<'_>, &[u8], &[String])>,
    word_prefix: &str,
    preservation_prefixes: &PreservationPrefixes,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### borders.rs enclosing nodes

Actual source SHA-256 `465106f21495849fece5fe3f289a4ff0bacd616ba93ff730070cbc0786dc0b88`.

`crates/rdocx-oxml/src/borders.rs:247`, existing `write_snapshot`:

```rust
pub(crate) fn write_snapshot_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    local: bool,
    include_retained: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:268`, existing `snapshot`:

```rust
pub(crate) fn snapshot_classified(
    &self,
    name: &str,
    local: bool,
    include_retained: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:288`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>, tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:298`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:309`, existing `write_xml_in_observed`:

```rust
pub(crate) fn write_xml_in_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<(
    &crate::styles::StylesWriterObservation<'_>,
    crate::styles::StylesLayerFamily,
    u8,
    )>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:645`, existing `merge_source_in`:

```rust
pub(crate) fn merge_source_in_classified(
    raw: &[u8],
    original_selected: &[u8],
    selected: Option<&Self>,
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:662`, existing `merge_source_observed`:

```rust
pub(crate) fn merge_source_observed_classified(
    raw: &[u8],
    original_selected: &[u8],
    selected: Option<&Self>,
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:708`, existing `snapshot`:

```rust
pub(crate) fn snapshot_classified(
    &self, emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:726`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:730`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:740`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:1108`, existing `to_xml`:

```rust
pub(crate) fn to_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:1111`, existing `write_xml_role_in`:

```rust
pub(crate) fn write_xml_role_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/borders.rs:1121`, existing `write_xml_role_observed`:

```rust
pub(crate) fn write_xml_role_observed_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&crate::styles::StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### styles.rs enclosing nodes

Actual source SHA-256 `f8ff259ac225091d44ea577a90a38aa0241fc8a734109b198979c004aa6b4d1b`.

`crates/rdocx-oxml/src/styles.rs:5850`, existing `merge_defaults_scalar_attributes_in`:

```rust
pub(crate) fn merge_defaults_scalar_attributes_in_classified(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: Option<&Vec<u8>>,
    inherited: &[String],
    selected: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/styles.rs:6034`, existing `merge_style_border_source_observed`:

```rust
pub(crate) fn merge_style_border_source_observed_classified(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: &[u8],
    inherited: &[String],
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut StylesWriterObservation<'_>>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<Vec<u8>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/styles.rs:6091`, existing `write_style_border_source`:

```rust
pub(crate) fn write_style_border_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: &[u8],
    inherited: &[String],
    selected_owner: bool,
    context: (
    Option<&crate::text::FieldXmlEmission>,
    Option<&mut StylesWriterObservation<'_>>,
    ),
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### properties.rs enclosing nodes

Actual source SHA-256 `6a6830c098f8e8ceb4521dfaba605c98610abe4f616ba357789f2debb4f47dc1`.

`crates/rdocx-oxml/src/properties.rs:276`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: std::io::Write>(
    &self, writer: &mut Writer<W>, tag: &str,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/properties.rs:286`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    name: &str,
    role: crate::text::XmlWriteRole,
    source_context: Option<&[(&str, &str)]>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/properties.rs:320`, existing `write_xml_core`:

```rust
pub(crate) fn write_xml_core_classified<W: std::io::Write>(
    &self,
    writer: &mut Writer<W>,
    e: crate::text::FieldXmlStart<'_, '_>,
    word_prefix: &str,
    include_retained: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/properties.rs:707`, existing `write_toggle`:

```rust
pub(crate) fn write_toggle_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    tag: &str,
    value: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/properties.rs:715`, existing `write_toggle_source`:

```rust
pub(crate) fn write_toggle_source_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    local: &str,
    value: bool,
    source_context: Option<&[(&str, &str)]>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/properties.rs:730`, existing `write_toggle_core`:

```rust
pub(crate) fn write_toggle_core_classified<W: std::io::Write>(
    writer: &mut Writer<W>,
    start: BytesStart<'_>,
    word_prefix: &str,
    value: bool,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

#### math.rs enclosing nodes

Actual source SHA-256 `3c9cac7941b05ee13468a24a7c73a15c332fa867969e3ec3d7b226c129966fe5`.

`crates/rdocx-oxml/src/math.rs:91`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    declare_math: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:185`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    declare_math: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:266`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:395`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:471`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:620`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:753`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:842`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:912`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:962`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1033`, existing `write_three_argument_script`:

```rust
pub(crate) fn write_three_argument_script_classified<W: Write>(
    writer: &mut Writer<W>,
    root_tag: &str,
    property_tag: &str,
    base: &MathArgument,
    subscript: &MathArgument,
    superscript: &MathArgument,
    alignment: Option<bool>,
    preservation: &Preservation,
    pre: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1159`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1245`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1367`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1497`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1641`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1767`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:1866`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2024`, existing `write_xml`:

```rust
pub(crate) fn write_xml_classified<W: Write>(
    &self, writer: &mut Writer<W>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2028`, existing `write_xml_in`:

```rust
pub(crate) fn write_xml_in_classified<W: Write>(
    &self,
    writer: &mut Writer<W>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2168`, existing `write_run_properties`:

```rust
pub(crate) fn write_run_properties_classified<W: Write>(
    writer: &mut Writer<W>,
    value: &MathRunProperties,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2249`, existing `write_property_container`:

```rust
pub(crate) fn write_property_container_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    properties: &[Property<'_>],
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2264`, existing `write_math_text`:

```rust
pub(crate) fn write_math_text_classified<W: Write>(
    writer: &mut Writer<W>,
    text_value: &str,
    parent: &Preservation,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2421`, existing `write_leading_property_container`:

```rust
pub(crate) fn write_leading_property_container_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    properties: &[Property<'_>],
    preservation: &Preservation,
    emit: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<usize, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2441`, existing `write_leading_property_container_before_raw`:

```rust
pub(crate) fn write_leading_property_container_before_raw_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    properties: &[Property<'_>],
    preservation: &Preservation,
    emit: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<usize, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2462`, existing `write_property_container_from_parent`:

```rust
pub(crate) fn write_property_container_from_parent_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    properties: &[Property<'_>],
    parent: &Preservation,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2485`, existing `write_property_container_with_preservation`:

```rust
pub(crate) fn write_property_container_with_preservation_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    properties: &[Property<'_>],
    preservation: &Preservation,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2548`, existing `write_property`:

```rust
pub(crate) fn write_property_classified<W: Write>(
    writer: &mut Writer<W>,
    property: &Property<'_>,
    preservation: &Preservation,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2565`, existing `write_new_property`:

```rust
pub(crate) fn write_new_property_classified<W: Write>(
    writer: &mut Writer<W>,
    property: &Property<'_>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2579`, existing `write_property_leaf`:

```rust
pub(crate) fn write_property_leaf_classified<W: Write>(
    writer: &mut Writer<W>,
    property: &Property<'_>,
    raw: &[u8],
    inherited: &[(String, String)],
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2614`, existing `write_raw_tail`:

```rust
pub(crate) fn write_raw_tail_classified<W: Write>(
    writer: &mut Writer<W>,
    preservation: &Preservation,
    from_slot: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2774`, existing `write_container`:

```rust
pub(crate) fn write_container_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    preservation: &Preservation,
    children: impl FnOnce(&mut Writer<W>) -> Result<()>,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2788`, existing `math_start`:

```rust
pub(crate) fn math_start_classified<'e>(
    tag: &str,
    preservation: &Preservation,
    declare_math: bool,
    emission: Option<&'e crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<crate::text::FieldXmlStart<'e, 'static>, crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2822`, existing `write_math_end`:

```rust
pub(crate) fn write_math_end_classified<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    emission: Option<&crate::text::FieldXmlEmission>,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

`crates/rdocx-oxml/src/math.rs:2835`, existing `write_raw_slot`:

```rust
pub(crate) fn write_raw_slot_classified<W: Write>(
    writer: &mut Writer<W>,
    preservation: &Preservation,
    slot: usize,
    output: crate::text::OutputOutcomeMode,
) -> std::result::Result<(), crate::text::SourceCopyFailure>;
```

### Actual enclosing edges and ordinary terminal cuts

The inventory is the concrete propagation boundary, not a claim that every named public ordinary adapter is a new implementation body. The actual entered graph and its permitted cuts are:

| Current source edge | Concrete nested chain with original operands preserved | Discriminator |
|---|---|---|
| text.rs11127/23150 | CT_RPr/CT_PPr role cores, modeled records, positioned raw writers, paragraph-mark mode, numPr leaf/extras, border/tab, toggle/value and retained raw replay | Existing P01-P04 and P07-P08 |
| paragraph_properties.rs2584/2586, run_properties.rs2717/2719, table.rs1827/1829/3348/3350 | CT_Shd::write_xml_in -> write_xml_core in properties.rs with the actual same writer, role, local name, source context and optional emission | New P09 actual retained shading fallback |
| run_properties.rs2750/2933, paragraph_properties.rs2233 and run_properties.rs3520/3522 | CT_FitText/CT_EastAsianLayout write_xml, CT_FramePr::to_xml, word toggle/value and properties.rs write_toggle/source/core | New P10 actual compound property and false toggle |
| paragraph_properties.rs3163 | CT_SectPr::write_xml_role_observed -> story-reference boundaries/raw-position replay, CT_NoteProperties observed/core/retained children, CT_PageBorders -> border edges, CT_PageNumberType -> replace_page_number_start_in and actual doc-grid closure, all inside existing document.rs | New P11 genuine identity/raw and changed branches |
| text.rs30535 onward, equation at30607 | Paragraph boundary -> actual control, revision, marker, hyperlink and OfficeMath::write_xml_in at math.rs266 with actual same writer and emission | New P12 actual scoped equation |
| math.rs266 variant dispatch | CT_OMath/CT_OMathPara -> MathExpression -> real run, fraction, scripts, radical, matrix, limits, nary, delimiter, accent/bar/group/border/box/function/phantom/equation-array nodes -> argument/container, run properties/text, preserved property/leaf, math_start/end and raw-tail/raw-slot | New P12 genuine nested argument/property and preserved raw slot |
| source_model_document/body_item, notes/comments and final Word roots | Existing document/body dispatch -> tables/rows/cells/properties, drawings/graphic payload, controls/revisions/ruby, actual note/comment bodies and retained final-root transport | Original complete-surface P06/P14 and every original A-ID |
| Namespace, formatting and reconstruction roots | Actual root/raw binding/record, accepted run/paragraph segments, revision/control/placeholder helpers and actual FieldXmlStart/FieldXmlEmission primitives | Original namespace/model/format cases and new P13 enclosing census |

Every entered classified producer uses its corresponding substantive typed core down to the immediate actual XML event or direct-I/O conversion. An ordinary terminal cut is valid only when the actual call cannot reserve normalized work and cannot receive the real normalized writer or emission. A missing constructor alone is not a cut. Pure parsers, namespace/attribute validators, arithmetic and metadata queries retain their old ordinary Result and become Other at their exact original question-mark point. They never receive the marker or inspect a later refusal flag.

The independent numbering document/abstract/level serializers at numbering.rs3957 onward use their own Vec and no emission, and remain ordinary before their actual caller performs a subsequent selected emission. Selected prefix/tabs/repeated-property/typed-leaf paths below3600 are included. Independent whole Styles/default document serialization remains ordinary. Actual emission-bearing scalar/default merge and border merge bodies are included. StylesWriterObservation admission/position/layer errors stay ordinary and actual styles-first precedence/completion/invalidation remains exact. Raw capture in oxml-core keeps its protected capture signature and actual own output, with no private Word failure type crossing the lower dependency boundary. Header/footer package root readers, commentsExtended, settings, theme and font/web settings are outside these normalized producer roots. Their independent output/error remains ordinary and their actual caller owns later selected emission. Math cannot use that exclusion because the actual parent supplies the genuine caller writer/emission directly.

### Concrete shading substantive body and ordinary adapter

CT_Shd::write_xml_in_classified CONTAINS the original properties.rs286 source/publication body. Source or scoped property Publication creates the same actual word start/local-name selection with the same optional emission, stages the existing extra_attributes in original order, qualifies against actual explicit source_context, and checks retained expanded attributes against the same genuine destination bindings. It then invokes write_xml_core_classified with the real resulting FieldXmlStart, actual prefix and include_retained=false. Ordinary Publication constructs the same named start and invokes the same core with prefix=w and include_retained=true. No generated Source, origin, source span, model root or replacement attribute bag is fabricated.

The substantive core preserves original retained attributes, val, color, themeColor, themeTint, themeShade, fill, themeFill, themeFillTint and themeFillShade in exactly that order. Keep actual two-byte hex conversion and UTF-8 Result order. WORD_COMPOUND_EVENT_MATERIALIZATIONS increments at its original point and the identical empty event is emitted once. Every guarded FieldXmlStart operation invokes the substantive classified reservation at its original point. A reached normalized failure remains the actual private SourceCopyFailure. The actual event terminal converts immediately via from_xml_write, and actual direct-I/O terminal immediately via from_io_write. No private marker crosses an OxmlError-only helper. From<OxmlError> remains Other-only. No public text, sticky query or callback is authority for a normalized cause.

The public ordinary adapter is still exactly CT_Shd::write_xml<W: std::io::Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()>. It selects Publication, source_context=None, emission=None and Legacy for the same substantive core, then returns the actual contained old error with into_old_error. Existing ordinary crate-private write_xml_in and write_xml_core retain their exact signatures. The actual classified paragraph/table shading and run fallback use their actual typed substantive callee with their original role/context/emission. The original no-extra-attributes run optimization keeps its old condition and order. Do not force it into the fallback just to observe a failure. Styles emitted/completed bookkeeping follows the same old successful event boundary and failure/invalidation exits. No public shading method or new allowance is selected.

The same literal adapter/error rule applies to the listed compound, toggle, section and Math bodies. Math preserves fixed m-prefix safety, real declare_math booleans, inherited retained declarations, all expression/schema order and opaque property/raw multiplicity. Sections preserve original versus emitted declaration handback, root records, real story-reference anchors, r-prefix selection and optional Styles observer. Page-number output preserves unchanged raw reuse before transformation, actual changed bytes, existing check_raw and the same prepaid lease before actual write_all.

Enclosing closures are included explicitly. document.rs13410 write_doc_grid returns std::result::Result<(), SourceCopyFailure>, captures the same actual outer mode/observer and immediately converts actual event failure. text.rs6179 recipe chunk write has the same typed result and same synchronous borrowed prepaid lease before direct-I/O conversion. revision.rs1317 emit and placeholder.rs652 replay keep substantive work and old catch/fallback ordering with their typed child outcomes. Pure arithmetic, parser and metadata closures remain ordinary at their existing point. A swallowed failure dies there and cannot tag a later error. A custom generic Writer error without the genuine private marker remains ordinary. The first producer cause and old second writer_error payload remain separate.

### Work, tests and remaining qualification

This transport adds no source scan, getter, parser, callback, snapshot, registry entry, root identity or publication. Preserve actual successful String/Vec formatting/capacities, retained buffers, event materialization counts and literal lease scopes. The only new stored mode is the already selected enum in NormalizedWordOutput. Count the actual failure-owned marker/Arc, old payload ownership, helper/drop work and lease release once. Stack enums and observers grant no funding or Source credit. Actual success/failure-path capacity, clone, wrapper and drop measurements remain required rather than inferred allocator/RSS proof.

Add these genuine discriminators without replacing original Q560 or Q1670 P01-P08, A-IDs or local/final acceptance rows:

| ID | Genuine input and required observation | Wrong implementation rejected |
|---|---|---|
| Q1670-P09 | Paragraph/table shading with a retained qualified producer attribute and run fallback with nonempty extra_attributes. Use genuine Source and reachable scoped Publication contexts/emission. Preserve exact successful XML, attribute order, unknown data and materialization count. Reach actual nested work failure, preserve its typed cause/actual old payload and keep both public exits marker-free | Optimized-run-only coverage, excluded shading, flattening or marker bridge through ordinary helper |
| Q1670-P10 | Actual FitText/EastAsianLayout/FramePr retained fallback and false toggle in a selected property stack. Preserve actual earlier namespace/retained-attribute competitor and independent custom-writer error. Genuine None emission has no fabricated capture, root or allowance | Omitted compound helper, changed ordinary error/priority or fabricated sink |
| Q1670-P11 | Actual paragraph sectPr with note property, page border and page-number retained/raw sibling, including parsed-start identity and genuine changed-start routes. Assert actual typed event/direct-I/O failure, custody, schema order, observer completion and same prepaid scope | Missing document child core, conversion after ordinary bridge or moved lease |
| Q1670-P12 | Real equation at a selected scoped paragraph boundary, actual supported expression/argument, retained property attribute and raw slot. Preserve successful XML/model meaning. Reach actual normalized failure via its actual child writer. Earlier ordinary malformed/namespace/input errors remain ordinary | Math omitted, treating actual normalized writer as independent Vec or private marker leak |
| Q1670-P13 | Reconcile actual source/caller/cfg and adapter dispositions against every inventory node. Exercise each distinct direct XML/I/O conversion, actual optional catch and real constructor family. Record genuinely unreachable combinations and actual admitted failures separately | Constructor-only closure, hidden enclosing ordinary bridge, ignored tag leakage, generic writer misattribution or changed branch precedence |

Mutants omit shading or Math propagation, route one compound/section child through an ordinary adapter, flatten before a real old catch, leak a marker across an ordinary boundary or alter actual materialization/lease order. A kill requires actual semantic failure of a named admitted case. Compilation/setup failure, fabricated marker/refusal or unavailable genuine admission supplies no kill.

This concrete inventory closes the enumerated current enclosing-boundary contract omission. It is not successful Rust, execution, full source/cfg qualification or approval. Actual caller/initializer/cfg/borrow/type/protected-width census and different review remain mandatory. Public39, all original acceptance rows, G3/G4 ownership/funding staging, one materialization, immutable provenance and later authenticated same-key G0 spending stay unchanged. INT-approved F362 mechanism is a provider design contract only. Actual integrated F362 LOCAL and completed formal ancestry still block F353 implementation. This draft does not satisfy that barrier.


### Frozen amendment provenance

The prior draft was477624 bytes, SHA-256 3d33803052c81e7965dc5fe21b06f9d7938a5aef9ca611f266c8ec0ae5266172. Its historical content and ended review reports are preserved, with only the explicit current17-to19 scope references corrected. Current source hashes for the complete18 Word modules are pinned above. The direct source-signature census contains309 nodes, including unchanged ordinary adapter dispositions. That static inventory supplements the full graph and terminal-cut argument rather than claiming309 executed cases or309 new wrapper bodies.

F362 approval commit1564a5a8 records the approved sole-plan SHA-256 88872e56cc7eb8993b5ff8d1f57808fda3bec5933f235fd3881dbfb8120ec585. Its operative mechanism is the independently reviewed5a5cc217 contract, changed only in status and approval provenance. This is approved provider design, never implementation or actual LOCAL. The F353 implementation barrier and all G3/G4/source/funding obligations remain mandatory.

Only this sole F353 plan changed during remediation. An initial local signature-authoring assertion rejected a qualified Result alias before any plan write. The corrected alias-aware source extraction completed. No product source, shared status/ledger, new tracked file, compiler, runtime, commit or approval action occurred. Scoped prose and diff checks pass. Return to the integrator for different affected contract pass3.


## Q1680 current operative closure reconciliation

This is the one CURRENT reconciliation for whole-contract pass1 D1, registered Q-S961-INT-1680. The ended report `.claude/reviews/F-X353-whole-contract-pass-1.md` remains unchanged. The reviewed predecessor was619159 bytes, SHA-256 cb030ffff4150d8a0f108609f827066323a0f8d5c21d1f837927f3daa07b7370. Its former line references below identify that frozen text, not moving current line numbers. The historical clauses remain in this sole plan to preserve their actual investigation limits. They are not simultaneous contradictory current approval conditions.

This section supersedes only the enumerated old factual design-approval stops and obsolete provider-design state. It does not supersede any original acceptance result, error ordering, funding equation, source invariant, mandatory positive, risk rider or actual dependency-completion gate. The current design is prospective. An INT-adopted algorithm choice is evidence of a selected contract, never evidence that its implementation, ownership, resource bound or runtime has succeeded. No experimental API or failed characterization becomes canonical.

### Explicit mapping from historical stops to selected current contract

| Historical stop in the frozen predecessor | Current selected mechanism and what the choice resolves | Evidence that remains required and the gate that owns it |
|---|---|---|
| Former9, exact per-Field demand and pre-debit ownership remain under investigation, approval prohibited until that factual gate closes | The adopted Complete-image and scalar bridge direction, Governing final callable consolidation, Q739/Q744/Q748 prepared measurement handback, G4 prepared transaction and Q745/Q750 live handback select an explicit algorithm. Exact OriginalFieldKey/facts/current proof and FieldDemandSegment owner or Unknown partition select demand. Actual physical input union is separate from exclusive contribution image and from current output demand. Base pays Unknown first, then only each exact key pays its own demand. The contract no longer waits for an unspecified owner algorithm or a part-pooled prototype to become correct | At claim authenticate actual provider/source ancestry and current-callable census. During source preparation prove actual current emitter/partition/constructor/frame and same-key ownership, protected widths and every real Arc owner/caller. Before provider LOCAL measure real work/storage/failure paths and run A1-A10 plus selected G3/G4 and Native dispositions. No implementation or successful exact demand is asserted now |
| Former85, actual Native copied-header identity forwarding and coalesced coverage not demonstrated, Stage1/Stage3 required before interface selection | The selected concrete forwarding/seed contracts, exact final public callables and Q560 public39 replace the former provisional three signatures. Immutable facts/current Weak, complete original image, real prepared parser/capture relation and the existing Source map transport distinguish owner identity from unioned admission. The related note/header Source caller retains actual package/model/Source Arc custody and finite locators, with genuine current borrow/revalidation. Generated/shared/nested/opaque gaps remain Unknown, never an enclosing Field key. Stage1/Stage3 are therefore concrete implementation qualification for the chosen mechanism, rather than a prerequisite to choose an undefined API | Source must demonstrate actual copied-header and related-note/Source transport through all relevant constructors, slices, assembly/repeat, closure and final current readers. F353 LOCAL proves provider owner/demand behavior and genuine A-only/B-only/mixed refusal. F333's later actual provider-ancestor consumer gate proves its entire original Native denominator, including first/late copies and binding custody. F339 provenance remains an independent final rider. F333 completion is not a new prerequisite cycle for F353 design or provider LOCAL |
| Former101, private pre-debit emitter trace, exact callable/lock/error policy required before interface approval | G3-B2 selects complete-old-owner error priority, typed Allocation/Size with Size dominance, standalone Pending old-only reserve and joined Pending temporary semantics. G4 and the actual prepared producer distinguish QualifiedPrepared from OldAlreadyReserved. Q745 stages every newly fallible metadata/capacity action before caller choice, then consumes a noncloneable packet, revalidates actual live owners under registry-release-before-normalization order and commits/fills one actual reserved buffer without a later Result or callback. Q750 selects the separate authenticated later scalar route with G=0. Exact private `field_owned_scalar_emission` uses its real Field and ProducerCallFrame, not raw enclosing ownership. The current signatures/error/lock protocol are selected, not deferred to another unspecified investigation | Actual source must locate each real NormalizedWordOutput and FieldXmlEmission reserve/write boundary, preserve old local/sticky/arithmetic/map/capture errors and reached partial effects, and prove the no-new-fallible-step seam. Complete current shared-owner/method/Drop/caller, type/borrow/cfg, lock and capacity evidence is required before source qualification/LOCAL. If actual source needs a new fallible metadata action after choice, that is a mechanism defect requiring design correction, not an error to disguise or an allowance to widen |
| Former249, resolving factual lifecycle gate is required for contract closure | The selected exact recipe, prepared measurement/final Summary, G3 failure dispositions, G4 touched-row one-buffer transaction, Q745 fixed-B live seam, Q750 later same-key spending and Q560/Q1670 typed cause/enclosing-emitter closure now define the lifecycle to implement. The old request to discover and select that lifecycle is superseded by these adopted prospective choices. This resolves the ambiguity between an undefined design and an unimplemented design. It does not treat partial probes or clean affected reviews as whole approval | Whole-contract pass2 must independently assess this complete operative plan. Actual source feasibility and all original semantic/resource/old-error tests remain qualification obligations. A new proven missing callable, unsupported mandatory case, contradictory lifecycle or incomplete material policy reopens design closure before approval or implementation continuation. Status stays draft until INT approval after the required independent review |
| Former135, F362 is draft with unresolved sufficient reuse domain, so F353 cannot be approved or claimed | Current F362 design is approved at commit1564a5a8, sole-plan SHA-256 88872e56cc7eb8993b5ff8d1f57808fda3bec5933f235fd3881dbfb8120ec585. Its operative mechanism is exactly the independently reviewed5a5cc217 contract, with approval metadata only changed. The current approved provider contract may support prospective F353 design approval. Experimental provider source or old runtime does not supply its implementation | F353 CLAIM/START still requires actual integrated F362 LOCAL and completed formal ancestor status, plus F331/F360 exact completed source ancestry. No F362 implementation, LOCAL or sufficient-runtime proof is asserted by its design approval. Revalidate actual plan/source revisions at claim. F333 must consume the genuinely completed integrated provider. No dependency is marked done here |

### Exact lifecycle and funding boundaries retained

The original A1-A10 remain fully operative, including disjoint and nested owner discrimination, shorter/longer/kept physical target edits, generated/unadmitted negatives, quoted/entity/split lexical preservation, replay versus distinct actual copies, early and late materialization, meaningful semantic mutants and the entire F333 consumer denominator. Public39, the309-node private typed/enclosing closure and the19-file scope remain exact. Nothing in Q1680 adds a new allowance, source kind, public method, marker, callback or registry.

Contribution identity, immutable original image, current producer relation and actual output demand remain four different facts. Complete Simple and isolated Complex images come from the actual successful selected scanner and final shape-sensitive Summary. A copy earns only after real successful qualified materialization, once for that actual buffer. Requests, prepared measurements, repeated events, clones, drops, no-copy movement and failed or unqualified Pending temporary copies earn zero. Late failure/pruning preserves only entitlement already genuinely earned under the standing rule.

G3 retains complete old-owner Results and reached partial effects before new metadata refusal at its expressly selected boundaries. Unsupported/Unknown does not mean Allocation/Size. Standalone Pending performs its genuine one old-only reservation before refusal without materialization. Joined Pending may perform its actual unqualified temporary to preserve later old errors, with zero outward qualified Source, new grant or input role. These are chosen finite error policies, not proof of a universal old-error ordering across every higher Native caller. Their exact public new-call and note-loader boundaries remain as already selected.

G4 stages every touched owner row, checked input-union change, exact demand segment, contribution, real map/event capacity and single actual destination before caller choice. Qualified completion consumes the one packet. It revalidates actual current owner, active part, generation, sticky state and balances with registry released before normalization, commits allowance L+U+sum(C), emitted E+D and residual B+G-C atomically under the genuine owner, then fills reserved bytes without a new allocation, getter, parser, callback, Result or metadata failure. Unknown demand is base-paid first. Credit conversion is consumed in the same reservation, with no global free surplus for unrelated keys. OldAlreadyReserved retains its distinct original once-reserved continuation and G=C=0.

Q745 does not assume that an outer mutable operation isolates existing Arc-backed normalized state. Its immediate handback selects actual enforced structural/balance exclusion, staged complete owner domain and fixed B=B0 until consuming completion/drop. Actual retained scalar/cursor duties remain and all real owners must enforce that seam. Outside it, Q750 preserves later authenticated same-key scalar demand with G=0, no ledger insertion/rekey/contribution and base-first spend under the same genuine normalized mutex. Current Field/frame/demand proof and exact once-prepaid transport are still required. A callback occurs only after releasing normalization. No registry/capture lock is acquired below normalization.

### Genuine stops that are not erased

The actual implementations and type/borrow/cfg/caller/storage/runtime proofs are absent, not silently classified as successful. Their absence alone does not make the selected prospective algorithm undefined or require all future runtime before design approval. Conversely a concrete counterexample showing the selected owner domain, inside-root generated-byte relation, real required endnote/late-import positive, prepared-append capacity, live shared-owner restriction or current producer relation cannot satisfy a mandatory case is a real design stop. It needs a concrete additional mechanism and different assessment. Do not turn that required positive into Unknown, broaden credit, suppress a new failure, fake an available API or call it merely a pending test. Existing explicit conditional coverage stops therefore remain exactly conditional, with their actual-input/cause proof burden intact.

The remaining gate sequence is independent whole-contract pass2, INT design approval if clean, actual provider ancestry and F362 LOCAL before claim, genuine source preparation/implementation with current-source feasibility and protected/cfg inventory, actual RED/GREEN/discriminating budgets/failure paths, different microscope to0D/0S/0N and scoped provider LOCAL, then the named actual Native/installed/full integrated riders. Original HLD/API/SemVer and immutable49 harness duties remain. This sequence changes no story status or shared ledger.

Q1680 remediation END. Only the sole plan is amended. No product source, new tracked file, compiler/runtime, status, commit or approval action occurred. Return the frozen draft to the integrator for genuinely independent whole-contract pass2.

## S96.2 draft reconciliation for the integrated producer surface

The source at `975fed0f1` has 57 inherent public ScopedWordOperation
methods, compared with 45 at the approved source pin `60ee12c1f`.
The public table above needs to account for the ten outcomes below.
Existing operations keep their operands, receiver, success types and
flattened error behavior. A typed path shares the actual producer, using
the nested Result and private refusal classification selected in this plan.

| Current operation | Actual successful result | Required producer behavior |
|---|---|---|
| prepare_template_field_from_read_with_preservation | Field and optional ScopedFieldReadPreservation | Return preservation from the real prepared Field and its current installed read. |
| discover_original_template_textboxes_from_read | Optional list of text boxes | Preserve None and the old precedence of read, validation, prefix write and actual literal rewrite. |
| compose_childless_template_item | ScopedWordSource | Keep the single paid selection and existing assembly validation. Carry the selected map and bytes without another copy. |
| wrap_fragment_identity_source | ScopedWordSource | Keep admitted fragment and namespace publication tied to the existing Body and Field accounts. |
| compose_pending_related_template_owner | PendingRelatedTemplateOwner | Keep the zero-copy admission and qualified replacement range. A reached sticky failure retains its policy. |
| compose_pending_related_template_part | ScopedWordSource | Consume the actual pending owner and publish once at the existing reservation. |
| source_document_with_read_identity | CT_Document and ScopedDocumentReadIdentity | Install both results together in the same read. Preserve identity retirement and foreign-operation checks. |
| format_related_template_paragraph | RelatedTemplateParagraph | Preserve the chosen deferred or eager producer and the first failure at its actual seat. |
| share_template_publication | Shared bytes and ScopedWordSource | Preserve allocation identity without a copy and carry any reached refusal from extent admission. |
| finish_source | Vec of bytes | Preserve the moves for Owned and unaliased Published bytes. Only the existing aliased branch reserves and copies. |

`body_capture_work`, `with_template_word_inputs_with_body_work` and
`document_read_identity_is_current` retain the ordinary disposition.
The ten additional typed paths would bring the proposed 39 callables to
49 on this prefix. Preserve the Body refusal and registry error separately
from normalized Field work. F-X333 consumes the complete result returned
by each actual Native call, including the document with its installed
read identity and pending related-part values.

Check the existing lower childless, shared publication, fragment identity,
scalar discovery, scoped repeat and installed-identity cases. Add exact
old and new policy discriminators with actual refusal, old-error ordering,
zero-copy and borrowed-value controls. Existing passing cases establish
preserved behavior in the covered paths.

F-X355's worker has additional namespace-tracked APIs. Before adopting
this draft, census its final integrated result and use the actual Native
receivers for F-X333. Independent contract review and the existing
dependency checkpoint precede a claim based on the revised inventory.

### F-X355 rich publication boundary, pending integrated confirmation

The reviewed worker source adds seven operation methods. Adopt the exact
signatures and lifetimes from the integrated result. Four current Native
paths need typed outcomes in addition to those on the earlier prefix.

- For the scoped body item writer with namespace declarations, return
  the actual shared Source, the existing references and ranges for
  paragraph requests, and the fresh namespace targets with their published
  ranges. The result retains its model, reader and request lifetimes.
  It keeps no new borrow of the declaration list.
- For namespace-aware source composition, retain the actual ScopedWordSource
  and its original namespace transcript. Validate the actual operands and
  each selected range in their existing order. Reserve and materialize once
  at the current Field producer. An ordinary piece supplies no Field credit.
- For namespace-aware finish, return the actual WordNamespacePublicationBytes.
  Owned and uniquely held bytes move through the existing path. An aliased
  publication takes the old charged copy and carries its namespace transcript
  through that copy. Plain finish retains the typed Vec path above.
- For the combined document read, return the actual model, its installed
  ScopedDocumentReadIdentity and the inner paragraph-root result. A failed
  optional root capture can accompany a successful physical read and
  identity. Preserve it through the existing Native deferred publication
  check. Keep the unobserved read route and its real success type.

The compatibility-only paragraph writer with root declarations, the
paragraph writer from a read with root declarations and the unpaired
paragraph-root read keep their flattened public interfaces. They share
the actual private cores. The unpaired read still collects roots without
minting a document-read identity. Where this census stays accurate, the
proposed additive surface becomes 53 callables.

The selected typed boundary classifies the reached normalized Field
producer. Body work, registry admission and namespace observer failures
keep their existing error seats. A later optional observer refusal does
not replace an earlier authoritative error. Verify the actual old and
new effects, including no second read, unchanged typed success shapes
and the real current Source, before approving this draft reconciliation.


### Exact typed success shapes for the fourteen reconciled call sites

These are proposed signatures on the frozen provider inputs. Keep the
ordinary callables available. Compile the exact new callees and separately
exercise the existing ones from a public Rust client. The rich body item
borrow control retains the actual paragraph request reference, the new
namespace target's model and read lifetimes, the static kind and both
sets of output ranges. Consume borrowed paragraph receipts while the
request and declaration arrays are live. End that borrow, release the
arrays and use the independently issued namespace target. The joint read
has three Result layers. F333 unwraps only the reached normalized outcome
and carries the optional observation through the existing Native policy.
Only the existing I/O branch records a deferred namespace error.

```rust
impl<'a> ScopedWordOperation<'a> {
    pub fn prepare_template_field_from_read_with_preservation_with_work_outcome(
        &mut self,
        current: &crate::text::Field,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        normalize: bool,
    ) -> Result<Result<(crate::text::Field, Option<ScopedFieldReadPreservation>)>>;

    pub fn discover_original_template_textboxes_from_read_with_work_outcome(
        &mut self,
        document: &CT_Document,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        excluded: &[std::ops::Range<usize>],
    ) -> Result<Result<Option<Vec<String>>>>;

    pub fn compose_childless_template_item_with_work_outcome(
        &mut self,
        parent: &ScopedWordSource,
        range: std::ops::Range<usize>,
    ) -> Result<Result<ScopedWordSource>>;

    pub fn wrap_fragment_identity_source_with_work_outcome(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<Result<ScopedWordSource>>;

    pub fn compose_pending_related_template_owner_with_work_outcome(
        &self,
        gap: &ScopedWordSource,
        paragraph: PendingRelatedTemplateParagraph,
        owner: std::sync::Arc<ScopedWordSource>,
        replaced: std::ops::Range<usize>,
    ) -> Result<Result<PendingRelatedTemplateOwner>>;

    pub fn compose_pending_related_template_part_with_work_outcome(
        &mut self,
        parent: &ScopedWordSource,
        replaced: std::ops::Range<usize>,
        output: PendingRelatedTemplateOwner,
    ) -> Result<Result<ScopedWordSource>>;

    pub fn source_document_with_read_identity_with_work_outcome(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<Result<(CT_Document, ScopedDocumentReadIdentity)>>;

    pub fn format_related_template_paragraph_with_work_outcome(
        &mut self,
        source: ScopedWordSource,
        occurrences: &[(
            usize,
            std::ops::Range<usize>,
            &str,
            Option<&crate::properties::CT_RPr>,
            Option<&std::cell::Cell<bool>>,
            &[&'a serde_json::Value],
        )],
    ) -> Result<Result<RelatedTemplateParagraph>>;

    pub fn share_template_publication_with_work_outcome(
        &self,
        source: ScopedWordSource,
    ) -> Result<Result<(std::sync::Arc<Vec<u8>>, ScopedWordSource)>>;

    pub fn finish_source_with_work_outcome(&mut self, source: ScopedWordSource) -> Result<Result<Vec<u8>>>;

    pub fn source_model_body_item_from_read_with_namespace_declarations_with_work_outcome<
        'model,
        'read,
        'paragraph_requests,
        'namespace_requests,
        'target,
        'declarations,
    >(
        &mut self,
        frame: &'model CT_Document,
        item: &'model BodyContent,
        reader_source: &'read ScopedWordSource,
        body_index: usize,
        ancestors: &'model [&'model [(String, String)]],
        requests: (
            &'paragraph_requests [(
                ParagraphPublicationTarget<'model>,
                &'declarations [(String, String)],
            )],
            Option<(
                &'target std::sync::Arc<ScopedWordSource>,
                &'namespace_requests [(
                    &'target WordNamespacePublicationTarget<'model, 'read>,
                    &'declarations [(String, String)],
                )],
            )>,
        ),
    ) -> Result<Result<(
        std::sync::Arc<ScopedWordSource>,
        Vec<(
            &'paragraph_requests ParagraphPublicationTarget<'model>,
            std::ops::Range<usize>,
        )>,
        Vec<(
            WordNamespacePublicationTarget<'model, 'read>,
            &'static str,
            std::ops::Range<usize>,
        )>,
    )>>;

    pub fn compose_sources_with_namespace_publication_with_work_outcome(
        &mut self,
        pieces: &[(
            Option<&ScopedWordSource>,
            std::ops::Range<usize>,
            Option<&WordNamespacePublicationBytes>,
            &[u8],
        )],
    ) -> Result<Result<ScopedWordSource>>;

    pub fn finish_source_with_namespace_publication_with_work_outcome(
        &mut self,
        source: ScopedWordSource,
    ) -> Result<Result<WordNamespacePublicationBytes>>;

    pub fn source_document_with_read_identity_and_paragraph_source_roots_with_work_outcome(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<Result<(
        CT_Document,
        ScopedDocumentReadIdentity,
        Result<ParagraphSourceRoots>,
    )>>;
}
```

Pair these callability checks with old and new producer observations:

- A valid Source with foreign or stale read identity can still produce
  the Field with preservation None. The discovery path returns None
  after its existing Body check. A foreign Source or missing read
  remains the separate ordinary failure.
- Exercise both a healthy invalid declaration target and the real
  normalized failure with that target in the same body item writer.
  Keep the original writer and delivery checks in their actual order.
- Reject conflicting scoped and ordinary composition operands and an
  invalid range at their original seats. Compare an unaliased move with
  an aliased copy under the same reached sticky Field refusal.
- Split old read failure, healthy empty roots and successful physical
  read with optional root allocation failure. Confirm the latter
  retains the exact installed identity and original later error
  handling through Native without a second physical read.

Use the existing F362 preservation, scalar discovery and Body refusal
cases, the F405 fragment identity prefix error case, the aliased
publication test and F355's scoped namespace composition case as the
matched baseline inputs. Retain distinct local RED and GREEN assertions.

### S96.2 adoption of the reconciled producer surface

The two S96.2 appendices and their fourteen exact signatures are adopted
against integrated provider `96040737c`. Independent review
`.claude/reviews/F-X353-s962-integrated-producer-surface-contract-pass-1.md`
reports zero defects, smells and nitpicks. The older proposed 39 additions
remain part of the 53-callable implementation. The new dispositions
supersede the earlier claim that finish_source always moves its result
and the earlier exhaustive inventory count. They preserve the selected
production outcomes, funding and physical custody.

Force the combined read's optional failure at a real nonzero reservation
for a selected root row or the first rowless body entry. Preserve the
actual successful read and installed identity, and confirm Native reaches
its existing later error seat. Track that experiment separately from an
ordinary failed read and a successful empty root result.

Claims still require the successful F-X355 local dependency checkpoint.
F-X353's scoped implementation checks, independent microscope and final
acceptance are pending.

### Approved transfer of proof with immutable emitted bytes

The user selected the immutable-byte transfer rule for the later
Source-only note-copy pipeline. The paired real reader and selection
experiment showed that changing the original Field cache after selection
leaves the actual selected byte allocation unchanged. The approved live
rule still governs preparation, the initial model-backed materialization
and any later operation that consumes a current Field model.

After the actual current Field and installed producer pair have passed
their original checks and the first qualifying copy has successfully
reserved and filled its genuine output, retain proof for that exact
immutable output only. Bind the proof to the same operation and
original key and facts, the real output allocation, its proved physical
ranges and their immutable demand partition. A later Source-only
operation transports only intersections actually copied from those
ranges, with the existing per-operation admission and debit at the real
destination. A distinct materialization earns credit only through the
already selected successful-copy policy and exact scoped evidence.
Moves, aliased transport, unexecuted or refused work, generated bytes
and unknown ownership supply no newly earned credit.

This is the bounded exception to later live-model membership at
Source-only copies of those bytes. A changed Field re-emitted after the
initial copy still needs current model and actual writer proof, even
if it shares the old FieldSource storage. Current-model publication,
fresh reads and the later same-key scalar route keep their existing
authority and error order. Mixed producers retain their original
physical demand partition and ordinary refusal behavior.

Run the paired schedule using actual qualified note Source bytes.
Compare a later immutable copy before and after editing the original
returned Field. Reoffering that edited Field must fail the earlier
proof. Verify real successful-copy charges, the unmodified ownership
outcomes, late ordinary errors, zero credit on moves or aliases and
the exact no-partial-install refusal behavior. The existing R1, R2,
projection and actual Native consumer obligations remain due.

### S96.2 dependency checkpoint

Before claiming F-X333, qualify the integrated F-X353 provider with the
approved focused lexical, prepared reader, real copy, same-key scalar,
old error and typed outcome cases. Include immutable-byte transfer
and its negative ownership controls, exact public callable coverage,
the clean independent microscope with hygiene, and the 49-entry hash
result. Check the existing Native provider interactions on the same
integrated prefix before marking the provider complete.

Q560-P14 also needs the actual F-X333 Native routing and installed
Python consumer matrix. Those affected consumer legs follow F-X333
implementation and retain the original final acceptance. The provider
checkpoint supplies no result for the unfinished consumer routing.
The workspace-wide verification and sprint review remain pending.

### Structural earning and temporary note reads

Apply the approved earning and debit rules at the same prepared
materialization. A complete, disjoint and authenticated Field copy
can stage its contribution and immutable receipt before activation,
including while another original part is active. Its actual demand
uses ordinary base in that case. Only the matching active original
and exact Field key can draw credit. A failed ordinary reservation
completes none of the new balance or receipt. Preserve the existing
metadata and old-only disposition and the checked output transaction.

The scoped note allocator reads the same Source between two real
selected note copies without replacing the installed note model.
Preserve the existing successful producer generation through a plain
same-Source read. The plain result carries its actual ordinary
read facts and receives no producer stamps on its Field occurrences.
A combined read replaces the producer generation on success and
clears the old generation on metadata failure. At the Native entry,
an actual model, package or Source change retains its binding
invalidation. Use actual two-note, same-owner and stale/temporary
offer controls, preserving older copied Source proof.
