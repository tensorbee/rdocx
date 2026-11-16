# F-X353, Align template copy Field credits with XML spans and quoted switches

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X360, F-X362
**Test gate**: regression

**Design closure**: incomplete. The shared XML recipe and bounded catalog have an executing investigation prototype. Exact per-Field spending ownership is still under investigation. The part-pool prototype is not the recommended shipping ownership model. This draft cannot be approved until that factual gate is closed.

Original candidate prepared by Codex under `/design --draft` and retained unchanged in custody. The INT reconciles this prospective draft with actual integrated providers. No implementation readiness, signature approval or Source continuation is asserted.

## Problem

F-X333 revision 4 is a rejected composition prototype. Its credit reader splits instruction text on whitespace and reconstructs complex instructions differently from the Native identity editor. A quoted tooltip containing `\\l` and an actual later local-target switch selects the wrong credit operand. XML quote references and split Text, GeneralRef and CData instruction events also produce mismatching held intervals. `.claude/reviews/F-X333-design-contract-pass-4.md` records D2 and D3. Reproduced logs distinguish these failures from the canonical public predecessor's intentional F-X329 refusal.

The proposed single-copy provider also lacks a copy identity. An actual API-present unit test calls it twice for the same payload and observes work 20170 then 40340, exit 101. That violates the already registered once-per-published-copy invariant. An unbounded persistent name cache would introduce a different resource problem.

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

Exactly three additive crate-public functions are proposed. `#[doc(hidden)]` does not remove SemVer exposure. They are native Rust coordination APIs of a published crate, require the final three-host SemVer union and publication riders, and add no Python or WASM method. Return shapes reuse Vec, Range, tuples and BTreeMap rather than creating another public model.

```rust
#[doc(hidden)]
pub fn bookmark_reference_edits(
    xml: &[u8],
    renames: &std::collections::BTreeMap<String, String>,
) -> Result<(Vec<String>, Vec<(std::ops::Range<usize>, Vec<u8>)>)>;

impl ScopedWordOperation<'_> {
    #[doc(hidden)]
    pub fn credit_template_story_copies(
        &mut self,
        copies: &[(&str, &str, &ScopedWordSource, &std::collections::BTreeMap<String, String>)],
    ) -> Result<()>;

    #[doc(hidden)]
    pub fn enter_template_story(&mut self, part: Option<&str>);
}
```

`Result` is existing OxmlError Result. The credit tuple is `(original_part_name, generated_copy_part_name, actual_copy_source, actual_bookmark_renames)`. No positional field has a default. Sources, strings and maps are borrowed only for the call. The actual Source must belong to this operation and retain complete exact-owner correspondence at each credited interval. Equal raw bytes or keys present elsewhere in a Source are insufficient. Map keys are exact decoded existing bookmark names. Values are the actual Native allocator outputs. The pure recipe escapes replacements and supplies instruction quotes where required, but is not a general Word bookmark-name authoring validator. The Native allocator remains responsible for its existing naming rules. No payload, name history or caller handle survives the catalog call. Copies are actual complete header/footer parts selected by Native allocation and final named-owner facts, not arbitrary equal buffers. This provider does not mint Original OPC, current-model, Word-input, ordinary coverage or Source authority. The signature amendment remains draft pending its actual Native bridge and independent API review.

`bookmark_reference_edits` has two existing consumers: Native definition/reference inventory and Native bookmark remapping, plus the provider's derivation of the same exact copied Field bytes. Empty renames still returns semantic reference names but no edits. Same-name mappings produce no edits. Returned edit ranges address the borrowed full input, are nonoverlapping and sorted ascending, and are applied descending. Returned names are physical field occurrence order, with repeated occurrences retained. It returns owned data independent of input lifetime, without mutating XML, work or package. XML scanner errors are OxmlError. This is a target recipe, not full schema validation or an input-admission certificate.

`credit_template_story_copies` is called exactly once by F-X333 at the complete structural-copy boundary described below, before activated final-owner formatting/publication. Empty catalog seals successfully with no credit. Unknown/non-original origin and unadmitted or absent held intervals grant zero. Copy identity must be nonempty, distinct from every original part and strictly increasing by Rust str lexical order across the catalog. Unsorted and duplicate names are errors before grant. Duplicate identity refuses the entire catalog before any grant. All preparation and checked arithmetic complete before credit totals mutate. A malformed derivation or overflow marks the resource ledger refused and grants none. After success every later catalog call refuses before scanning supplied names/payloads and grants none, including an identical replay or a conflicting origin, bytes or rename map. A failed ledger remains refused. This deliberately chooses refusal on replay instead of idempotent success.

Each original admitted Field interval contributes only if the actual copy holds the interval obtained by the shared physical reference recipe, in original occurrence order. Parse that derived interval under its actual inherited original namespace scope. Its credit is the unchanged model-ingress affected-source formula plus that actual derived interval's byte length. Shortening, lengthening and kept names follow this same formula. Cached result text and non-reference operands are unchanged. A generated copy is never a new original. Namespace wrappers supply parse context only and do not add current-model work. No unrelated Field, story, JSON or ordinary source funds this work.

`enter_template_story` is consumed by F-X333 immediately around each actual expanded owner's formatting/publication. Some(original part) activates only that original's earned pool. None, unknown and generated part names activate no original. It grants no work. Only an output reservation qualified to the exact original Field may consume that Field's credit immediately, so another Field or later replay cannot recharge or draw it. The active part is a necessary scope filter, not sufficient authority. Native resolves copies to their original before activation where the existing owner-program relation requires it. Errors abandon the private candidate and operation, including ambient active state.

### Complete catalog lifecycle and resource bound

Native first performs original structural replay, its allocation/note-discovery drain and copied-header/footer structural replay. Copied-header replay can append allocations after that first drain. Therefore sealing from the first allocation snapshot is incorrect. F-X333 must seal after the copied programs have replayed and fresh expanded owners have been discovered, before final scalar formatting. Resolve all actual allocation origin chains, including late allocations, to original part identities. Filter destinations against fresh final named headers/footers. Unreferenced intermediate nested copies grant nothing. Build each rename map from actual original identity facts to actual copy bytes. Do not infer credit from catalog membership alone.

The expanded replay passes no allocation vector and uses flattened execution, so its repeat-import arm cannot allocate another copy. Composition evidence must record allocation count at seal and after final replay. The separate F-X339 repair still owns missing late note owner/provenance closure. It is not a formal F353 prerequisite or a dependency cycle. Qualify the provider against currently supported Native producers, and retain actual copied-header late note discovery as a final cross-story composition rider. A source inspection is not a passing late-note witness. If any actual path needs credit before structural allocation closure, this batch contract must be revised before approval rather than moving the seal early.

Final persistent bookkeeping must be one seal bit plus totals keyed by the existing exact original Field identity, bounded by actual admitted original Fields. Catalog descriptors must be in strictly ascending generated-part-name order. Reject duplicate or unsorted names atomically. The provider validates uniqueness with one borrowed previous name, without a HashSet or historical name registry. Native sorts its existing catalog vector before borrowing descriptors. The first batch prototype still aggregates by original part and does not satisfy the per-Field requirement. Copy matching scans the actual supplied bytes and admitted original intervals, with cursor progression within each copy. Descriptor storage and rename-map discovery are owned by the existing bounded Native copy/allocation process and must be charged there before aggregation. The provider does not add a free untrusted-name registry or a new budget. Deterministic counters must pin actual catalog descriptors, scanned bytes and interval visits, including rejection of a later huge name list before traversal. The prototype's 64 replay names demonstrates fixed persistent cardinality, not a timing acceptance result.

### Per-Field authority correction, required before approval

The running batch prototype still has `story_copy_credits: HashMap<usize, usize>` and `reserve_source_publication_copy` looks up only `active_story`. Its `fields` ranges affect original source admission but do not select a credit owner. The existing A4-style spending test uses an empty Field range list, so it cannot prove another Field is excluded. These observations are source facts, not proof that a copied Field may fund arbitrary same-part output.

The shipping provider must use the existing `OriginalFieldKey` identity, including the complex-field marker inside its original physical run, rather than an original-part pool or overlapping merged admission ranges. Keep exact admitted Field identity and physical interval facts at `register_original_fields_with_inputs`, alongside the existing original_current_inputs membership. Adjacent and nested Fields must not collapse into one credit owner when original_source_ranges is unioned for ordinary input accounting. Batch contributions aggregate only by that original Field identity, with original part retained for the existing activation boundary. Distinct copy descriptors contribute once each to that same exact owner, without retaining copy names or changing ingress limits.

Reservation must carry actual per-Field publication demand through the existing WordSourceMap, WordPublicationCoverage, FieldOriginRegistry and concrete serializer paths. Preserve the exact owner as publication metadata through slices, namespace insertion, source assembly, moved payloads and actual mapped parser/writer forwarding. This metadata grants no original/current input role. Inherited outer Field ownership must not bless a newly introduced or unsupported nested Field. Actual nested publishers retain their own identity or explicitly unknown identity. Unknown or unproved ownership is uncredited demand. Same bytes, a common paragraph, a common part or a matching source fragment do not transfer an owner's credit.

Do not fix this by summing all matching keys present in an aggregate request. A request containing Field A plus unrelated Field B must still attribute each demanded output byte to its actual owner before drawing A's grant. Already prepaid scalar bytes are removed from that owner's demand only once. Reserve uncredited demand against existing base allowance first, then permit only the remaining demand of each exact credited Field to consume its own pool. Perform all arithmetic and per-key debit preparation before changing work or materializing output. Converted credit must be consumed by the same reservation, with no spare increase in global allowance for later owners. Refusal remains sticky and candidate publication atomic.

The existing private Field origin registry already distinguishes complex marker slots and keeps actual live FieldSource relationships. Extend that concrete owner channel rather than add a public receipt, key constructor, identity flag or generic authority. However, forwarding exact identities through the actual Native copied-header Source path and accounting separately inside coalesced coverage have not yet been demonstrated by this investigation. This is an explicit factual approval blocker. The three proposed public signatures remain a candidate contract only until the private owner trace proves sufficient. If another public callable is actually needed, revise and justify that exact signature before approval.

Required discriminators: A credit only, B not held by any copy, base allowance exhausted, then actual B-only output in the same origin must refuse. The A-only positive control must spend A's exact work. A mixed A+B request must refuse with insufficient uncredited B budget even when A has surplus. Pin touching adjacent Fields, nested markers, generated scalar prepayment, split/renamed instructions and spent A followed by B. These controls belong to the registered no-unrelated-credit invariant, not another story or a budget exception.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Semantic target and physical bytes | Native body_identity_values, body_identity_edits and copied_story_renames | Shared bookmark_reference_edits, Native keeps anchor and definition ownership | Discovery, identity edit, credit derivation, saved bytes and REF read |
| Original-only bounded Field credit | ScopedWordOperation, F-X333 render_grammar catalog boundary | Original admission, actual derived held intervals, one sealed batch | Frozen ingress, copied XML, reservation and refusal |
| Part-local spending | F-X333 final expanded owner loop | enter_template_story then reset, unchanged reservation ledger | Format, publish, reopen |
| Public render routes | render_template, render_template_versioned, render_template_with_formatter, Python render_template(data, grammar_version) | F-X333 owns complete Native adoption and error mapping | Count, formatter order, XML, reference evaluation, save/reopen and atomic failure |
| Unaffected consumers | import_fragment, rich merge, region rows, building blocks, ordinary Field update | No new copy catalog or active story | Existing scoped source and cache contracts remain authoritative |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| fldSimple attribute, complex instruction in paragraph, header/footer, cell/control | Actual qualified Word names, Text/GeneralRef once and CData literal, target spans only | Existing lexer plus XML event spelling, Microsoft HYPERLINK source above | Entity/split/tooltip controls and hardcoded pure-provider expected bytes |
| Original Field interval under aliases/shadows | Actual inherited scope, foreign w is not Word, q alias can be Word | Source namespace and actual original admission | Alias/foreign-w and encoded URI controls required |
| One catalog, zero/one/many copies | Distinct identical IDs each count, duplicate/conflicting ID refuses atomically, replay sticky | Chosen bounded lifecycle policy preserving registered once-per-copy invariant | API-present predecessor duplicate RED, proposed batch guards |
| Error after private candidate mutation | Public named template error, original save bytes and held state unchanged | Existing Native private-candidate boundary | F-X333 original A11 plus a late catalog failure after a valid earlier candidate |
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
| A6 | Same identity replay and conflicting origin/bytes/map, distinct identical IDs | Replay refuses with no grant or scan, distinct IDs in first catalog credit separately, duplicate catalog refuses all, sticky | Provider | f353_backend_catalog_replay_conflict_and_duplicates_are_sticky_and_atomic | regression |
| A7 | Aliases, foreign shadows, nested boundaries, CData literals and unknown payload | Actual namespace and semantic reference behavior, preserve all non-target bytes | Shared reader/provider | Alias/context, nested barrier and opaque capture controls | parser rider |
| A8 | Late copied-header note discovery, nested origin chain, final named-only catalog, no later allocation | One complete catalog before activated publication, late names included and intermediates excluded, partial failure atomic | F333 Native adoption | Composed actual allocation trace and failure witness | Pending actual provider composition |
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
| C5 | Zero/one/many descriptors, distinct identical copies, duplicate and conflicting replay | Single seal and atomic totals, no retained name growth | Replay double credit and name history |
| C6 | Copied header structural replay appends note allocations, then expanded replay | Seal after complete structural discovery, no post-seal copies | First allocation snapshot mistaken for final |
| C7 | Failure after candidate has valid earlier edits | Caller-visible save/held state unchanged, named error | Partial publication or swallowed refusal |

No new layout, numerical unit conversion, schema child payload or binding projection is introduced. Existing XML parents remain unchanged because only targeted character spans are edited. A pure reader round-trip is not a native Word or complete schema acceptance claim.

## Rejected alternatives

- Increase allowance or pool story credit: hides the mismatch and violates admitted-origin scope.
- Keep independent whitespace and XML collectors: repeats D2/D3 instead of sharing the existing concrete lexer and exact source recipe.
- Unconditional normalized complex instruction rewrite: changes entity, run and CData spelling outside the target.
- Per-copy name/work cache: source check succeeded but different bytes/maps with equal work can collide and persistent untrusted names need another bound.
- Seal at the first allocation drain: copied-header replay can append notes and copies afterward.
- Add public receipt/AST carrier or another generic mechanism: existing concrete return shapes and a single catalog boundary suffice, subject to the explicit composition gate.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| design scoped | regression | Canonical public predecessor and rejected-r4 source probes | Real public refusal separated from actual D2/D3 semantic RED |
| design scoped | regression | Rejected provider duplicate unit | Same API-present copy twice incorrectly doubles, actual exit 101 |
| local scoped | regression | Existing oxml unit entrypoints, f353 filters | A1-A7, all inherited seven backend promises, exact semantic/byte/work expectations |
| local scoped | regression | Mutant N2 provider rename omission, N3 raw length, N5 pooling, N6 cache/global rename, N7 repeated Source preparation, N9 ignored sticky, N10 all-token replacement, N11 first instruction only, N12 external following | Actual discriminating assertion failures, no compile-only kill. N7 retains 80-item consumer witness in F333 as well |
| local scoped | regression | Additional remove-seal guard, GeneralRef omission, CData double decode and quote-blind selection mutations | Replay and event/semantic closure |
| local scoped | regression | Actual paired fixed provider and composed Native D2/D3 controls | Local green may not borrow old-prototype green or two wrong readers agreeing |
| local scoped | policy | fmt, scoped clippy, prose, hash check, source/target receipts | No baseline recording, no identity ambiguity |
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
- [ ] Prove complete Native catalog boundary through F333 composition, including late allocations and failure atomicity.
- [ ] Update exactly the listed HLD files, scoped verification and microscope until zero in every category.
- [ ] Keep F333 adoption, every original consumer acceptance and final oracle/risk union pending until actually executed.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-65 | F353/F333, all | Extract provider and fix every D2/D3 and inherited once-per-copy obligation, no budget widening | Answered, standing user ruling and INT provider split |
| Q-S961-INT-65-C2 | F353 A3/A8, F333 | Preserve exact existing OriginalFieldKey through publication demand, reject per-part and presence-only pooling | Blocking factual owner-path investigation, no approval or successful implementation claim |
| Q-S961-INT-65-C1 | F353 A6/A8, F333 | Recommend one complete catalog with replay refusal to avoid persistent identity history | Factual validation pending until actual late-allocation/partial-failure composition evidence. Not approved |

## Contract closure

Candidate only. Exact APIs and ownership above are one recommendation, not a second approved provider. No shipping source or status changed. Evidence receipts, actual completed commands and still-pending checks are recorded in the accompanying HANDOVER and machine manifest. Approval requires resolving the factual lifecycle gate and independent contract review. No unavailable oracle, unchanged broad binary, compile failure or partial run is represented as an executed acceptance result.

## INT current draft reconciliation

The INT read the complete custody HANDOVER and original218line candidate before preparing this revision. Preserve every historical source, executable, setup failure and actual same-origin B-spends-A RED. The old private copy-credit pool is explicitly rejected and must not ship. Its successful D2/D3 outputs do not qualify a changed exact-owner implementation. This draft creates no new product or claimed completion.

Actual current canonical Field source includes F360 finite option roles and F365 original callback mapping. Adopt those providers' approved contracts without transplanting historical whole files. The proposed pure lower recipe still has to implement the same semantic target policy while preserving exact physical Text/GeneralRef/CData spans. It is not permission to revert UNC handling or independently widen the lower field grammar. The shared target policy must have same-input independent hardcoded expected target/bytes, including real option roles and unknown/missing operands, rather than two readers merely agreeing.

The first public catalog call, exact private owner-demand forwarding and complete one-shot closure remain factual blockers. Current OriginalFieldKey and unkeyed publication ranges are source structures to trace, not evidence that an aggregate set of present keys can safely spend another owner's grant. No new lower callable, receipt carrier or allowance is approved by this draft. If the actual trace requires another public method, expose and independently review that exact consumer contract before implementation. Per-Field B-only and mixed A+B refusal, A-only spending, adjacent/nested ownership, scalar prepayment, replay and sticky controls remain mandatory.

Current dependency order is F331/F360/F362 before F353 and then F333. The old prototype's ownership and source state are ended. Any next prototype needs an explicit Source slot and a fresh authenticated current-source boundary or precise old-producer disclosure. F362's observed identity tests and manually retained generated output do not establish sufficient reader eligibility or repair the physical-reader failure. No API/design approval, formal claim, local completion, HLD implementation or final acceptance is inferred. All existing backend and consumer acceptance, meaningful mutations, independent reviews and final riders remain pending.

## INT exact-owner readiness2 and draft Source argument amendment

INT read the complete handoverc1365b4f and recipe78e38ace and authenticated all three members against manifestb79569b7, binding canonical4dcb60fd. Adopt the recommended private exact-owner demand direction and explicit Source argument amendment above as draft contract work, not a production/API approval or Source grant. Preserve the original raw-argument candidate and all rejected prototype evidence in custody. A raw byte argument cannot distinguish identical-byte physical A and B. A same-operation Source is necessary but still insufficient without complete interval-level owner correspondence. Do not reingress an equal copy to fabricate this argument.

The proposed demand tape is separate from original input unions and merged positive Field-role coverage. Actual registry joins must supply opaque interned OriginalFieldFacts, and actual slice/append/insertion transport must preserve their proved output intervals. Adjacent distinct owners stay distinct. Unknown nested/shared portions remain real uncredited demand. Pay unknown demand from existing base first, then each exact owner's remainder from only that owner's pool. Prepare every checked debit before committing input unions, work and credit balances together. No spare global allowance, active-part fallback, aggregate presence shortcut or recharge. Existing parent-bound prepaid scalar bytes are excluded only for their immediate paid rewrite, never as an exemption on later repeat.

Concrete blockers remain complete complex-field interval/context retention, nested/shared-shell exclusive attribution, an owner-aware channel before generated chunk debit and actual final copied-header Source availability. The four direct Source-copy reservation callers do not cover NormalizedWordOutput and FieldXmlEmission generation. Attaching metadata after an earlier reservation cannot repair its refusal. Existing related_source/take_related_source/put_related_source are candidate Native joins, not proof all final allocations retain them. The catalog's validation/error order and any fallible private publication-commit signature must be specified and independently reviewed before code.

New tape segments grow with actual output fragmentation/repetition, beyond admitted-key cardinality. Clip/append/snapshot backing stores and Arc/key copies are new owned metadata requiring checked lengths, fallible reserve and an explicit resource/first-error policy. No zero-allocation, timing, RSS or universal allocator claim follows. The smallest proposed next phase is tests-first observation of real parser-produced disjoint and identical-byte owners, shared-run markers, nested unknown owners, transport and prepaid scalar boundaries on a fresh current export. That phase is not granted here. All original backend/copy lifecycle/consumer/mutation/F362/independent review and final obligations remain pending, with no complete owner channel claimed.
